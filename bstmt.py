#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""bstmt — 中文银行流水/对账单解析器（通用版）

设计要点（这三条决定它能不能通用，而不是只认一家银行）：
1. **按坐标重建表格**：不信 PDF 的换行顺序，按字的 x/y 坐标聚成行列。
   银行流水的痛点就是同一行被拆成多段、跨页断行，纯文本行解析必错。
2. **版式靠表头关键词识别**：不写死某家银行的列顺序，只认「借方/贷方/收入/支出/余额」这些表头词。
3. **方向只信余额连续性**：借贷列常有空值或口径不一，用「上笔余额 ± 本笔金额 = 本笔余额」反推收支方向，
   再用它反验解析是否正确（对不上就是切行错位，不是业务问题）。

用法：
    python3 bstmt.py parse 流水.pdf --out 流水.csv --json 流水.json
    python3 bstmt.py parse 流水.xlsx --out 流水.csv
    python3 bstmt.py check 流水.csv          # 余额链、笔数金额、重复笔

依赖：PyMuPDF（pip install pymupdf）；读 Excel 另需 openpyxl。
"""
from __future__ import annotations

import argparse
import csv
import json
import os
import re
import statistics
import sys
from collections import Counter, defaultdict

FIELDS = ["date", "time", "summary", "debit", "credit", "balance",
          "opp_acct", "opp_name", "purpose", "currency", "voucher"]

FIELD_CN = {
    "date": "日期", "time": "时间", "summary": "摘要", "debit": "借方(支出)",
    "credit": "贷方(收入)", "balance": "余额", "opp_acct": "对方账号",
    "opp_name": "对方户名", "purpose": "用途/备注", "currency": "币种",
    "voucher": "流水号",
}

# 表头关键词：命中越多越像那一列。顺序即优先级。
KEYWORDS = [
    ("date",     ["交易日期", "记账日期", "记账日", "起息日", "交易日", "入账日",
                   "业务日期", "交易日期/时间", "日期"]),
    ("time",     ["交易时间", "时间"]),
    ("balance",  ["账户余额", "交易后余额", "本次余额", "余额"]),
    ("debit",    ["借方发生额", "借方金额", "支出金额", "付款金额", "借方", "支出"]),
    ("credit",   ["贷方发生额", "贷方金额", "收入金额", "收款金额", "贷方", "收入"]),
    ("opp_acct", ["对方账号/户名", "对方账号", "对方账户", "对方卡号", "对手账号", "对方帐号"]),
    ("opp_name", ["对方户名", "对方名称", "对手户名", "对方账户名称", "收付方名称", "备注"]),
    ("summary",  ["交易摘要", "摘要说明", "业务类型", "交易类型", "摘要"]),
    ("purpose",  ["用途", "附言", "备注", "交易备注"]),
    ("currency", ["币种"]),
    ("voucher",  ["交易流水号", "凭证号", "流水号", "流水", "业务参考号"]),
]

DATE_RE = re.compile(
    r"^(?:19|20)\d{2}[-/年]?\d{1,2}[-/月]?\d{1,2}日?$"      # 2026-09-01 / 20260901 / 2026年9月1日
    r"|^(?:19|20)\d{6}$"
    r"|^(?:2[3-9]|3[0-9])(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])$"  # 260901（两位年份）
)
NUM_RE = re.compile(r"^-?[\d,]*\d\.\d{2}$|^-?[\d,]+$")
SUBTOTAL_RE = re.compile(r"(借方|贷方|收入|支出)(总)?(笔数|金额)")
HDR_NOISE = re.compile(r"客户账户明细对账单|交易明细|第\s*\d+\s*页|共\s*\d+\s*页")


# ---------------------------------------------------------------- 工具

def to_float(s):
    if s is None:
        return None
    t = re.sub(r"[\s\u3000]", "", str(s)).replace(",", "").replace("，", "")
    if not t or t in {"-", "--"}:
        return None
    neg = t.startswith("(") and t.endswith(")") or t.startswith("（") and t.endswith("）")
    t = t.strip("()（）")
    try:
        v = float(t)
    except ValueError:
        return None
    return -abs(v) if neg else v


def norm_date(s):
    if re.fullmatch(r"(?:2[3-9]|3[0-9])\d{4}", s or ""):   # 260901 → 20260901
        s = "20" + s
    m = re.match(r"^((?:19|20)\d{2})[-/年]?(\d{1,2})[-/月]?(\d{1,2})日?$", s or "")
    if m:
        return "%s%02d%02d" % (m.group(1), int(m.group(2)), int(m.group(3)))
    return s


def guess_field(text):
    """表头词 → 规范字段。先长后短，避免「借方」抢了「借方发生额」。"""
    t = re.sub(r"[\s/／（）()]", "", text or "")
    if not t:
        return None
    for field, words in KEYWORDS:
        for w in words:
            if re.sub(r"[\s/／（）()]", "", w) in t:
                return field
    return None


# ---------------------------------------------------------------- PDF 解析

def _tokens(page):
    """取词并归一旋转。

    PyMuPDF 返回的是未旋转（MediaBox）坐标，页面带 /Rotate 时行列是反的
    （银行横版对账单常见），必须用 rotation_matrix 转成显示坐标再分行列。
    """
    import fitz

    words = page.get_text("words")
    if not page.rotation:
        return [(w[0], w[1], w[2], w[3], w[4]) for w in words]
    m = page.rotation_matrix
    out = []
    for w in words:
        r = fitz.Rect(w[:4]) * m
        out.append((r.x0, r.y0, r.x1, r.y1, w[4]))
    return out


def _rows_from_page(page, ytol=3.0):
    """按 y 坐标把词聚成行，返回 [[ (x0,x1,text), ... ], ...]（自上而下）。

    只合并紧邻（间隙 <4pt）的词，避免把相邻两列粘成一个单元格；
    列归属交给调用方按表头中线判断。
    """
    words = _tokens(page)
    if not words:
        return []
    buckets = defaultdict(list)
    for x0, y0, x1, y1, w in words:
        key = round((y0 + y1) / 2 / ytol)
        buckets[key].append((x0, x1, w))
    rows = []
    for key in sorted(buckets):
        toks = sorted(buckets[key])
        cells, cur = [], None
        for x0, x1, w in toks:
            if cur and x0 - cur[1] < 4:
                cur[1] = max(cur[1], x1)
                cur[2] += w
            else:
                if cur:
                    cells.append(tuple(cur))
                cur = [x0, x1, w]
        if cur:
            cells.append(tuple(cur))
        rows.append(cells)
    return rows


def _find_header(rows):
    best, best_hits, best_idx = None, 0, -1
    for i, cells in enumerate(rows[:40]):
        hits = {}
        for x0, x1, w in cells:
            f = guess_field(w)
            if f and f not in hits:
                hits[f] = (x0, x1)
        if len(hits) > best_hits:
            best, best_hits, best_idx = hits, len(hits), i
    if best_hits < 2:
        return None, -1
    return best, best_idx


def _columns(header):
    """表头命中项 → [(field, lo, hi)]，边界取相邻表头中线。"""
    items = sorted(((x0 + x1) / 2, f) for f, (x0, x1) in header.items())
    cols = []
    for n, (cx, f) in enumerate(items):
        lo = -1e9 if n == 0 else (items[n - 1][0] + cx) / 2
        hi = 1e9 if n == len(items) - 1 else (cx + items[n + 1][0]) / 2
        cols.append((f, lo, hi))
    return cols


def _clean_cell(v):
    return re.sub(r"[\s\u3000]+", "", str(v)) if v is not None else ""


def _split_datetime(rec):
    """银行常把「日期 时间」塞进一格，拆开。"""
    for f in ("date", "time"):
        v = rec.get(f) or ""
        m = re.match(r"^((?:19|20)\d{6})(\d{2}:\d{2}(?::\d{2})?)?$", v)
        if m:
            rec["date"] = m.group(1)
            if m.group(2):
                rec["time"] = m.group(2)
    return rec


def parse_pdf_plumber(path):
    """有线表格走 pdfplumber：它认表格线，能把「一个单元格折成多行」自动合并，
    这是自研坐标法做不到的（建行/中行系统导出的明细常见这种版式）。"""
    import pdfplumber

    txns, subtotals, hits = [], [], Counter()
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            for tbl in page.extract_tables():
                if not tbl or len(tbl) < 2:
                    continue
                header, mapping = None, {}
                for row in tbl[:4]:
                    m = {}
                    for j, c in enumerate(row):
                        f = guess_field(_clean_cell(c))
                        if f and f not in m:
                            m[f] = j
                    if len(m) > len(mapping):
                        header, mapping = row, m
                if len(mapping) < 2:
                    continue
                hits[" ".join(sorted(mapping))] += 1
                for row in tbl:
                    if row is header:
                        continue
                    rec = {f: "" for f in FIELDS}
                    for f, j in mapping.items():
                        if j < len(row):
                            rec[f] = _clean_cell(row[j])
                    joined = " ".join(v for v in rec.values() if v)
                    if SUBTOTAL_RE.search(joined) or not rec["date"]:
                        continue
                    _split_datetime(rec)
                    if not DATE_RE.match(rec["date"]):
                        continue
                    rec["date"] = norm_date(rec["date"])
                    if not (rec["time"] or "").count(":"):
                        rec["time"] = ""
                    txns.append(rec)
    return txns, subtotals, hits




def parse_pdf_pipes(path):
    """文本型对账单（中行/农行等）：表格用 | 分栏输出，一行=一条记录，续行留空。

    这类文件没有表格线，pdfplumber 抓不到；坐标法会被 | 和空格干扰。
    直接按 | split 最稳——列数固定，续行靠「序号列为空」判断。
    """
    import fitz

    txns = []
    doc = fitz.open(path)
    for page in doc:
        lines = [l for l in page.get_text().split("\n") if l.count("|") >= 4]
        mapping = {}
        for l in lines:
            cells = [c.strip() for c in l.split("|")]
            m = {}
            for i, c in enumerate(cells):
                f = guess_field(c)
                if f and f not in m:
                    m[f] = i
            seq = cells[1] if len(cells) > 1 else ""
            d2 = cells[2] if len(cells) > 2 else ""
            is_row = bool(re.fullmatch(r"\d{1,4}", seq)) and bool(DATE_RE.match(d2 or ""))
            if len(m) >= 3 and not is_row:      # 中文表头
                mapping = m
                continue
            if not re.search(r"[\u4e00-\u9fff]", l) and re.search(r"[A-Za-z]{2,}", l):
                continue                        # 纯英文表头/页脚，不能当续行拼进上一条
            if not mapping or not any(cells):
                continue
            if SUBTOTAL_RE.search(l) or re.search(r"合\s*计|总笔数|总金额", l):
                continue
            if is_row:
                rec = {f: "" for f in FIELDS}
                for f, i in mapping.items():
                    if i < len(cells):
                        rec[f] = cells[i]
                txns.append(rec)
            elif txns:                      # 续行：折行内容接回上一条
                prev = txns[-1]
                for f, i in mapping.items():
                    if i < len(cells) and cells[i]:
                        prev[f] = (prev[f] + cells[i]) if prev[f] else cells[i]
    return txns, [], Counter({"pipes": len(txns)})


def parse_pdf(path, engine="auto"):
    if engine in ("auto", "plumber"):
        try:
            tx, sub, hits = parse_pdf_plumber(path)
            if len(tx) >= 3 or engine == "plumber":
                return tx, sub, hits
        except ImportError:
            if engine == "plumber":
                raise
    if engine in ("auto", "pipes"):
        try:
            tx, sub, hits = parse_pdf_pipes(path)
            if len(tx) >= 3 or engine == "pipes":
                return tx, sub, hits
        except ImportError:
            if engine == "pipes":
                raise
    return _parse_pdf_coord(path)


def _parse_pdf_coord(path):
    import fitz  # 延迟导入：只解析 Excel 的用户不必装

    doc = fitz.open(path)
    txns, subtotals, layout_hits = [], [], Counter()
    for page in doc:
        rows = _rows_from_page(page)
        header, hidx = _find_header(rows)
        if not header:
            continue
        cols = _columns(header)
        layout_hits[" ".join(sorted(header))] += 1
        for cells in rows[hidx + 1:]:
            rec = {f: "" for f in FIELDS}
            for x0, x1, w in cells:
                cx = (x0 + x1) / 2
                for f, lo, hi in cols:
                    if lo <= cx < hi:
                        rec[f] = (rec[f] + w) if rec[f] else w
                        break
            joined = " ".join(v for v in rec.values() if v)
            if SUBTOTAL_RE.search(joined):          # 银行自带合计行
                subtotals.append(joined)
                continue
            if HDR_NOISE.search(joined):
                continue
            d = re.sub(r"\s", "", rec["date"])
            if DATE_RE.match(d):
                rec["date"] = norm_date(d)
                txns.append(rec)
            elif txns and joined.strip():
                # 续行：摘要/用途被折到下一行的常见形态，接到上一笔
                prev = txns[-1]
                for f in ("summary", "purpose", "opp_name"):
                    if rec[f]:
                        prev[f] = (prev[f] + rec[f]) if prev[f] else rec[f]
    return txns, subtotals, layout_hits


# ---------------------------------------------------------------- Excel/CSV 解析

def parse_table(path):
    rows = []
    if path.lower().endswith((".xlsx", ".xlsm")):
        import openpyxl
        ws = openpyxl.load_workbook(path, data_only=True).worksheets[0]
        rows = [[("" if c is None else str(c)) for c in r] for r in ws.iter_rows(values_only=True)]
    else:
        with open(path, encoding="utf-8-sig", newline="") as f:
            rows = [r for r in csv.reader(f)]
    hidx, mapping = -1, {}
    for i, r in enumerate(rows[:40]):
        m = {}
        for j, c in enumerate(r):
            f = guess_field(str(c))
            if f and f not in m:
                m[f] = j
        if len(m) > len(mapping):
            hidx, mapping = i, m
    if len(mapping) < 2:
        return [], [], Counter()
    txns = []
    for r in rows[hidx + 1:]:
        rec = {f: "" for f in FIELDS}
        for f, j in mapping.items():
            if j < len(r):
                rec[f] = str(r[j]).strip()
        joined = " ".join(v for v in rec.values() if v)
        if SUBTOTAL_RE.search(joined) or not re.sub(r"\s", "", rec["date"]):
            continue
        if not DATE_RE.match(re.sub(r"\s", "", rec["date"])):
            continue
        rec["date"] = norm_date(re.sub(r"\s", "", rec["date"]))
        txns.append(rec)
    return txns, [], Counter({"excel": 1})


# ---------------------------------------------------------------- 归一与核对

def normalize(txns):
    """补金额与收支方向：以余额连续性为准，借贷列只作旁证。"""
    for t in txns:
        t["debit"] = to_float(t.get("debit"))
        t["credit"] = to_float(t.get("credit"))
        t["balance"] = to_float(t.get("balance"))
    prev = None
    unexplained = 0
    for t in txns:
        bal = t["balance"]
        cand = None
        if t["debit"] is not None and not t["credit"]:
            cand = -abs(t["debit"])
        elif t["credit"] is not None and not t["debit"]:
            cand = abs(t["credit"])
        elif t["debit"] and t["credit"]:
            cand = abs(t["credit"]) - abs(t["debit"])
        if prev is not None and bal is not None and cand is not None:
            d = round(bal - prev, 2)
            if abs(d - cand) > 0.02 and abs(abs(d) - abs(cand)) <= 0.02:
                cand = abs(d) if d > 0 else -abs(d)   # 借贷列方向写反了，以余额为准
            elif abs(d - cand) > 0.02:
                unexplained += 1
                cand = cand if cand is not None else d
        elif cand is None and prev is not None and bal is not None:
            cand = round(bal - prev, 2)
        t["amount"] = cand
        t["direction"] = "" if cand in (None, 0) else ("in" if cand > 0 else "out")
        if bal is not None:
            prev = bal
    return unexplained


def check_chain(txns):
    """余额链：相邻两笔余额之差必须等于本笔金额。返回断点数。"""
    breaks, prev = [], None
    for i, t in enumerate(txns):
        if prev is not None and t["balance"] is not None and t["amount"] is not None:
            if abs(round(t["balance"] - prev, 2) - t["amount"]) > 0.02:
                breaks.append((i, t["date"], prev, t["amount"], t["balance"]))
        if t["balance"] is not None:
            prev = t["balance"]
    return breaks


def summarize(txns, breaks, subtotals, unexplained):
    inn = [t for t in txns if t["direction"] == "in"]
    out = [t for t in txns if t["direction"] == "out"]
    S = lambda L: round(sum(abs(t["amount"] or 0) for t in L), 2)
    rep = {
        "笔数": len(txns),
        "流入笔数": len(inn), "流入金额": S(inn),
        "流出笔数": len(out), "流出金额": S(out),
        "净额": round(S(inn) - S(out), 2),
        "首笔余额": txns[0]["balance"] if txns and txns[0]["balance"] is not None else None,
        "末笔余额": txns[-1]["balance"] if txns and txns[-1]["balance"] is not None else None,
        "余额链断点": len(breaks),
        "方向无法判定": unexplained,
        "银行小计行": subtotals,
    }
    if txns:
        days = sorted({t["date"] for t in txns if t["date"]})
        rep["区间"] = "%s ~ %s" % (days[0], days[-1]) if days else ""
        bals = [t["balance"] for t in txns if t["balance"] is not None]
        if bals:
            rep["余额最低"] = min(bals)
            rep["余额最高"] = max(bals)
            rep["余额中位"] = round(statistics.median(bals), 2)
    return rep


def fingerprint(txns):
    """重复笔检测：同日期同金额同对方，疑似重复录入。"""
    c = Counter((t["date"], t["amount"], t.get("opp_name") or t.get("opp_acct", "")) for t in txns)
    return [(k, v) for k, v in c.items() if v > 1]


# ---------------------------------------------------------------- 输出

def write_csv(txns, path):
    keys = ["date", "time", "summary", "direction", "amount", "debit", "credit",
            "balance", "opp_acct", "opp_name", "purpose", "currency", "voucher", "src"]
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=keys, extrasaction="ignore")
        w.writeheader()
        for t in txns:
            w.writerow(t)


def main(argv=None):
    ap = argparse.ArgumentParser(description="中文银行流水/对账单解析与对账")
    sub = ap.add_subparsers(dest="cmd", required=True)

    p1 = sub.add_parser("parse", help="解析 PDF/Excel/CSV")
    p1.add_argument("files", nargs="+")
    p1.add_argument("--out", help="输出 CSV")
    p1.add_argument("--json", help="输出 JSON")
    p1.add_argument("--quiet", action="store_true")

    p2 = sub.add_parser("check", help="对已解析的 CSV 做核对")
    p2.add_argument("file")

    a = ap.parse_args(argv)

    if a.cmd == "check":
        txns, _, _ = parse_table(a.file)
        normalize(txns)
        breaks = check_chain(txns)
        rep = summarize(txns, breaks, [], 0)
        print(json.dumps(rep, ensure_ascii=False, indent=2))
        return 0 if not breaks else 2

    all_tx, all_sub, unexplained_all = [], [], 0
    for f in a.files:
        if f.lower().endswith(".pdf"):
            tx, sub, _ = parse_pdf(f)
        else:
            tx, sub, _ = parse_table(f)
        for t in tx:
            t["src"] = os.path.basename(f)
        unexplained_all += normalize(tx)
        all_tx += tx
        all_sub += sub
        if not a.quiet:
            print("%s → %d 笔" % (os.path.basename(f), len(tx)))

    breaks = check_chain(all_tx)
    rep = summarize(all_tx, breaks, all_sub, unexplained_all)
    rep["疑似重复笔"] = fingerprint(all_tx)[:10]

    if not a.quiet:
        print("\n===== 核对 =====")
        for k, v in rep.items():
            if k == "银行小计行":
                for s in v:
                    print("  银行小计：%s" % s)
                continue
            print("  %-10s %s" % (k, v))
        if breaks:
            print("\n⚠️ 余额链断点（解析或原表有问题，先修再谈业务结论）：")
            for b in breaks[:8]:
                print("   第%d笔 %s 上笔余额%.2f 本笔金额%.2f 本笔余额%.2f" % b)

    if a.out:
        write_csv(all_tx, a.out)
        print("\n已写 %s（%d 笔）" % (a.out, len(all_tx)))
    if a.json:
        json.dump({"summary": rep, "transactions": all_tx},
                  open(a.json, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        print("已写 %s" % a.json)
    return 0 if not breaks else 2


if __name__ == "__main__":
    sys.exit(main())
