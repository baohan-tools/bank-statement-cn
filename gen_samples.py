#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成合成对账单样例（两家银行两种版式）+ 真值 JSON，用于验收解析器。

全部数据为程序随机生成的假数据，不含任何真实账户、姓名、单位。
用法：python3 gen_samples.py
"""
import json
import os
import random

import fitz  # PyMuPDF

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "samples")
FONT = "china-s"          # PyMuPDF 内置简体中文字体
random.seed(20261209)

OPP_IN = ["重庆两江新区建设发展有限公司", "中建三局第二建设工程有限责任公司",
          "重庆市渝北区市政设施管理处", "四川路桥建设集团股份有限公司",
          "重庆水务集团股份有限公司"]
OPP_OUT = ["重庆市九龙坡区税务局", "重庆社保基金管理中心",
           "深圳市恒达建材贸易有限公司", "重庆顺达物流有限公司",
           "中国石化销售股份有限公司重庆石油分公司"]
SUMMARY_IN = ["汇入", "转入", "存入", "利息"]
SUMMARY_OUT = ["转出", "汇出", "支付", "手续费"]
PURPOSE_IN = ["工程款", "进度款", "保证金退回", "货款"]
PURPOSE_OUT = ["材料款", "工资", "税款", "社保", "运费", "投标保证金"]


def make_deals(n=68, start_bal=186432.55):
    bal, txs = start_bal, []
    day, month = 1, 10
    for i in range(n):
        day += random.choice([0, 1, 1, 2])
        if day > 28:
            day -= 27
            month += 1
            if month > 12:
                month = 1
        d = "2026%02d%02d" % (month, day)
        is_in = random.random() < 0.42
        if bal < 120000:          # 余额低位强制记一笔进账，避免出现负数余额（不真实）
            is_in = True
        amt = round(random.choice([5000, 8600, 12000, 23900, 50000, 88000,
                                   136500, 240000, 512000]) * random.uniform(0.9, 1.1), 2)
        if not is_in:
            amt = min(amt, round(bal * 0.4, 2))
        bal = round(bal + (amt if is_in else -amt), 2)
        txs.append({
            "date": d,
            "time": "%02d:%02d:%02d" % (random.randint(9, 17), random.randint(0, 59), random.randint(0, 59)),
            "summary": random.choice(SUMMARY_IN if is_in else SUMMARY_OUT),
            "amount": amt,
            "direction": "in" if is_in else "out",
            "balance": bal,
            "opp_name": random.choice(OPP_IN if is_in else OPP_OUT),
            "opp_acct": "62%014d" % random.randint(0, 10 ** 14 - 1),
            "purpose": random.choice(PURPOSE_IN if is_in else PURPOSE_OUT),
        })
    return txs


def draw(pdf, title, header, rows, x_of, y0=90, lh=17, width=1180):
    """按给定列定义画一张表；header 为列名，rows 为 [[cell,...],...]。"""
    def new_page():
        pg = pdf.new_page(width=width, height=1250)
        pg.insert_text((40, 50), title, fontname=FONT, fontsize=15)
        for name, x in zip(header, x_of):
            pg.insert_text((x, y0), name, fontname=FONT, fontsize=10)
        pg.draw_line((40, y0 + 6), (width - 40, y0 + 6))
        return pg
    page = new_page()
    for r, cells in enumerate(rows):
        y = y0 + 22 + r * lh
        if y > 1200:
            page = new_page()
            y = y0 + 22
        for x, c in zip(x_of, cells):
            if c:
                page.insert_text((x, y), str(c), fontname=FONT, fontsize=8.5)
    return page


def fmt(v):
    return "{:,.2f}".format(v)


def build_icbc_style(txs, path):
    """版式一：借方/贷方分列（工建类对账单常见）"""
    header = ["交易日期", "摘要", "借方金额", "贷方金额", "余额", "对方账号", "对方户名", "用途"]
    x_of = [40, 150, 300, 430, 560, 700, 860, 1080]
    rows = [[t["date"], t["summary"],
             fmt(t["amount"]) if t["direction"] == "out" else "",
             fmt(t["amount"]) if t["direction"] == "in" else "",
             fmt(t["balance"]), t["opp_acct"], t["opp_name"], t["purpose"]] for t in txs]
    ins = [t for t in txs if t["direction"] == "in"]
    outs = [t for t in txs if t["direction"] == "out"]
    rows.append([])
    rows.append(["", "借方总笔数：%d" % len(outs), "借方总金额：%s" % fmt(sum(t["amount"] for t in outs))])
    rows.append(["", "贷方总笔数：%d" % len(ins), "贷方总金额：%s" % fmt(sum(t["amount"] for t in ins))])
    pdf = fitz.open()
    draw(pdf, "客户账户明细对账单（合成样例，非真实数据）", header, rows, x_of)
    pdf.save(path)
    return {"笔数": len(txs),
            "流出笔数": len(outs), "流出金额": round(sum(t["amount"] for t in outs), 2),
            "流入笔数": len(ins), "流入金额": round(sum(t["amount"] for t in ins), 2)}


def build_cmb_style(txs, path):
    """版式二：收入/支出分列 + 交易时间（股份制银行导出常见）"""
    header = ["交易日期", "交易时间", "收入", "支出", "余额", "交易类型", "对方户名", "备注"]
    x_of = [40, 150, 260, 370, 480, 610, 780, 1010]
    rows = [[t["date"], t["time"],
             fmt(t["amount"]) if t["direction"] == "in" else "",
             fmt(t["amount"]) if t["direction"] == "out" else "",
             fmt(t["balance"]), t["summary"], t["opp_name"], t["purpose"]] for t in txs]
    pdf = fitz.open()
    draw(pdf, "交易明细清单（合成样例，非真实数据）", header, rows, x_of)
    pdf.save(path)
    return {"笔数": len(txs),
            "流入笔数": sum(1 for t in txs if t["direction"] == "in"),
            "流出笔数": sum(1 for t in txs if t["direction"] == "out"),
            "流入金额": round(sum(t["amount"] for t in txs if t["direction"] == "in"), 2),
            "流出金额": round(sum(t["amount"] for t in txs if t["direction"] == "out"), 2)}


def main():
    os.makedirs(OUT, exist_ok=True)
    a = make_deals(68)
    b = make_deals(41, start_bal=52310.00)
    truth = {
        "a_借方贷方式.pdf": build_icbc_style(a, os.path.join(OUT, "a_借方贷方式.pdf")),
        "b_收入支出式.pdf": build_cmb_style(b, os.path.join(OUT, "b_收入支出式.pdf")),
    }
    truth["_说明"] = "全为程序生成的合成数据，用于验收解析器；不代表任何真实账户。"
    json.dump(truth, open(os.path.join(OUT, "truth.json"), "w", encoding="utf-8"),
              ensure_ascii=False, indent=2)
    print("已生成：")
    for k in truth:
        if k.startswith("_"):
            continue
        print("  samples/%s  %s" % (k, truth[k]))


if __name__ == "__main__":
    main()
