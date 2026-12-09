#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""验收：解析结果必须与生成样例时的真值逐项相等（笔数、收支笔数、收支金额到分）。

跑法：python3 verify.py
输出 ok / 失配明细，退出码 0=全过、1=有失配。
"""
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import bstmt as B

HERE = os.path.dirname(os.path.abspath(__file__))
SAMPLES = os.path.join(HERE, "samples")
KEYS = ["笔数", "流入笔数", "流入金额", "流出笔数", "流出金额"]


def main():
    truth = json.load(open(os.path.join(SAMPLES, "truth.json"), encoding="utf-8"))
    bad = 0
    for name, expect in truth.items():
        if name.startswith("_"):
            continue
        path = os.path.join(SAMPLES, name)
        if not os.path.exists(path):
            print("缺样例：%s（先跑 python3 gen_samples.py）" % name)
            return 1
        tx, sub, _ = B.parse_pdf(path)
        B.normalize(tx)
        rep = B.summarize(tx, B.check_chain(tx), sub, 0)
        diffs = [(k, expect[k], rep[k]) for k in KEYS if expect[k] != rep[k]]
        if diffs:
            bad += 1
            print("✗ %s" % name)
            for k, a, b in diffs:
                print("    %-6s 真值=%s 解析=%s" % (k, a, b))
        else:
            print("✓ %s  %d 笔 入%d笔/%s 出%d笔/%s 全部对上"
                  % (name, rep["笔数"], rep["流入笔数"], format(rep["流入金额"], ",.2f"),
                     rep["流出笔数"], format(rep["流出金额"], ",.2f")))
    print("\n结果：%s" % ("全部通过" if not bad else "%d 个样例失配" % bad))
    return 0 if not bad else 1


if __name__ == "__main__":
    sys.exit(main())
