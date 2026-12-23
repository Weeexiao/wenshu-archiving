# -*- coding: utf-8 -*-
"""用一份已完成的目录表回测期限建议规则（只读，不改任何文件）。

用法：
    python tests/eval_rules.py --catalog "九建公司2025年管理类档案目录.xlsx"

输出总准确率、按置信度分组的准确率，以及判错清单，便于微调脚本里的规则。
"""
from pathlib import Path
import argparse
import sys
from collections import defaultdict

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))
import classify  # noqa: E402


def load_catalog(path):
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    rows = []
    for sheet in ("永久", "长期", "短期"):
        if sheet not in wb.sheetnames:
            continue
        ws = wb[sheet]
        for r in ws.iter_rows(min_row=4, max_col=10, values_only=True):
            if not r[1]:
                continue
            rows.append(dict(sheet=sheet, code=str(r[1]), title=r[5] or "",
                             period=r[7] or "", dept=r[8] or ""))
    wb.close()
    return rows


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--catalog", required=True)
    ap.add_argument("--show", type=int, default=25)
    a = ap.parse_args()
    rows = load_catalog(a.catalog)
    if not rows:
        print("目录表没有可回测的数据行")
        return 2
    stat = defaultdict(lambda: [0, 0])
    misses = []
    for r in rows:
        truth = {"永久": "永久", "长期": "30年", "短期": "10年"}.get(r["period"], r["period"])
        s = classify.suggest_period(r["title"], r["dept"])
        got = s["期限"] or "待判定"
        hit = got == truth
        key = s["置信"] if got != "待判定" else "待判定"
        stat[key][0] += 1
        stat[key][1] += 1 if hit else 0
        if not hit:
            misses.append((truth, got, r["dept"], r["title"][:40]))
    n = len(rows)
    hit = sum(v[1] for v in stat.values())
    print("回测样本 %d 条，期限建议准确率 %.1f%%" % (n, 100.0 * hit / n))
    for k in ("高", "中", "低", "待判定"):
        if k in stat:
            c, h = stat[k]
            print("  %-3s %4d 条 准确 %5.1f%%" % (k, c, 100.0 * h / c if c else 0))
    print("\n判错前 %d 条：" % min(a.show, len(misses)))
    for m in misses[: a.show]:
        print("   实际%s → 建议%s | %s | %s" % m)
    return 0


if __name__ == "__main__":
    sys.exit(main())
