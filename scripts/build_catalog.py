# -*- coding: utf-8 -*-
"""生成三表目录（永久/长期/短期），版式对齐《附件3 管理类档案目录》。

用法（一般由 archive_run.py 调用，也可单独用 csv 驱动）：
    python build_catalog.py --rows rows.csv --year 2026 --company 九建公司 --out 目录.xlsx
rows.csv 表头：期限,部门,序号,题名,收发文,文号,责任者,日期,关联件数,归档路径
"""
from pathlib import Path
import argparse
import csv
import datetime
import sys

SHEET_OF = {"永久": "永久", "长期": "长期", "短期": "短期"}
RETENTION = {"永久": "永久", "长期": "30年", "短期": "10年"}


def dept_rank(name):
    """部门块顺序：与分类表一致的拼音序，未识别部门排最后。"""
    try:
        from classify import DEPT_NAMES
        order = DEPT_NAMES
    except ImportError:
        order = []
    return (order.index(name), name) if name in order else (len(order), name or "")
HEADERS = ["序号", "档号", "收发文", "文号", "责任者", "题名", "日期", "保管期限", "归档机构",
           "归档路径"]
HEADERS_SHORT = HEADERS[:-1] + ["关联说明"]
WIDTHS = {"A": 6.0, "B": 29.0, "C": 8.0, "D": 36.0, "E": 10.0, "F": 62.0,
          "G": 16.0, "H": 10.0, "I": 34.0, "J": 70.0}


def _dt(value):
    if isinstance(value, datetime.datetime):
        return value
    if isinstance(value, datetime.date):
        return datetime.datetime(value.year, value.month, value.day)
    s = (value or "").strip()
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y年%m月%d日", "%Y%m%d"):
        try:
            return datetime.datetime.strptime(s, fmt)
        except ValueError:
            continue
    return None


def build(rows, out_path, year, company, unit_code="SIGJ09"):
    """rows: [{期限,部门,序号,题名,收发文,文号,责任者,日期,关联件数,归档路径,档号}]"""
    try:
        import openpyxl
        from openpyxl.styles import Alignment, Border, Font, Side
    except ImportError as exc:  # pragma: no cover
        raise RuntimeError("生成目录表需要 openpyxl：pip install openpyxl") from exc

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    thin = Side(style="thin")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    font = Font(name="宋体", size=11)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for period in ("永久", "长期", "短期"):
        ws = wb.create_sheet(period)
        group = sorted([r for r in rows if r["期限"] == period],
                       key=lambda r: (dept_rank(r["部门"]), int(r["序号"])))
        units = len({r["档号"] for r in group})
        ws.append(["%s%s年%s管理类档案目录" % (company, year, period)])
        ws.append(["共 %d 个归档单元、%d 条文件记录，按归档机构和档号排序" % (units, len(group))])
        ws.append(HEADERS if period == "永久" else HEADERS_SHORT)
        for r in group:
            notes = ""
            if period != "永久":
                n = int(r.get("关联件数") or 1)
                notes = r.get("关联说明") or ("关联归档，共%d件" % n if n > 1 else "")
            ws.append([int(r["序号"]), r["档号"], r.get("收发文", ""), r.get("文号", ""),
                       r.get("责任者", ""), r["题名"], _dt(r.get("日期")),
                       RETENTION[period], r["部门"],
                       r.get("归档路径", "") if period == "永久" else notes])
        ws.merge_cells("A1:J1")
        ws.merge_cells("A2:J2")
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=10):
            for cell in row:
                cell.font = font
                cell.alignment = center
                if cell.row >= 3:
                    cell.border = border
        for row in range(4, ws.max_row + 1):
            ws.row_dimensions[row].height = 28.8
            ws.cell(row=row, column=7).number_format = 'yyyy"年"m"月"d"日";@'
        for col, width in WIDTHS.items():
            ws.column_dimensions[col].width = width
        ws.freeze_panes = "A4"
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return out_path


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--rows", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--year", required=True)
    ap.add_argument("--company", default="九建公司")
    ap.add_argument("--unit-code", default="SIGJ09")
    a = ap.parse_args()
    with open(a.rows, encoding="utf-8-sig") as f:
        rows = []
        for r in csv.DictReader(f):
            r["序号"] = int(r["序号"])
            rows.append(r)
    print(build(rows, a.out, a.year, a.company, a.unit_code))
    return 0


if __name__ == "__main__":
    sys.exit(main())
