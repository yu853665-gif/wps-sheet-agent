# -*- coding: utf-8 -*-
"""
把种子表导成 reset-seed.mjs 能回灌的 JSON。

为什么要它：跑题库时 Agent 会动手（实测 A4 直接建了张「总表」、B2 覆盖了
汇总!B3:C4），下一题跑的就是被改过的表，结论全不可信。
开跑前必须复位，而复位要一份「出厂状态」。

导出内容：
  · values —— 每张表的二维值矩阵，日期转成 Excel 序列号（写回去才还是日期）
  · formats —— 需要还原的数字格式，按列归并成区间（如 成绩明细!G3:G44 → yyyy-mm-dd）
  · merges —— 合并区清单
  · order —— 表顺序（新建的表要删掉、顺序要摆回去）

用法：python tests/export-seed.py
输出：tests/seed.json
"""
import json
from datetime import date, datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

HERE = Path(__file__).resolve().parent
SRC = HERE / "种子表-2026春季学分绩点.xlsx"
OUT = HERE / "seed.json"

EPOCH = date(1899, 12, 30)


def to_excel_serial(d):
    if isinstance(d, datetime):
        d = d.date()
    return (d - EPOCH).days


wb = load_workbook(SRC)
data = {"book": SRC.name, "order": wb.sheetnames, "sheets": {}}

for ws in wb:
    rows = []
    for row in ws.iter_rows():
        cells = []
        for c in row:
            v = c.value
            if isinstance(v, (datetime, date)):
                v = to_excel_serial(v)
            cells.append(v)
        rows.append(cells)

    # 数字格式：按 (列, 格式) 归并成连续区间
    fmt_map = {}
    for row in ws.iter_rows():
        for c in row:
            nf = c.number_format
            if not nf or nf == "General" or c.value is None:
                continue
            fmt_map.setdefault((c.column_letter, nf), []).append(c.row)

    formats = []
    for (col, nf), rs in fmt_map.items():
        rs.sort()
        start = prev = rs[0]
        for r in rs[1:] + [None]:
            if r is not None and r == prev + 1:
                prev = r
                continue
            formats.append({
                "range": f"{col}{start}:{col}{prev}",
                "numberFormat": nf
            })
            if r is not None:
                start = prev = r

    data["sheets"][ws.title] = {
        "values": rows,
        "formats": formats,
        "merges": [str(m) for m in ws.merged_cells.ranges],
        "cols": ws.max_column,
        "rows": ws.max_row
    }

OUT.write_text(json.dumps(data, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")
print("saved:", OUT, f"{OUT.stat().st_size / 1024:.1f} KB")
for k, v in data["sheets"].items():
    print(f"  {k}: {v['rows']}×{v['cols']}  合并 {len(v['merges'])}  格式区间 {len(v['formats'])}")
