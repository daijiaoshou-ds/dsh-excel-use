# -*- coding: utf-8 -*-
"""诊断：逐表打印表头/数据区/合计/账龄分桶/汇率逻辑，不改任何原件。"""
import sys, io
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

def L(n):  # 1-based col index -> letter
    return get_column_letter(n)

SOURCES = [
    ("甲公司", "应付账款", "F2202-应付账款-甲公司.xlsx", "FD-1审定明细表", 6),
    ("乙公司", "应付账款", "FD-应付账款-乙公司.xlsx", "FD-1明细表2025", 6),
    ("丙公司", "应付账款", "FD-应付账款-丙公司.xlsx", "25年审定数", 6),
    ("甲公司", "其他应付款", "FJ-其他应付款-甲公司.xlsx", "FJ-1明细表", 8),
    ("甲公司", "其他应收款", "ZH-其他应收款-甲公司.xlsx", "ZH-1明细表", 8),
    ("乙公司", "其他应收款", "ZH－其他应收款-乙公司.xlsx", "ZH-1明细表", 11),
]

for ent, subj, fn, sn, d0 in SOURCES:
    p = "task/" + fn
    wb = load_workbook(p, data_only=True)
    ws = wb[sn]
    print("=" * 100)
    print(f"{ent} · {subj} · {fn} / {sn}  dims={ws.dimensions} max_row={ws.max_row} max_col={ws.max_column}")
    print("merged:", [str(r) for r in ws.merged_cells.ranges][:25])
    # 打印前 12 行前 8 列的文本，帮助定位表头与数据起始
    for r in range(1, min(13, ws.max_row + 1)):
        vals = []
        for c in range(1, min(9, ws.max_column + 1)):
            v = ws.cell(r, c).value
            if v not in (None, ""):
                vals.append(f"{L(c)}={str(v)[:28]}")
        if vals:
            print(f"  r{r}: " + " | ".join(vals))
    wb.close()
