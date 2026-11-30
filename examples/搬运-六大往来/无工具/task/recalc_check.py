# -*- coding: utf-8 -*-
"""独立引擎复算校验：把 office_recalculate 重算出的文件与交付文件的缓存值逐格比对。
用法： python recalc_check.py <重算后的xlsx路径>
"""
import os, sys
from decimal import Decimal
from openpyxl import load_workbook

os.chdir(os.path.dirname(os.path.abspath(__file__)))
if len(sys.argv) < 2:
    sys.exit("用法: python recalc_check.py <重算后的xlsx>")
RECALC = sys.argv[1]
dec = lambda v: Decimal(str(v)) if v is not None else Decimal(0)

a = load_workbook("六大往来-2025_已搬运.xlsx", data_only=True)["六大往来"]
b = load_workbook(RECALC, data_only=True)["六大往来"]
print("交付文件末行:", a.max_row, " 重算文件末行:", b.max_row)
bad = []
for r in range(4, a.max_row + 1):
    for c in "GIKLMNOPQRST":
        va, vb = a[f"{c}{r}"].value, b[f"{c}{r}"].value
        if va is None and vb is None:
            continue
        if abs(dec(va) - dec(vb)) > Decimal("0.005"):
            bad.append((r, c, va, vb))
print("重算≠缓存 的单元格数:", len(bad), "（应为 0）")
for x in bad[:20]:
    print("   ", x)
print("K2 重算 =", b["K2"].value, " 缓存 =", a["K2"].value)
print("第1行账龄 重算 =", [b[f"{c}1"].value for c in "MNOPQRST"])
