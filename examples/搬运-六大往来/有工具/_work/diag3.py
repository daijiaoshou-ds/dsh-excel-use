# -*- coding: utf-8 -*-
"""逐行打印 FJ / ZH 三张表的候选字段，定位缺失、串列、#REF!。只读。"""
import sys, io
from openpyxl import load_workbook

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

def rows(fn, sn, r0, r1, cols):
    wb = load_workbook("task/" + fn, data_only=True)
    ws = wb[sn]
    print("=" * 120)
    print(f"{fn} / {sn}  r{r0}..r{r1}")
    for r in range(r0, r1 + 1):
        out = []
        for c in cols:
            v = ws[f"{c}{r}"].value
            if isinstance(v, float):
                v = f"{v:,.2f}"
            out.append(f"{c}={v}" if v not in (None, "") else f"{c}=·")
        print(f" r{r:>3} " + " ".join(out))
    wb.close()

rows("FJ-其他应付款-甲公司.xlsx", "FJ-1明细表", 7, 34,
     ["A", "N", "M", "AG", "AH", "Q", "R", "S", "T", "U", "V",
      "AI", "AJ", "AK", "AL", "AM", "AN", "AO", "AP", "AR", "AS"])

rows("ZH-其他应收款-甲公司.xlsx", "ZH-1明细表", 7, 25,
     ["A", "C", "N", "M", "AE", "AF", "O", "P", "Q", "R", "S", "T",
      "AG", "AH", "AI", "AJ", "AK", "AL", "AM", "AN", "AP", "AQ", "AT", "AU"])

rows("ZH－其他应收款-乙公司.xlsx", "ZH-1明细表", 10, 35,
     ["A", "B", "D", "N", "O", "AF", "AG", "P", "Q", "R", "S", "T", "U",
      "AH", "AI", "AJ", "AK", "AL", "AM", "AN", "AO", "AQ", "AT", "AU"])
