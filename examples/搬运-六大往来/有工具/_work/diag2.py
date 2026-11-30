# -*- coding: utf-8 -*-
"""逐表取出候选字段的精确值与合计，供人工核对列口径。只读。"""
import sys, io
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter as L

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

def col(ws, c, r):
    return ws[f"{c}{r}"].value

def dump(fn, sn, d0, names, cols, last_total=None):
    wb = load_workbook("task/" + fn, data_only=True)
    ws = wb[sn]
    print("=" * 110)
    print(f"{fn} / {sn}  data from r{d0}")
    # 找到数据区最后一行：名称列非空且不像合计行
    namecol = names[0]
    last = d0
    for r in range(d0, ws.max_row + 1):
        v = col(ws, namecol, r)
        if isinstance(v, str) and v.strip() and not any(
            k in v for k in ("合计", "说明", "提供", "净额", "准备")
        ):
            last = r
    print(f"  名称列 {namecol} 最后一条业务行 = r{last}；行数 = {last - d0 + 1}")
    # 打印合计行候选（数据区之后 5 行）
    for r in range(last + 1, min(last + 8, ws.max_row + 1)):
        vals = [(c, col(ws, c, r)) for c in cols]
        if any(v not in (None, "") for _, v in vals):
            print(f"  [数据区后] r{r}: " + " | ".join(f"{c}={v}" for c, v in vals if v not in (None, "")))
    # 列合计
    print("  列合计(数据区):")
    for c in cols:
        s = 0.0
        n = 0
        for r in range(d0, last + 1):
            v = col(ws, c, r)
            if isinstance(v, (int, float)):
                s += v
                n += 1
        print(f"    {c}: sum={s:,.2f}  (数字格 {n})")
    wb.close()

AP_COLS = ["F", "D", "G", "AR", "AS", "AP", "AQ", "AV", "AW", "AX", "AY", "BH"]
dump("F2202-应付账款-甲公司.xlsx", "FD-1审定明细表", 6, ["C"], AP_COLS)
dump("FD-应付账款-乙公司.xlsx", "FD-1明细表2025", 6, ["C"], AP_COLS)
dump("FD-应付账款-丙公司.xlsx", "25年审定数", 6, ["C"], AP_COLS)

dump("FJ-其他应付款-甲公司.xlsx", "FJ-1明细表", 8, ["A"],
     ["A", "C", "M", "N", "O", "P", "AG", "AH", "Q", "R", "S", "T", "U", "V",
      "AI", "AJ", "AK", "AL", "AM", "AN", "AO", "AP", "AR", "AS"])
dump("ZH-其他应收款-甲公司.xlsx", "ZH-1明细表", 8, ["A"],
     ["A", "B", "C", "M", "N", "O", "AE", "AF", "W", "AG", "AH", "AI", "AJ",
      "AK", "AL", "AM", "AN", "AP", "AQ", "AT", "AU"])
dump("ZH－其他应收款-乙公司.xlsx", "ZH-1明细表", 11, ["B"],
     ["A", "B", "C", "D", "N", "O", "X", "AF", "AG", "AH", "AI", "AJ", "AK",
      "AL", "AM", "AN", "AO", "AQ"])
