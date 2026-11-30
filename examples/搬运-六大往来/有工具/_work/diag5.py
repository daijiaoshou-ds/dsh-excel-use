# -*- coding: utf-8 -*-
"""丙公司非人民币与非1汇率行、三张应付账款的汇率/外币口径检查。只读。"""
import sys, io
from openpyxl import load_workbook

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

def scan(fn, sn, d0, d1, label):
    wb = load_workbook("task/" + fn, data_only=True)
    ws = wb[sn]
    print("=" * 105)
    print(f"{label}: {fn} / {sn} r{d0}..r{d1}")
    print(" 非人民币/汇率≠1 的行：")
    n = 0
    for r in range(d0, d1 + 1):
        cur = ws[f"D{r}"].value
        rate = ws[f"AP{r}"].value
        if cur not in (None, "人民币") or (isinstance(rate, (int, float)) and abs(rate - 1) > 1e-9):
            n += 1
            if n <= 70:
                print(f"   r{r:>4} 币种={cur:<5} 汇率={rate} 外币={ws[f'AR{r}'].value} 本币={ws[f'AS{r}'].value} "
                      f"账龄AV={ws[f'AV{r}'].value} AW={ws[f'AW{r}'].value} AX={ws[f'AX{r}'].value} AY={ws[f'AY{r}'].value}")
    print(f"   …共 {n} 行")
    # 本币≠账龄和 的行
    bad = []
    for r in range(d0, d1 + 1):
        asub = ws[f"AS{r}"].value
        if not isinstance(asub, (int, float)):
            continue
        s = sum(v for v in (ws[f"AV{r}"].value, ws[f"AW{r}"].value, ws[f"AX{r}"].value, ws[f"AY{r}"].value)
                if isinstance(v, (int, float)))
        if abs(asub - s) > 0.005:
            bad.append((r, asub, s, round(asub - s, 2)))
    print(f"  [本币 ≠ 账龄合计] 行数={len(bad)}")
    for r, a, s, d in bad[:15]:
        print(f"   r{r:>4} AS={a:,.2f} 账龄和={s:,.2f} 差={d:,.2f}")
    # 外币/本币 关系检查：外币非0 且 汇率有效 时 外币*汇率 ?= 本币
    mism = []
    for r in range(d0, d1 + 1):
        f_, rate, l_ = ws[f"AR{r}"].value, ws[f"AP{r}"].value, ws[f"AS{r}"].value
        if isinstance(f_, (int, float)) and abs(f_) > 1e-9 and isinstance(rate, (int, float)) and rate:
            if isinstance(l_, (int, float)) and abs(f_ * rate - l_) > 1:
                mism.append((r, f_, rate, l_, round(f_ * rate, 2)))
    print(f"  [外币×汇率 ≠ 本币] 行数={len(mism)}")
    for r, f_, rate, l_, p in mism[:10]:
        print(f"   r{r:>4} 外币={f_:,.2f} × {rate} = {p:,.2f} vs 本币={l_:,.2f}")
    wb.close()

scan("F2202-应付账款-甲公司.xlsx", "FD-1审定明细表", 6, 30, "甲-应付账款")
scan("FD-应付账款-乙公司.xlsx", "FD-1明细表2025", 6, 45, "乙-应付账款")
scan("FD-应付账款-丙公司.xlsx", "25年审定数", 6, 942, "丙-应付账款")
