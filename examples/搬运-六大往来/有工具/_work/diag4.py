# -*- coding: utf-8 -*-
"""核对丙公司 937 行数据区、合计行自洽性、币种分布、关联方分布。只读。"""
import sys, io
from collections import Counter
from openpyxl import load_workbook

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

wb = load_workbook("task/FD-应付账款-丙公司.xlsx", data_only=True)
ws = wb["25年审定数"]
print("丙公司 行扫描 C/D/G/AS/AV..AY/BH/A/BI")
for r in [6, 7, 200, 201, 202, 205, 206, 207, 400, 700, 935, 936, 937, 938, 939, 940, 941, 942, 943, 944, 945, 946]:
    vals = {c: ws[f"{c}{r}"].value for c in ["A", "B", "C", "D", "G", "AS", "AV", "AW", "AX", "AY", "BH", "BI"]}
    print(f" r{r:>4} " + " ".join(f"{k}={v}" for k, v in vals.items() if v not in (None, "")))

# 数据区统计
d0, d1 = 6, 942
cur = Counter()
rel = Counter()
nz = 0
sumAS = sumAV = sumAW = sumAX = sumAY = 0.0
for r in range(d0, d1 + 1):
    cur[ws[f"D{r}"].value] += 1
    rel[ws[f"G{r}"].value] += 1
    v = ws[f"AS{r}"].value
    if isinstance(v, (int, float)) and abs(v) > 1e-9:
        nz += 1
    for nm in ["AS", "AV", "AW", "AX", "AY"]:
        x = ws[f"{nm}{r}"].value
        if isinstance(x, (int, float)):
            if nm == "AS": sumAS += x
            elif nm == "AV": sumAV += x
            elif nm == "AW": sumAW += x
            elif nm == "AX": sumAX += x
            else: sumAY += x
print(f"\n数据行 {d0}..{d1} = {d1-d0+1} 行；AS 非零行 {nz}")
print("币种分布:", dict(cur))
print("关联方分布:", dict(rel))
print(f"SUM AS={sumAS:,.2f}  AV={sumAV:,.2f} AW={sumAW:,.2f} AX={sumAX:,.2f} AY={sumAY:,.2f}")
print(f"账龄合计={sumAV+sumAW+sumAX+sumAY:,.2f}  差={sumAS-(sumAV+sumAW+sumAX+sumAY):,.6f}")
print("合计行 r944:", {c: ws[f"{c}944"].value for c in ["AS", "AV", "AW", "AX", "AY"]})
print("r945/r946:", ws["AS945"].value, ws["AS946"].value)
print("r944 公式:", {c: ws[f"{c}944"].value for c in ["AS"]})
wb.close()

print("\n" + "=" * 90)
print("其余四张表：币种/关联方分布 + 合计行自洽")
SPEC = [
    ("F2202-应付账款-甲公司.xlsx", "FD-1审定明细表", 6, 30, "G", "D", "AS", ["AV", "AW", "AX", "AY"], 39),
    ("FD-应付账款-乙公司.xlsx", "FD-1明细表2025", 6, 45, "G", "D", "AS", ["AV", "AW", "AX", "AY"], 47),
]
for fn, sn, d0, d1, relc, curc, asc, agc, tr in SPEC:
    wb = load_workbook("task/" + fn, data_only=True)
    ws = wb[sn]
    cur = Counter()
    rel = Counter()
    tot = 0.0
    ag = {c: 0.0 for c in agc}
    for r in range(d0, d1 + 1):
        cur[ws[f"{curc}{r}"].value] += 1
        rel[ws[f"{relc}{r}"].value] += 1
        v = ws[f"{asc}{r}"].value
        if isinstance(v, (int, float)):
            tot += v
        for c in agc:
            x = ws[f"{c}{r}"].value
            if isinstance(x, (int, float)):
                ag[c] += x
    print(f"\n{fn}: 币种={dict(cur)} 关联方={dict(rel)}")
    print(f"  SUM {asc}={tot:,.2f} 合计行={ws[f'{asc}{tr}'].value} 差={tot - (ws[f'{asc}{tr}'].value or 0):,.6f}")
    print(f"  账龄 {ag} 合计行={{c: ws[f'{{c}}{tr}'].value}}".replace("{c: ws[f'{c}" + str(tr) + "'].value}", ""))
    print("  合计行账龄:", {c: ws[f"{c}{tr}"].value for c in agc})
    print(f"  账龄和={sum(ag.values()):,.2f}  差={tot - sum(ag.values()):,.6f}")
    wb.close()
