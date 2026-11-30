# -*- coding: utf-8 -*-
"""汇总统计 + 与六个底稿合计的独立对账（数据源：交付文件本身）。"""
import os
from decimal import Decimal, ROUND_HALF_UP
from openpyxl import load_workbook

os.chdir(os.path.dirname(os.path.abspath(__file__)))
Q2 = Decimal("0.01")
RND = lambda x: x.quantize(Q2, rounding=ROUND_HALF_UP)
dec = lambda v: Decimal(str(v)) if v is not None else Decimal(0)

ws = load_workbook("六大往来-2025_已搬运.xlsx", data_only=True)["六大往来"]
data = []
for r in range(4, ws.max_row + 1):
    data.append(dict(主体=ws[f"B{r}"].value, 名称=ws[f"C{r}"].value, 科目=ws[f"D{r}"].value,
                     关联方=ws[f"E{r}"].value, 币种=ws[f"F{r}"].value, 原币=dec(ws[f"G{r}"].value),
                     汇率1=dec(ws[f"H{r}"].value), 本位币=dec(ws[f"I{r}"].value),
                     汇率2=dec(ws[f"J{r}"].value), 人民币=dec(ws[f"K{r}"].value),
                     坏账=dec(ws[f"L{r}"].value)))
print("数据行数:", len(data))

def group(keys):
    out = {}
    for d in data:
        k = tuple(d[x] for x in keys)
        g = out.setdefault(k, [0, Decimal(0), Decimal(0)])
        g[0] += 1
        g[1] += d["人民币"]
        g[2] += d["坏账"]
    return out

for keys in (["主体", "关联方"], ["关联方"], ["主体"], ["科目"], ["科目", "关联方"]):
    print(f"\n—— 按 {' × '.join(keys)} ——")
    tot = [0, Decimal(0), Decimal(0)]
    for k, v in sorted(group(keys).items()):
        print(f"  {' × '.join(k):<14} 行数 {v[0]:>4}   人民币 {v[1]:>18,.2f}   坏账准备 {v[2]:>14,.2f}")
        tot[0] += v[0]; tot[1] += v[1]; tot[2] += v[2]
    print(f"  {'合计':<14} 行数 {tot[0]:>4}   人民币 {tot[1]:>18,.2f}   坏账准备 {tot[2]:>14,.2f}")

zero = sum(1 for d in data if d["人民币"] == 0 and all(dec(ws[f"{c}{4+i}"].value) == 0 for c in "MNOPQR" for i in [0]))
zero = sum(1 for i, d in enumerate(data)
           if d["人民币"] == 0 and all(dec(ws[f"{c}{4+i}"].value) == 0 for c in "MNOPQR"))
print("\n零余额明细行:", zero, "/", len(data))

# 独立对账：六个底稿合计 × 主体折算率
FACT = {"甲公司": Decimal("7.0288"),
        "乙公司": Decimal("7.0288") / Decimal("26265"),
        "丙公司": Decimal("1")}
SRC = [("甲公司", "应付账款", Decimal("7480567.04")),
       ("乙公司", "应付账款", Decimal("112736457670.12")),
       ("丙公司", "应付账款", Decimal("91712408.16")),
       ("甲公司", "其他应付款", Decimal("68670.90")),
       ("甲公司", "其他应收款", Decimal("83222.39")),
       ("乙公司", "其他应收款", Decimal("182178227311.75"))]
print("\n—— 独立对账（底稿合计金额 × 折算率 vs 明细汇总）——")
s = Decimal(0)
for ent, sub, amt in SRC:
    rmb = RND(amt * FACT[ent])
    s += rmb
    got = sum(d["人民币"] for d in data if d["主体"] == ent and d["科目"] == sub)
    print(f"  {ent} {sub:<6} 底稿本位币 {amt:>20,.2f} × {FACT[ent]:.12f} = {rmb:>16,.2f}  "
          f"明细汇总 {got:>16,.2f}  差 {got-rmb:>8,.2f}")
print(f"  六项合计 {s:,.2f}   明细总合计 {sum(d['人民币'] for d in data):,.2f}   "
      f"差 {sum(d['人民币'] for d in data)-s:,.2f}")
