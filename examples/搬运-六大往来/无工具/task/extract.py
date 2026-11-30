# -*- coding: utf-8 -*-
"""从 6 个明细底稿抽取六大往来明细 -> extracted.json + extracted.csv，并做源内合计核对。"""
import os, json, csv, sys
from decimal import Decimal, ROUND_HALF_UP, getcontext
from openpyxl import load_workbook

getcontext().prec = 40
os.chdir(os.path.dirname(os.path.abspath(__file__)))

D = lambda x: Decimal(str(x)) if x is not None else Decimal(0)
R2 = lambda x: x.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

# 各主体：本位币 + 人民币/本位币 折算率
ENT = {
    "甲公司": {"func": "美元",   "rmb_per_func": Decimal("7.0288")},
    "乙公司": {"func": "越南盾", "rmb_per_func": Decimal("7.0288") / Decimal("26265")},
    "丙公司": {"func": "人民币", "rmb_per_func": Decimal("1")},
}
# 外币 -> 人民币 参考汇率（仅用于交叉核对）
REF_RMB = {"美元": Decimal("7.0288"), "越南盾": Decimal("7.0288")/Decimal("26265"),
           "人民币": Decimal("1"), "港币": Decimal("0.90323"), "欧元": Decimal("8.2355"),
           "澳元": Decimal("4.6892"), "英镑": Decimal("9.4346")}

rows = []      # 抽取结果
issues = []    # 发现的问题
zero_rows = 0  # 余额、账龄均为 0 的明细行（原底稿保留的零余额供应商）

def get(ws, col, r, wbv=None):
    return ws[f"{col}{r}"].value

def load(f, s):
    wb = load_workbook(f, data_only=True)
    return wb, wb[s]

# ---------------- A. 应付账款（FD-1 模板，甲/乙/丙） ----------------
AP_SRC = [
    ("F2202-应付账款-甲公司.xlsx", "FD-1审定明细表", "甲公司", 6, 30, 39),
    ("FD-应付账款-乙公司.xlsx",    "FD-1明细表2025", "乙公司", 6, 45, 47),
    ("FD-应付账款-丙公司.xlsx",    "25年审定数",    "丙公司", 6, 942, 944),
]
for f, s, ent, r1, r2, rtot in AP_SRC:
    wb, ws = load(f, s)
    names_f = [ws[f"F{r}"].value for r in range(r1, r2 + 1)]
    names_f = [n for n in names_f if n]
    use_col = "F"
    if len(set(names_f)) <= 1:
        use_col = "C"
        issues.append(f"{ent} 应付账款：{s} 的「供应商全称」(F列) 全部为 {names_f[0]!r}，"
                      f"无区分度，改取「供应商简称」(C列)。")
    sub_func = sub_rmb = Decimal(0)
    sub_age = [Decimal(0)] * 4
    for r in range(r1, r2 + 1):
        name = ws[f"{use_col}{r}"].value
        if not name:
            continue
        ccy     = ws[f"D{r}"].value
        rel     = ws[f"G{r}"].value
        cur_fx  = R2(D(ws[f"AR{r}"].value))   # 审定数(外币)
        cur_loc = R2(D(ws[f"AS{r}"].value))   # 审定数(本位币)
        ap_rate = ws[f"AP{r}"].value          # 底稿期末汇率
        age = [R2(D(ws[f"{c}{r}"].value)) for c in ("AV", "AW", "AX", "AY")]
        if not (cur_fx or cur_loc or any(age)):
            zero_rows += 1
        ent_cfg = ENT[ent]
        rmb = R2(cur_loc * ent_cfg["rmb_per_func"])
        orig = cur_fx if cur_fx != 0 else cur_loc
        rate1 = (cur_loc / orig) if orig != 0 else Decimal(1)
        rate2 = (rmb / orig) if orig != 0 else ent_cfg["rmb_per_func"]
        # 记录底稿期末汇率与金额反推汇率的差异
        if ap_rate not in (None, "") and orig != 0:
            implied = (cur_loc / orig)
            if abs(Decimal(str(ap_rate)) - implied) > Decimal("0.0005") * max(abs(implied), Decimal(1)):
                issues.append(f"{ent} 应付账款 r{r}（{name}）：期末汇率 {ap_rate} 与 "
                              f"本位币/原币反推汇率 {implied:.6f} 不符（金额按 {implied:.6f} 折算）。")
        rows.append(dict(src=f, sheet=s, srcrow=r, 主体=ent, 名称=str(name).strip(), 科目="应付账款",
                         关联方=("是" if rel == "是" else "否"), 币种=ccy,
                         原币=orig, 汇率1=rate1, 本位币=cur_loc, 汇率2=rate2, 人民币=rmb,
                         账龄本位币=age, 账龄源列="AV-AY"))
        sub_func += cur_loc
        sub_rmb += rmb
        for i in range(4):
            sub_age[i] += age[i]
    tot = R2(D(ws[f"AS{rtot}"].value))
    tot_age = [R2(D(ws[f"{c}{rtot}"].value)) for c in ("AV", "AW", "AX", "AY")]
    print(f"[AP] {ent:<4} 行数={sum(1 for x in rows if x['主体']==ent and x['科目']=='应付账款')} "
          f"Σ本位币={sub_func} 底稿合计={tot} 差={sub_func-tot} | "
          f"Σ人民币={sub_rmb} | Σ账龄={sum(sub_age)} 底稿={sum(tot_age)} 差={sum(sub_age)-sum(tot_age)}")
    wb.close()

# ---------------- B. 其他应付款（FJ-1 模板，甲公司） ----------------
f, s, ent = "FJ-其他应付款-甲公司.xlsx", "FJ-1明细表", "甲公司"
wb, ws = load(f, s)
sub_func = sub_rmb = Decimal(0); sub_age = [Decimal(0)] * 6
for r in range(8, 28):
    name = ws[f"A{r}"].value
    if not name:
        continue
    ccy  = ws[f"N{r}"].value
    rel  = ws[f"AO{r}"].value
    cur_fx = R2(D(ws[f"AG{r}"].value))     # 审定 原币
    if cur_fx == 0:
        cur_fx = R2(D(ws[f"L{r}"].value))  # 期末余额(外币)
    cur_loc = R2(D(ws[f"AH{r}"].value))    # 审定 本位币
    age = [R2(D(ws[f"{c}{r}"].value)) for c in ("AI", "AJ", "AK", "AL", "AM", "AN")]
    ent_cfg = ENT[ent]
    rmb = R2(cur_loc * ent_cfg["rmb_per_func"])
    orig = cur_fx if cur_fx != 0 else cur_loc
    rate1 = (cur_loc / orig) if orig != 0 else Decimal(1)
    rate2 = (rmb / orig) if orig != 0 else ent_cfg["rmb_per_func"]
    rows.append(dict(src=f, sheet=s, srcrow=r, 主体=ent, 名称=str(name).strip(), 科目="其他应付款",
                     关联方=("是" if rel == "是" else "否"), 币种=ccy, 原币=orig, 汇率1=rate1,
                     本位币=cur_loc, 汇率2=rate2, 人民币=rmb, 账龄本位币=age, 账龄源列="AI-AN"))
    sub_func += cur_loc; sub_rmb += rmb
    for i in range(6):
        sub_age[i] += age[i]
tot = R2(D(ws["AH28"].value)); tot_age = [R2(D(ws[f"{c}28"].value)) for c in ("AI","AJ","AK","AL","AM","AN")]
print(f"[FJ] {ent} 其他应付款 行数={sum(1 for x in rows if x['科目']=='其他应付款')} "
      f"Σ本位币={sub_func} 底稿合计={tot} 差={sub_func-tot} | Σ人民币={sub_rmb} | "
      f"Σ账龄={sum(sub_age)} 底稿={sum(tot_age)} 差={sum(sub_age)-sum(tot_age)}")
wb.close()

# ---------------- C. 其他应收款（ZH-1 模板 x2） ----------------
ZH_SRC = [
    ("ZH-其他应收款-甲公司.xlsx", "ZH-1明细表", "甲公司", 8, 19, "20", "AM", ("AG","AH","AI","AJ","AK","AL")),
    ("ZH－其他应收款-乙公司.xlsx", "ZH-1明细表", "乙公司", 8, 22, "23", "AN", ("AH","AI","AJ","AK","AL","AM")),
]
RATES = [Decimal("0.05"), Decimal("0.15"), Decimal("0.5"), Decimal("1"), Decimal("1"), Decimal("1")]
prov_tot = {}
for f, s, ent, r1, r2, rtot, relcol, agecols in ZH_SRC:
    wb, ws = load(f, s)
    name_col = "B" if "乙公司" in ent else "A"   # 乙公司表 A=债务人编码, B=债务人名称
    sub_func = sub_rmb = Decimal(0); sub_age = [Decimal(0)] * 6; sub_prov = Decimal(0)
    for r in range(r1, r2 + 1):
        name = ws[f"{name_col}{r}"].value
        if not name:
            continue
        ccy = ws[f"{'O' if ent == '乙公司' else 'N'}{r}"].value
        rel = ws[f"{relcol}{r}"].value
        cur_fx  = R2(D(ws[f"AF{r}"].value)) if ent == "乙公司" else R2(D(ws[f"AE{r}"].value))
        cur_loc = R2(D(ws[f"AG{r}"].value)) if ent == "乙公司" else R2(D(ws[f"AF{r}"].value))
        age = [R2(D(ws[f"{c}{r}"].value)) for c in agecols]
        ent_cfg = ENT[ent]
        rmb = R2(cur_loc * ent_cfg["rmb_per_func"])
        orig = cur_fx if cur_fx != 0 else cur_loc
        rate1 = (cur_loc / orig) if orig != 0 else Decimal(1)
        rate2 = (rmb / orig) if orig != 0 else ent_cfg["rmb_per_func"]
        is_rel = (rel == "是")
        prov = Decimal(0) if is_rel else sum(a * t for a, t in zip(age, RATES))
        rows.append(dict(src=f, sheet=s, srcrow=r, 主体=ent, 名称=str(name).strip(), 科目="其他应收款",
                         关联方=("是" if is_rel else "否"), 币种=ccy, 原币=orig, 汇率1=rate1,
                         本位币=cur_loc, 汇率2=rate2, 人民币=rmb, 账龄本位币=age,
                         账龄源列="-".join(agecols), 坏账准备=prov, 坏账准备本位币=True))
        sub_func += cur_loc; sub_rmb += rmb; sub_prov += prov
        for i in range(6):
            sub_age[i] += age[i]
    tot = R2(D(ws[f"AG{rtot}"].value)) if ent == "乙公司" else R2(D(ws[f"AF{rtot}"].value))
    tot_age = [R2(D(ws[f"{c}{rtot}"].value)) for c in agecols]
    prov_row = 24 if ent == "乙公司" else 21
    src_prov = D(ws[f"AG{prov_row}"].value) if ent == "乙公司" else D(ws[f"AF{prov_row}"].value)
    prov_tot[ent] = (sub_prov, src_prov)
    print(f"[ZH] {ent} 其他应收款 行数={sum(1 for x in rows if x['科目']=='其他应收款' and x['主体']==ent)} "
          f"Σ本位币={sub_func} 底稿合计={tot} 差={sub_func-tot} | Σ人民币={sub_rmb} | "
          f"Σ账龄={sum(sub_age)} 底稿={sum(tot_age)} 差={sum(sub_age)-sum(tot_age)} | "
          f"坏账准备(本位币) 我算={sub_prov} 底稿={src_prov}")
    wb.close()

print("\n总行数:", len(rows))
from collections import Counter
print("行数 主体x关联方:", Counter((x["主体"], x["关联方"]) for x in rows))
print("行数 科目x关联方:", Counter((x["科目"], x["关联方"]) for x in rows))
print("币种:", Counter(x["币种"] for x in rows))
print("Σ人民币 总:", sum(x["人民币"] for x in rows))

# 序列化（Decimal -> str）
def enc(o):
    if isinstance(o, Decimal):
        return format(o.normalize(), "f") if o != o.to_integral_value() else format(o, "f")
    raise TypeError
with open("extracted.json", "w", encoding="utf-8") as fh:
    json.dump(rows, fh, ensure_ascii=False, default=enc, indent=1)
with open("issues.txt", "w", encoding="utf-8") as fh:
    fh.write("\n".join(issues))
print("\nissues:", len(issues))
for i in issues[:40]:
    print(" -", i)
