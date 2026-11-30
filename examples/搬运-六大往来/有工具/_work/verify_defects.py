# -*- coding: utf-8 -*-
"""逐条取证：确认哪些问题真实存在，避免误报。只读。"""
import sys, io
from openpyxl import load_workbook

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")
T = "task/"

print("D1 甲公司 F列(供应商全称)去重")
wb = load_workbook(T + "F2202-应付账款-甲公司.xlsx", data_only=True); ws = wb["FD-1审定明细表"]
print("   全称集合:", {ws[f'F{r}'].value for r in range(6, 31)})
print("   简称集合:", [ws[f'C{r}'].value for r in range(6, 31)][:8], "...")
wb.close()

print("\nD2 甲公司 第8行 汇率方向")
wb = load_workbook(T + "F2202-应付账款-甲公司.xlsx", data_only=True); ws = wb["FD-1审定明细表"]
fc, rate, lc = ws["AR8"].value, ws["AP8"].value, ws["AS8"].value
print(f"   外币={fc} 汇率={rate} 本币={lc}  外币*汇率={fc*rate:,.2f}  外币/汇率={fc/rate:,.2f}")
print("   其余美元行外币值集合:", {ws[f'AR{r}'].value for r in range(6, 31) if r != 8})
wb.close()

print("\nD3 乙公司 43-45行汇率空缺")
wb = load_workbook(T + "FD-应付账款-乙公司.xlsx", data_only=True); ws = wb["FD-1明细表2025"]
for r in (43, 44, 45):
    print(f"   r{r}: 币种={ws[f'D{r}'].value} 汇率={ws[f'AP{r}'].value} 本币={ws[f'AS{r}'].value}")
wb.close()

print("\nD4 FJ 合计行 Q..V 区间")
wb = load_workbook(T + "FJ-其他应付款-甲公司.xlsx", data_only=True); ws = wb["FJ-1明细表"]
for c in ["Q", "R", "S", "T", "U", "V"]:
    s = sum(ws[f"{c}{r}"].value for r in range(8, 28) if isinstance(ws[f"{c}{r}"].value, (int, float)))
    print(f"   {c}28 合计行={ws[f'{c}28'].value}  明细8:27实际和={round(s,2)}")
print("   合计行公式:", ws["Q28"].value, "|", ws["M28"].value)
wb.close()

print("\nD5 FJ #REF! 位置")
wb = load_workbook(T + "FJ-其他应付款-甲公司.xlsx", data_only=True); ws = wb["FJ-1明细表"]
refs = [(c, r) for r in range(1, ws.max_row + 1) for c in ["M", "N", "O", "P", "Q", "R", "S", "T", "U", "V", "AG", "AH", "AI", "AJ", "AK", "AL"]
        if isinstance(ws[f"{c}{r}"].value, str) and "#REF!" in ws[f"{c}{r}"].value]
print("   含#REF!的单元格:", refs)
print("   表头含REF:", [(f"{c}5", ws[f"{c}5"].value) for c in ["X", "Y", "Z", "AA", "AB"] if isinstance(ws[f"{c}5"].value, str) and "REF" in ws[f"{c}5"].value])
wb.close()

print("\nD6 ZH甲 #REF! 与 坏账准备分解")
wb = load_workbook(T + "ZH-其他应收款-甲公司.xlsx", data_only=True); ws = wb["ZH-1明细表"]
print("   r21:", {c: ws[f"{c}21"].value for c in ["A", "M", "AF", "AG", "AH", "AI", "AJ", "AK", "AL"]})
print("   r22:", {c: ws[f"{c}22"].value for c in ["O", "P", "AF"]})
wb.close()

print("\nD7 ZH乙 非关联方账龄合计 vs 坏账准备基数")
wb = load_workbook(T + "ZH－其他应收款-乙公司.xlsx", data_only=True); ws = wb["ZH-1明细表"]
tot = 0.0
rel = 0.0
for r in range(8, 23):
    ag = sum(ws[f"{c}{r}"].value for c in ["AH", "AI", "AJ", "AK", "AL", "AM"] if isinstance(ws[f"{c}{r}"].value, (int, float)))
    is_rel = str(ws[f"AN{r}"].value).strip() == "是"
    tot += ag
    if is_rel:
        rel += ag
print(f"   全部账龄合计={tot:,.2f}  其中关联方={rel:,.2f}  非关联方={tot-rel:,.2f}")
bases = []
for c, rt in zip(["AH", "AI", "AJ", "AK", "AL", "AM"], [0.05, 0.15, 0.5, 1, 1, 1]):
    v = ws[f"{c}24"].value
    bases.append(v / rt if rt else 0)
print("   按比例反推的计提基数:", [round(b, 2) for b in bases], "合计:", round(sum(bases), 2))
print("   坏账准备合计 AG24 =", ws["AG24"].value)
print("   r27 残留:", {c: ws[f"{c}27"].value for c in ["AH", "AI", "AJ", "AL"]})
wb.close()

print("\nD8 丙公司 合计行旁舍入差")
wb = load_workbook(T + "FD-应付账款-丙公司.xlsx", data_only=True); ws = wb["25年审定数"]
print("   AS944=", ws["AS944"].value, " AS945=", ws["AS945"].value, " AS946=", ws["AS946"].value)
print("   944行公式:", ws["AS944"].value if isinstance(ws["AS944"].value, str) else "(常量)")
wb.close()

print("\nD9 目标表三张透视的缓存源")
wb = load_workbook("六大往来-2025_已搬运.xlsx")
print("   透视源 ref 由 xl_write 报告：B3:K9 / B3:R9 / B3:U9（均指向 六大往来）")
wb.close()
