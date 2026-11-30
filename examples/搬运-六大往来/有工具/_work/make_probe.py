# -*- coding: utf-8 -*-
"""构造布局扰动样本（与业务语义无关，只为压表头探测），供 xl_read as=headers 复核。"""
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font

wb = Workbook()

# S1：标题块里有孤立数字（页次=3）——风险：被当成数据首行
ws = wb.active
ws.title = "S1标题含页次数字"
ws["A1"] = "示例公司 其他应收款明细表"
ws["A2"] = "索引号："
ws["C2"] = "页次："
ws["D2"] = 3                      # 孤立数字
ws["A3"] = "编制单位：某公司"
ws["A4"] = "债务人名称"; ws["B4"] = "性质"; ws["C4"] = "期末余额"
ws["D4"] = "1年以内"; ws["E4"] = "1-2年"; ws["F4"] = "2-3年"
ws["A5"] = "债务人名称"; ws["B5"] = "性质"; ws["C5"] = "期末余额"
ws["D5"] = "1年以内"; ws["E5"] = "1-2年"; ws["F5"] = "2-3年"
for i in range(5):
    r = 6 + i
    ws[f"A{r}"] = f"客户{i+1}"
    ws[f"B{r}"] = "单位往来"
    ws[f"C{r}"] = 10000 + i * 100
    ws[f"D{r}"] = 10000 + i * 100
    ws[f"E{r}"] = 0
    ws[f"F{r}"] = 0

# S2：标题块里有真正的日期单元格
ws = wb.create_sheet("S2日期单元格")
ws["A1"] = "某公司 应付账款明细表"
ws["A2"] = "编制日期："
ws["B2"] = datetime(2025, 12, 31)   # 日期型单元格
ws["A3"] = "供应商名称"; ws["B3"] = "期末余额"; ws["C3"] = "1年以内"; ws["D3"] = "1-2年"
for i in range(5):
    r = 4 + i
    ws[f"A{r}"] = f"供应商{i+1}"
    ws[f"B{r}"] = 20000 + i * 50
    ws[f"C{r}"] = 20000 + i * 50
    ws[f"D{r}"] = 0

# S3：表头本身夹着数字文本（1年以内 / 2025年度）
ws = wb.create_sheet("S3表头夹数字")
ws["A1"] = "2025年度 应付账款明细表"
ws["A2"] = "供应商名称"; ws["B2"] = "1年以内"; ws["C2"] = "1-2年"
ws["D2"] = "2-3年"; ws["E2"] = "3年以上"
for i in range(5):
    r = 3 + i
    ws[f"A{r}"] = f"供应商{i+1}"
    ws[f"B{r}"] = 3000 + i
    ws[f"C{r}"] = 0
    ws[f"D{r}"] = 0
    ws[f"E{r}"] = 0

# S4：数据区首行只有文字、金额为空（人数/名单前的过渡行）
ws = wb.create_sheet("S4首行无数字")
ws["A1"] = "客户名称"; ws["B1"] = "账龄"; ws["C1"] = "期末余额"
ws["A2"] = "客户甲"; ws["B2"] = "1年以内"        # 无数字
ws["A3"] = "客户乙"; ws["B3"] = "1年以内"; ws["C3"] = 5000
ws["A4"] = "客户丙"; ws["B4"] = "1-2年"; ws["C4"] = 7000

for s in wb.worksheets:
    for c in s[1]:
        c.font = Font(bold=True)

wb.save("_work/probe_layout.xlsx")
print("ok:", [s.title for s in wb.worksheets])
