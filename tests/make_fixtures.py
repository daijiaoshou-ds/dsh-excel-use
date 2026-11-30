# -*- coding: utf-8 -*-
"""造回归套件要用的两张夹具。都不进版本库，跑之前现造。

  python tests/make_fixtures.py

  示例_乱表.xlsx  「人的鬼画符」：标题带合并、表头下留空行、小计穿插、空白分隔、
                  姓名跨行合并、数字存成文本、删除线、红字批注、部分期末是公式。
  测试.xlsx       最小多表：sheet1 五格竖排 + Sheet2 五行五列，验多表枚举与边界。

脚本式，不留函数——它只被 run_all.py 当命令调一次。
"""
import pathlib
import random

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

FIXTURES = pathlib.Path(__file__).resolve().parent / "fixtures"
FIXTURES.mkdir(exist_ok=True)

OUT = str(FIXTURES / "示例_乱表.xlsx")
random.seed(20261125)

wb = Workbook()
ws = wb.active
ws.title = "明细"

thin = Side(style="thin", color="999999")
box = Border(left=thin, right=thin, top=thin, bottom=thin)
MONEY = "#,##0.00;[Red]-#,##0.00"
head_fill = PatternFill("solid", fgColor="DCE6F1")

# ---- 标题横幅（合并）
ws.merge_cells("A1:F1")
ws["A1"] = "××贸易有限公司　应付账款辅助明细表"
ws["A1"].font = Font(name="黑体", size=16, bold=True)
ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
ws.row_dimensions[1].height = 30

ws.merge_cells("A2:F2")
ws["A2"] = "2026年10月1日 至 2026年10月31日　　金额单位：人民币元"
ws["A2"].font = Font(name="宋体", size=9, italic=True, color="666666")
ws["A2"].alignment = Alignment(horizontal="center")
ws.row_dimensions[2].height = 18
ws.row_dimensions[3].height = 6      # 一条几乎看不见的空行

# ---- 表头
headers = ["序号", "供应商名称", "期初余额", "本期借方", "本期贷方", "期末余额"]
for c, text in enumerate(headers, start=1):
    cell = ws.cell(row=4, column=c, value=text)
    cell.font = Font(name="宋体", size=11, bold=True)
    cell.fill = head_fill
    cell.border = box
    cell.alignment = Alignment(horizontal="center", vertical="center")
ws.row_dimensions[4].height = 22

SUPPLIERS = ["宁波华翔塑胶", "江苏赛特金属", "上海远洋物流", "深圳市恒利电子", "广州天成纸业",
             "杭州联创五金", "青岛海润包装", "苏州工业园区精密", "东莞立信模具", "无锡泰达化工",
             "常州金坛纺织", "厦门海丝进出口", "佛山南海铝材", "泉州佳盛鞋材", "天津北方钢结构",
             "成都蜀通电缆"]

r = 5
seq = 0
subtotal_rows = []
merge_pending = None
for i in range(1, 97):
    seq += 1
    name = SUPPLIERS[(i * 7) % len(SUPPLIERS)]

    if i == 3:
        name = "宁波华翔塑胶　"          # 名称带全角空格，肉眼几乎看不出来
    if i == 7:
        ws.merge_cells(start_row=r, start_column=2, end_row=r + 1, end_column=2)
        ws.cell(row=r, column=2, value=name + "（两笔）")
        ws.cell(row=r, column=2).alignment = Alignment(horizontal="center", vertical="center")
        merge_pending = True
    elif merge_pending:
        merge_pending = False
    else:
        ws.cell(row=r, column=2, value=name)

    open_amt = round(random.uniform(1000, 90000), 2)
    debit = round(random.uniform(0, 50000), 2) if random.random() > 0.25 else 0
    credit = round(random.uniform(0, 40000), 2) if random.random() > 0.3 else 0

    ws.cell(row=r, column=1, value=seq)
    ws.cell(row=r, column=3, value=open_amt).number_format = MONEY
    ws.cell(row=r, column=4, value=debit).number_format = MONEY
    ws.cell(row=r, column=5, value=credit).number_format = MONEY

    if i == 37:
        ws.cell(row=r, column=6, value=f"=C{r}+E{r}-D{r}").number_format = MONEY
    elif i == 38:
        ws.cell(row=r, column=6, value=f"=D{r}-C{r}-E{r}").number_format = MONEY
    else:
        ws.cell(row=r, column=6, value=round(open_amt + credit - debit, 2)).number_format = MONEY

    if i == 11:
        # 数字被存成了文本：图里会左对齐，这是肉眼可辨的异常
        ws.cell(row=r, column=3, value=f" {open_amt:,.2f} ").alignment = Alignment(horizontal="left")

    if i == 19:
        for c in range(1, 7):
            ws.cell(row=r, column=c).font = Font(name="宋体", size=11, strike=True)
        ws.cell(row=r, column=2, value=name + "（已核销）")

    if i == 23:
        ws.cell(row=r, column=6).font = Font(name="宋体", size=11, color="C00000")
        # 备注挤出 F 列外：红字批注，肉眼一眼能看到
        ws.cell(row=r, column=7, value="发票未到，暂估入账，待2026年11月冲回").font = \
            Font(name="宋体", size=10, color="C00000")

    r += 1

    if i % 15 == 0:
        ws.cell(row=r, column=2, value="小计").font = Font(name="宋体", size=11, bold=True)
        ws.cell(row=r, column=2).alignment = Alignment(horizontal="center")
        for c in (3, 4, 5, 6):
            col = get_column_letter(c)
            cell = ws.cell(row=r, column=c, value=f"=SUM({col}{r - 15}:{col}{r - 1})")
            cell.number_format = MONEY
            cell.font = Font(name="宋体", size=11, bold=True)
        subtotal_rows.append(r)
        r += 1
        ws.row_dimensions[r].height = 8      # 小计后面垫一条空白
        r += 1

# ---- 合计（故意包含小计，会重复计数）
total_row = r + 1
ws.cell(row=total_row, column=2, value="合　计").font = Font(name="宋体", size=12, bold=True)
for c in (3, 4, 5, 6):
    col = get_column_letter(c)
    cell = ws.cell(row=total_row, column=c, value=f"=SUM({col}5:{col}{total_row - 1})")
    cell.number_format = MONEY
    cell.font = Font(name="宋体", size=12, bold=True)
    cell.border = Border(top=Side(style="double"), bottom=Side(style="double"))
ws.row_dimensions[total_row].height = 24

note_row = total_row + 2
ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=6)
ws.cell(row=note_row, column=1, value="注：本表由系统导出后人工调整，小计行为分组合计，未参与总计勾稽。").font = \
    Font(name="宋体", size=9, italic=True, color="666666")

widths = {"A": 6, "B": 24, "C": 14, "D": 14, "E": 14, "F": 15, "G": 30}
for col, w in widths.items():
    ws.column_dimensions[col].width = w
ws.freeze_panes = "A5"

wb.save(OUT)
print(f"saved {OUT}: data rows 5-{total_row - 1}, 合计 at {total_row}, "
      f"小计 at {subtotal_rows}, 最后一行 {note_row}")

# ---------------------------------------------------------------- 测试.xlsx
# 两页、尺寸不同：验「多表枚举」和「最后一页比第一页短」这类边界。
tiny = Workbook()
s1 = tiny.active
s1.title = "sheet1"
for i, v in enumerate(["科目", "期初", "本期借方", "本期贷方", "期末"], start=1):
    s1.cell(row=i, column=1, value=v)
s2 = tiny.create_sheet("Sheet2")
for r in range(1, 6):
    for c in range(1, 6):
        s2.cell(row=r, column=c, value=r * 10 + c)
tiny.save(FIXTURES / "测试.xlsx")
print(f"saved {FIXTURES / '测试.xlsx'}: sheet1 5x1, Sheet2 5x5")
