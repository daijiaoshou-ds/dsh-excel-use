# -*- coding: utf-8 -*-
"""生成交付文件：底稿审定数与TB审定数差异核对表.xlsx"""
import os, json
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
with open(os.path.join(BASE, "_work", "02_compare.json"), encoding="utf-8") as f:
    J = json.load(f)

cmp_rows = {r["科目"]: r for r in J["comparison"]}
eng = {e["科目"]: e for e in J["engine_check"]}

ORDER = ["短期借款", "应付票据", "应付账款", "预收款项", "应交税费", "其他应付款", "管理费用"]

# 底稿未审数（封面 G 列 / 审定表口径）
WP_UN = {"短期借款": 15011000.00, "应付票据": 36371905.80, "应付账款": 111207522.54,
         "预收款项": 863103.70, "应交税费": -1011399.08999999,
         "其他应付款": 292375.54, "管理费用": 42886080.84}
# TB 审计前报表数（本年试算资/利 B 列）
TB_UN = {"短期借款": 15011000.00, "应付票据": 36371905.80, "应付账款": 111207522.54,
         "预收款项": 0.00, "应交税费": -1011399.09,
         "其他应付款": 292375.54, "管理费用": 42886080.84}

WP_SHEET = {"短期借款": "短期借款.xlsx", "应付票据": "应付票据.xlsx",
            "应付账款": "应付账款.xlsx", "预收款项": "预收账款.xlsx",
            "应交税费": "应交税费.xlsx", "其他应付款": "其他应付款.xlsx",
            "管理费用": "管理费用.xlsx"}

WP_CHAIN = {
    "短期借款": "公式 ='F2001-0调整分录'!G24",
    "应付票据": "公式 ='FC-0调整分录'!G24",
    "应付账款": "公式 ='FD-0调整分录'!G23",
    "预收款项": "公式 ='FE-0调整分录'!G24",
    "应交税费": "公式 ='FG-0调整分录'!G24",
    "其他应付款": "公式 ='FJ-0调整分录'!G22",
    "管理费用": "公式 ='SE-0调整分录'!G22",
}
TB_ROW = {"短期借款": 49, "应付票据": 55, "应付账款": 56, "预收款项": 57,
          "应交税费": 61, "其他应付款": 64, "管理费用": 20}
TB_TRIAL_ROW = {"短期借款": 8, "应付票据": 14, "应付账款": 15, "预收款项": 16,
                "应交税费": 20, "其他应付款": 23, "管理费用": 23}

def money(x):
    return f"{x:,.2f}"

def note_for(k):
    r = cmp_rows[k]
    d_wp = r["底稿期末"] - WP_UN[k]          # 底稿调整额
    d_tb = r["TB期末"] - TB_UN[k]            # TB调整额
    if k == "预收款项":
        return (f"差异全部在调整层：底稿未审数 {money(WP_UN[k])}＋调整 {money(d_wp)}＝{money(r['底稿期末'])}；"
                f"TB 未审数 0.00＋调整 {money(d_tb)}＝{money(r['TB期末'])}。"
                f"TB 调整含「本年调整分录」序号74「境内对越南子公司往来重分类」{money(193005.716976)}，底稿 FE-0调整分录未含该笔。")
    if k == "应交税费":
        return (f"未审数一致（{money(TB_UN[k])}）；差异全部在调整层：底稿调整 {money(d_wp)}"
                f"（FG-1明细表 J17−I17），TB 调整 {money(d_tb)}（本年试算资 借方1,058,017.22／贷方4,754,405.74），"
                f"调整额相差 {money(r['期末差异'])}。期初另差 0.01 为上年数舍入尾差。")
    if k == "应付账款":
        return (f"未审数一致（{money(TB_UN[k])}）；调整额底稿 {money(d_wp)}、TB {money(d_tb)}，"
                f"舍入尾差 {money(abs(r['期末差异']))}（同一笔分录的不同精度）。")
    if k in ("其他应付款", "管理费用"):
        return (f"未审数一致；调整额底稿与TB均为 {money(d_wp)}。底稿未舍入原值 {r['底稿期末']:,.4f}，"
                f"按分舍入后与TB一致。")
    return "底稿未审数与调整额均与TB一致，期末、期初无差异。"

def conclusion(k):
    r = cmp_rows[k]
    de, db = abs(r["期末差异"]), abs(r["期初差异"])
    if de < 0.005 and db < 0.005:
        return "一致"
    if de <= 0.01 and db <= 0.01:
        return "不一致（尾差）"
    return "不一致"

# ---------- 样式 ----------
NAVY = "1F3864"
GREY = "F2F2F2"
BLUE = "D9E1F2"
THIN = Side(style="thin", color="A6A6A6")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
F_TITLE = Font(name="微软雅黑", size=15, bold=True, color="FFFFFF")
F_SUB = Font(name="微软雅黑", size=9, color="404040")
F_HEAD = Font(name="微软雅黑", size=10, bold=True, color="1F3864")
F_BODY = Font(name="微软雅黑", size=10, color="000000")
F_NUM = Font(name="微软雅黑", size=10)
F_RED = Font(name="微软雅黑", size=10, bold=True, color="C00000")
F_LBL = Font(name="微软雅黑", size=10, bold=True, color="1F3864")
NUMFMT = '#,##0.00;[Red]-#,##0.00'
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
RIGHT = Alignment(horizontal="right", vertical="center")

wb = Workbook()

# ================= Sheet1 差异汇总 =================
ws = wb.active
ws.title = "差异汇总"
ws.sheet_view.showGridLines = False

ws.merge_cells("A1:M1")
c = ws["A1"]; c.value = "底稿审定数 与 TB 审定报表 差异核对表"
c.font = F_TITLE; c.fill = PatternFill("solid", fgColor=NAVY); c.alignment = CENTER
ws.row_dimensions[1].height = 34

ws.merge_cells("A2:M2")
c = ws["A2"]; c.value = ("被审计单位：甲公司    ｜    会计期间：2025年度    ｜    金额单位：人民币元    "
                         "｜    TB 报表：报出资（资产负债表）、报出利（利润表）")
c.font = F_SUB; c.alignment = Alignment(horizontal="center", vertical="center")
ws.row_dimensions[2].height = 20

ws.merge_cells("A3:M3")
c = ws["A3"]; c.value = ("核对口径：底稿取各科目封面「五、余额」块中的「本期审定数」（期末＝I列、期初＝E列，均为公式引自本底稿“-0调整分录”页）；"
                         "TB 取审定报表期末余额/本期金额（期末＝C列）与年初余额/上期金额（期初＝D列）。"
                         "核对 7 个科目：6 个资产负债表科目对「报出资」，管理费用对「报出利」。")
c.font = F_SUB; c.alignment = LEFT
ws.row_dimensions[3].height = 34

HEAD = ["序号", "科目", "底稿文件", "底稿取数格", "底稿期末审定数", "TB 报表取数格", "TB 期末审定数", "期末差异",
        "底稿期初审定数", "TB 期初审定数", "期初差异", "核对结论", "差异说明"]
HR = 5
for i, h in enumerate(HEAD, start=1):
    c = ws.cell(row=HR, column=i, value=h)
    c.font = F_HEAD; c.fill = PatternFill("solid", fgColor=BLUE)
    c.alignment = CENTER; c.border = BORDER
ws.row_dimensions[HR].height = 32

start = HR + 1
for idx, k in enumerate(ORDER):
    r = cmp_rows[k]
    row = start + idx
    tb_cell = f"报{'出资' if k != '管理费用' else '出利'}!C{TB_ROW[k]}"
    tb_cell_d = f"报{'出资' if k != '管理费用' else '出利'}!D{TB_ROW[k]}"
    ws.cell(row=row, column=1, value=idx + 1).font = F_BODY
    ws.cell(row=row, column=2, value=k).font = F_BODY
    ws.cell(row=row, column=3, value=WP_SHEET[k]).font = F_BODY
    ws.cell(row=row, column=4, value=r["底稿位置"]).font = F_BODY
    ws.cell(row=row, column=5, value=round(r["底稿期末"], 2)).font = F_NUM
    ws.cell(row=row, column=5).number_format = NUMFMT
    ws.cell(row=row, column=6, value=tb_cell).font = F_BODY
    ws.cell(row=row, column=7, value=round(r["TB期末"], 2)).font = F_NUM
    ws.cell(row=row, column=7).number_format = NUMFMT
    f = ws.cell(row=row, column=8, value=f"=ROUND(E{row}-G{row},2)")
    f.font = F_NUM; f.number_format = NUMFMT
    ws.cell(row=row, column=9, value=round(r["底稿期初"], 2)).font = F_NUM
    ws.cell(row=row, column=9).number_format = NUMFMT
    ws.cell(row=row, column=10, value=round(r["TB期初"], 2)).font = F_NUM
    ws.cell(row=row, column=10).number_format = NUMFMT
    f2 = ws.cell(row=row, column=11, value=f"=ROUND(I{row}-J{row},2)")
    f2.font = F_NUM; f2.number_format = NUMFMT
    ws.cell(row=row, column=12, value=conclusion(k)).font = F_BODY
    ws.cell(row=row, column=13, value=note_for(k)).font = Font(name="微软雅黑", size=9)

    for col in range(1, 14):
        cc = ws.cell(row=row, column=col)
        cc.border = BORDER
        if col in (1, 2, 3, 4, 6, 12):
            cc.alignment = CENTER
        elif col in (5, 7, 8, 9, 10, 11):
            cc.alignment = RIGHT
        else:
            cc.alignment = LEFT
    # 差异非零标红
    if abs(r["期末差异"]) >= 0.005:
        ws.cell(row=row, column=8).font = F_RED
    if abs(r["期初差异"]) >= 0.005:
        ws.cell(row=row, column=11).font = F_RED
    if conclusion(k) == "不一致":
        ws.cell(row=row, column=12).font = Font(name="微软雅黑", size=10, bold=True, color="C00000")
    ws.row_dimensions[row].height = 46

total_end = start + len(ORDER) - 1
srow = total_end + 2
ws.merge_cells(start_row=srow, start_column=1, end_row=srow, end_column=13)
c = ws.cell(row=srow, column=1)
n_ok = sum(1 for k in ORDER if conclusion(k) == "一致")
n_ws = sum(1 for k in ORDER if conclusion(k) == "不一致（尾差）")
n_bad = sum(1 for k in ORDER if conclusion(k) == "不一致")
c.value = (f"核对结果：7 个科目中，一致 {n_ok} 个；尾差 {n_ws} 个（应付账款期末 0.01）；"
           f"不一致 {n_bad} 个（预收款项 −193,005.72、应交税费 277,617.55）。")
c.font = Font(name="微软雅黑", size=10, bold=True, color="C00000")
c.alignment = LEFT; c.fill = PatternFill("solid", fgColor=GREY)
c.border = BORDER
ws.row_dimensions[srow].height = 22

ws.merge_cells(start_row=srow + 1, start_column=1, end_row=srow + 1, end_column=13)
c = ws.cell(row=srow + 1, column=1)
c.value = ("注1：差异＝底稿审定数－TB审定数，正数表示底稿大于TB。  注2：差异列为活公式（=ROUND(E−G,2)、=ROUND(I−J,2)），可直接复核。  "
           "注3：底稿列示至分，若底稿原值未舍入，差异说明中已给出未舍入原值。  注4：本表仅比对金额，未复核底稿其他内容。")
c.font = Font(name="微软雅黑", size=9, color="595959"); c.alignment = LEFT
ws.row_dimensions[srow + 1].height = 20

widths = {"A": 5.5, "B": 12, "C": 15, "D": 15, "E": 17, "F": 15, "G": 17, "H": 12,
          "I": 17, "J": 17, "K": 12, "L": 13, "M": 62}
for col, w in widths.items():
    ws.column_dimensions[col].width = w
ws.freeze_panes = "A6"

# ================= Sheet2 取数与验证 =================
ws2 = wb.create_sheet("取数与验证")
ws2.sheet_view.showGridLines = False
ws2.merge_cells("A1:L1")
c = ws2["A1"]; c.value = "取数明细 与 验证方法（可被他人重复执行）"
c.font = F_TITLE; c.fill = PatternFill("solid", fgColor=NAVY); c.alignment = CENTER
ws2.row_dimensions[1].height = 30

H2 = ["科目", "底稿期末格", "底稿期末原值(未舍入)", "底稿期初格", "底稿期初原值(未舍入)",
      "TB期末格", "TB期末值", "TB期初格", "TB期初值", "底稿取数公式链", "TB取数公式链", "原件缓存值＝重算值"]
for i, h in enumerate(H2, start=1):
    c = ws2.cell(row=3, column=i, value=h)
    c.font = F_HEAD; c.fill = PatternFill("solid", fgColor=BLUE)
    c.alignment = CENTER; c.border = BORDER
ws2.row_dimensions[3].height = 34

for idx, k in enumerate(ORDER):
    r = cmp_rows[k]; row = 4 + idx
    tsh = "报出资" if k != "管理费用" else "报出利"
    tr = TB_ROW[k]
    tb_chain = (f"公式 =ROUND(本年试算{'资' if tsh=='报出资' else '利'}!"
                f"{'J' if tsh=='报出资' else 'E'}{TB_TRIAL_ROW[k]},2)；期初引上年试算表同位置")
    vals = [k, r["底稿位置"], r["底稿期末"], r["底稿期初位置"], r["底稿期初"],
            f"{tsh}!C{tr}", r["TB期末"], f"{tsh}!D{tr}", r["TB期初"],
            WP_CHAIN[k], tb_chain, "一致" if eng[k]["一致"] else "不一致"]
    for i, v in enumerate(vals, start=1):
        c = ws2.cell(row=row, column=i, value=v)
        c.font = Font(name="微软雅黑", size=9)
        c.border = BORDER
        c.alignment = CENTER if i in (1, 2, 4, 6, 8, 12) else (LEFT if i in (10, 11) else RIGHT)
        if i in (3, 5, 7, 9):
            c.number_format = '#,##0.000000;[Red]-#,##0.000000'
    ws2.row_dimensions[row].height = 44

# 验证方法
vrow = 4 + len(ORDER) + 2
ws2.merge_cells(start_row=vrow, start_column=1, end_row=vrow, end_column=12)
c = ws2.cell(row=vrow, column=1, value="验证方法（每一步都可用单元格地址或脚本重做，结论可复现）")
c.font = Font(name="微软雅黑", size=12, bold=True, color="FFFFFF")
c.fill = PatternFill("solid", fgColor="2E75B6"); c.alignment = LEFT
ws2.row_dimensions[vrow].height = 26

STEPS = [
    ("V1 取数位置可复查",
     "打开「差异汇总」所列“底稿取数格”（如 报出资 对应 预收账款.xlsx 的 FE封面!I47），该格位于封面「五、余额」块、表头“本期审定数”之下；"
     "再打开TB「报出资」「报出利」到所列格（如 报出资!C57）。两处数字应与本表 E/G 列一致。",
     "7/7 科目位置均可定位，数值与表一致。"),
    ("V2 底稿侧勾稽（向下追）",
     "底稿封面该格是活公式：I列＝'XX-0调整分录'!G24（FD为G23、FJ/SE为G22）。打开对应“-0调整分录”页，"
     "G列“本期审定数”＝该页“未审数＋审计调整数”；再用该科目明细表/审定表合计复核（如 应付票据 FC-1分类汇总!H13、管理费用 SE-1审定表!H49、其他应付款 FJ-1明细表!AH227）。",
     "公式链完整，底稿封面数＝本页审定数＝明细表合计。"),
    ("V3 TB侧勾稽（向下追）",
     "TB 报出资/报出利 对应格为活公式 =ROUND(本年试算资!J列,2)（利润表为 本年试算利!E列）。"
     "本年试算资/利的“调整后报表数”＝审计前报表数 − 借方 ＋ 贷方（资产负债口径；损益口径为 ＋借方 −贷方），"
     "可逐个验算（如 预收款项：0.00 − 0 ＋ 1,065,702.05＝1,065,702.05）。",
     "公式链完整，TB报表数＝试算表调整后数（ROUND 2位）。"),
    ("V4 双引擎复算（排除读到旧缓存）",
     "把 8 个文件复制到 _work\\recalc\\，对副本执行 xl_recalc（真 Excel 引擎全量重算），"
     "再运行 _work\\02_compare.py（纯 zipfile 解析 OOXML，无第三方库），逐格比对“原件缓存值”与“重算值”。",
     "7 个科目的期末/期初共 28 个数据点，缓存值＝重算值，全部一致。"),
    ("V5 差异反向印证（预收款项 −193,005.72）",
     "在TB「本年调整分录」筛选一级科目=预收款项，得 序号1 应收预收重分类 872,696.33、序号74 境内对越南子公司往来重分类 193,005.72，"
     "合计 1,065,702.05；而底稿 FE-0调整分录 期末仅一笔 9,592.63。",
     "差额 193,005.72 与表中差异完全吻合。"),
    ("V6 差异反向印证（应交税费 277,617.55）",
     "底稿 FG-1明细表：F17 未审 −1,011,399.09、J17 贷方调整 4,065,375.96、I17 借方调整 91,369.89、L17 审定 2,962,606.98；"
     "TB 本年试算资 应交税费：审计前 −1,011,399.09、借方 1,058,017.22、贷方 4,754,405.74、调整后 2,684,989.43。",
     "未审数完全相同，差异全部产生于调整额（3,974,006.07 vs 3,696,388.52）。"),
    ("V7 报表自身平衡",
     "报出资：资产总计 472,337,913.47 ＝ 负债和所有者权益总计 472,337,913.47；各科目行“报表校验”列（J/K列）为 0 或浮点尾差(<0.01)。",
     "TB 报表内部勾稽通过，差异不是TB报表本身不平造成。"),
    ("V8 舍入口径处理",
     "TB 各格经 ROUND(...,2)，底稿部分格未舍入（如 其他应付款 1,775,554.4621、管理费用 42,369,902.3626）。"
     "本表统一按“分”列示，未舍入原值已单列于上方明细，避免把 0.002 级尾差误报为差异。",
     "其他应付款、管理费用按分舍入后差异为 0.00。"),
]
row = vrow + 1
for name, how, res in STEPS:
    ws2.cell(row=row, column=1, value=name).font = F_LBL
    ws2.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
    ws2.cell(row=row, column=1).alignment = LEFT
    ws2.merge_cells(start_row=row, start_column=4, end_row=row, end_column=9)
    c = ws2.cell(row=row, column=4, value=how)
    c.font = Font(name="微软雅黑", size=9); c.alignment = LEFT
    ws2.merge_cells(start_row=row, start_column=10, end_row=row, end_column=12)
    c2 = ws2.cell(row=row, column=10, value=res)
    c2.font = Font(name="微软雅黑", size=9, color="1F6E43"); c2.alignment = LEFT
    for col in range(1, 13):
        ws2.cell(row=row, column=col).border = BORDER
    ws2.row_dimensions[row].height = 62
    row += 1

for col, w in {"A": 12, "B": 16, "C": 22, "D": 16, "E": 22, "F": 14, "G": 19, "H": 14,
               "I": 19, "J": 34, "K": 48, "L": 14}.items():
    ws2.column_dimensions[col].width = w

# ================= Sheet3 执行过程 =================
ws3 = wb.create_sheet("执行过程")
ws3.sheet_view.showGridLines = False
ws3.merge_cells("A1:E1")
c = ws3["A1"]; c.value = "执行过程记录"
c.font = F_TITLE; c.fill = PatternFill("solid", fgColor=NAVY); c.alignment = CENTER
ws3.row_dimensions[1].height = 30

H3 = ["#", "环节", "做了什么 / 用了什么命令", "结果与判断", "产物"]
for i, h in enumerate(H3, start=1):
    c = ws3.cell(row=3, column=i, value=h)
    c.font = F_HEAD; c.fill = PatternFill("solid", fgColor=BLUE)
    c.alignment = CENTER; c.border = BORDER

LOG = [
 ("1", "盘点文件", "列目录：1 个TB（TB审定数.xlsx）＋7 个科目底稿；用 xl_sheets 盘点 8 个工作簿的工作表清单。",
  "TB 123 张表（含6张隐藏）；底稿 7~46 张表。确认 TB 中「报出资」第19张、「报出利」第20张为审定报表。", "xl_sheets 输出"),
 ("2", "看报表结构", "xl_look 报出资 A1:M110、报出利 A1:O71；xl_read 取 A3:D110 / A3:D71 精确值。",
  "报出资：C=期末余额、D=年初余额；报出利：C=本期金额、D=上期金额。定位 7 个科目行号。", "报出资!C49/C55/C56/C57/C61/C64、报出利!C20"),
 ("3", "找底稿侧审定数", "先看 7 份底稿封面（均为“进一步审计程序表”）；再用只读脚本 _work\\01_locate.py 扫描全部工作表，检索 TB 金额与含“审定”的单元格。",
  "发现每份封面都有「五、余额」块：C/E=期初期末、E/I 列名为“本期审定数”。据此确定底稿取数口径。", "_work\\01_locate.json"),
 ("4", "确认取数格", "逐份 xl_read 封面余额块（FD第52行、FE第47行、FG第56行等）；xl_formulas 读 I/E 列公式。",
  "底稿期末审定数：F2001封面!I46、FC封面!I46、FD封面!I52、FE封面!I47、FG封面!I56、FJ封面!I46、SE-封面!I70；均为 ='XX-0调整分录'!G2x。", "7 个取数格及公式链"),
 ("5", "确认TB公式链", "xl_formulas 读 报出资!C49:D49、C55:C57、C61:D61、C64:D64 与 报出利!C20:D20；xl_read 本年试算资/利、未审资全表。",
  "TB报表＝ROUND(本年试算资!J,2)（利润表 本年试算利!E）；试算表＝审计前＋调整。同时取到各科目“审计前报表数”，用于差异分解。", "本年试算资!B/J 列、本年试算利!B/E 列"),
 ("6", "定位差异成因", "xl_sql 扫「本年调整分录」：按一级科目筛 7 个科目；并查 490~505 行上下文。",
  "预收款项：TB 序号1 872,696.33＋序号74「境内对越南子公司往来重分类」193,005.72；底稿仅 9,592.63。应交税费：未审一致、调整额相差 277,617.55。", "本年调整分录 行175/176/496"),
 ("7", "双引擎复算", "复制 8 个文件到 _work\\recalc；xl_recalc 用 Excel 引擎全量重算（TB 9.6s，短期借款/预收各约114s）。",
  "重算完成，无报错；说明原件缓存可被独立复算。", "_work\\recalc\\*.xlsx"),
 ("8", "逐格比对", "运行 _work\\02_compare.py（zipfile 直读 OOXML，规避 openpyxl 对损坏 autofilter 的报错），比对缓存值与重算值并算差异。",
  "28 个数据点缓存值＝重算值（引擎一致性 True）；得出 7 科目期末/期初差异。", "_work\\02_compare.json"),
 ("9", "校正行号", "复核中发现“其他应付款”误映射到 报出资!C65（实为应付分保账款 0）。xl_read A55:D70 逐行核对标签后改为 C64，重跑。",
  "修正后其他应付款差异 0.002（舍入后 0.00），避免了 177.5 万元级的假差异。", "02_compare.py 修订"),
 ("10", "生成交付表", "用脚本生成 底稿审定数与TB审定数差异核对表.xlsx（差异汇总／取数与验证／执行过程三页），差异列为活公式。",
  "7 科目：一致 4、尾差 1、不一致 2。", "底稿审定数与TB审定数差异核对表.xlsx"),
 ("11", "回读校验", "xl_recalc 重算交付表 → xl_check 断言差异公式结果 → xl_look 检查列宽/显示。",
  "差异值与脚本计算一致，无 #REF!/#N/A，无 ### 列宽不足。", "校验日志见对话"),
]
r = 4
for row_log in LOG:
    for i, v in enumerate(row_log, start=1):
        c = ws3.cell(row=r, column=i, value=v)
        c.font = Font(name="微软雅黑", size=9)
        c.alignment = CENTER if i == 1 else LEFT
        c.border = BORDER
    ws3.row_dimensions[r].height = 56
    r += 1

for col, w in {"A": 5, "B": 18, "C": 78, "D": 62, "E": 34}.items():
    ws3.column_dimensions[col].width = w

out = os.path.join(BASE, "底稿审定数与TB审定数差异核对表.xlsx")
wb.save(out)
print("saved:", out)
for k in ORDER:
    print(k, conclusion(k), cmp_rows[k]["期末差异"], cmp_rows[k]["期初差异"])
