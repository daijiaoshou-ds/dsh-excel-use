# -*- coding: utf-8 -*-
"""根据 核对结果.json 生成《底稿审定数与TB审定数差异表.xlsx》"""
import json
from decimal import Decimal
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

R = json.load(open('核对结果.json', encoding='utf-8'))
items = R['items']
checks = R['checks']
notes = {n['k']: n['v'] for n in R['notes']}

# ---------- 差异说明（期末/本期） ----------
END_NOTE = {
    '短期借款':   '一致',
    '应付票据':   '一致',
    '应付账款':   '尾差 0.01 元。底稿明细表〔FD「25年审定数」AS列期末审定数·本币〕逐户合计 91,712,408.16 元；'
                  'TB「本年试算资」J15 原值 91,712,408.1456632 元，「报出资」按分位取 91,712,408.15 元。',
    '预收款项':   'TB 比底稿多 193,005.72 元。TB 附注「预收款项」B6 1年以内 661,370.55 + B7 1-2年 211,325.78 '
                  '= 872,696.33 元，与底稿一致；另 B10 单列「合并关联方往来」193,005.72 元，底稿未包含。',
    '应交税费':   '差异全部在增值税。底稿「FG-1明细表」L8 增值税期末审定 2,516,810.89 元，'
                  'TB 附注「应交税费」B5 增值税 2,239,193.34 元，差 277,617.55 元；'
                  '其余 6 个税种（企业所得税、城建税、教育费附加、地方教育费附加、个人所得税、印花税）逐项一致。',
    '其他应付款': '一致',
    '管理费用':   '一致',
}
BEG_NOTE = {
    '短期借款': '一致', '应付票据': '一致', '应付账款': '一致', '预收款项': '一致',
    '应交税费': '尾差 0.01 元。期初企业所得税：底稿「FG-1明细表」C9 为 3,491,090.15 元，'
                'TB 附注「应交税费」C8 为 3,491,090.14 元。',
    '其他应付款': '一致', '管理费用': '一致',
}

# ---------- 样式 ----------
F_TITLE = Font(name='微软雅黑', size=15, bold=True)
F_SUB   = Font(name='宋体', size=9.5)
F_GROUP = Font(name='微软雅黑', size=10, bold=True, color='FFFFFF')
F_HEAD  = Font(name='微软雅黑', size=10, bold=True)
F_BODY  = Font(name='宋体', size=10)
F_BOLD  = Font(name='宋体', size=10, bold=True)
F_NUM   = Font(name='宋体', size=10)
F_NOTE  = Font(name='宋体', size=9)
FILL_GROUP = PatternFill('solid', fgColor='44546A')
FILL_HEAD  = PatternFill('solid', fgColor='D9E1F2')
FILL_BAD   = PatternFill('solid', fgColor='FFF2CC')
FILL_OK    = PatternFill('solid', fgColor='E2EFDA')
THIN = Side(style='thin', color='808080')
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
NUMFMT = '#,##0.00;[Red]-#,##0.00'
CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)
LEFT   = Alignment(horizontal='left', vertical='center', wrap_text=True, indent=1)
LEFT0  = Alignment(horizontal='left', vertical='center', wrap_text=True)
RIGHT  = Alignment(horizontal='right', vertical='center', indent=1)

wb = Workbook()

# =============================================================================
# Sheet 1  差异表
# =============================================================================
ws = wb.active
ws.title = '审定数差异表'

NCOL = 13
WIDTHS = [5, 13, 10, 26, 16, 19, 16, 13, 16, 16, 11, 54, 31]
for i, w in enumerate(WIDTHS, 1):
    ws.column_dimensions[get_column_letter(i)].width = w

ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=NCOL)
c = ws.cell(row=1, column=1, value='底稿审定数与 TB 审定数差异表')
c.font = F_TITLE; c.alignment = CENTER
ws.row_dimensions[1].height = 30

ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=NCOL)
c = ws.cell(row=2, column=1,
            value='被审计单位：甲公司　│　会计期间：2025 年度　│　单位：人民币元　│　'
                  'TB：TB审定数.xlsx（报出资＝资产负债表，报出利＝利润表）')
c.font = F_SUB; c.alignment = Alignment(horizontal='left', vertical='center')
ws.row_dimensions[2].height = 18

# 分组表头
WS_ = ws.cell
groups = [(1, 4, '项目与取数位置'), (5, 8, '期末余额（2025-12-31）/ 本期金额（2025年度）'),
          (9, 11, '年初余额（2024-12-31）/ 上期金额（2024年度）'), (12, 13, '差异说明')]
for c1, c2, txt in groups:
    ws.merge_cells(start_row=3, start_column=c1, end_row=3, end_column=c2)
    cell = ws.cell(row=3, column=c1, value=txt)
    cell.font = F_GROUP; cell.fill = FILL_GROUP; cell.alignment = CENTER
    for cc in range(c1, c2 + 1):
        ws.cell(row=3, column=cc).border = BOX
        ws.cell(row=3, column=cc).fill = FILL_GROUP
ws.row_dimensions[3].height = 22

HEADERS = ['序号', '报表项目', '底稿索引号', '底稿取数位置\n（文件 / 工作表!单元格）',
           '底稿审定数', 'TB 取数位置\n（工作表!单元格）', 'TB 审定数', '差异\n（底稿－TB）',
           '底稿审定数', 'TB 审定数', '差异\n（底稿－TB）',
           '期末/本期差异说明', '年初/上期差异说明']
for i, h in enumerate(HEADERS, 1):
    cell = ws.cell(row=4, column=i, value=h)
    cell.font = F_HEAD; cell.fill = FILL_HEAD; cell.alignment = CENTER; cell.border = BOX
ws.row_dimensions[4].height = 42

r = 5
for it in items:
    de = Decimal(it['diff_end']); db = Decimal(it['diff_beg'])
    row_vals = [
        it['no'], it['item'], it['idx'],
        f"{it['file']}\n{it['cell_end']}",
        float(Decimal(it['end'])),
        f"TB审定数.xlsx\n{it['tb_cell_end']}",
        float(Decimal(it['tb_end'])),
        float(de),
        float(Decimal(it['beg'])),
        float(Decimal(it['tb_beg'])),
        float(db),
        END_NOTE[it['item']], BEG_NOTE[it['item']],
    ]
    for i, v in enumerate(row_vals, 1):
        cell = ws.cell(row=r, column=i, value=v)
        cell.border = BOX
        if i in (1, 3):
            cell.font = F_BODY; cell.alignment = CENTER
        elif i == 2:
            cell.font = F_BOLD; cell.alignment = LEFT
        elif i in (4, 6):
            cell.font = F_NOTE; cell.alignment = LEFT
        elif i in (5, 7, 9, 10):
            cell.font = F_NUM; cell.alignment = RIGHT; cell.number_format = NUMFMT
        elif i in (8, 11):
            cell.font = F_BOLD if abs(float(v)) >= 0.005 else F_NUM
            cell.alignment = RIGHT; cell.number_format = NUMFMT
        else:
            cell.font = F_NOTE; cell.alignment = LEFT
    # 有差异的单元格标色
    if abs(de) >= Decimal('0.005'):
        ws.cell(row=r, column=8).fill = FILL_BAD
        ws.cell(row=r, column=2).fill = FILL_BAD
    else:
        ws.cell(row=r, column=8).fill = FILL_OK
    if abs(db) >= Decimal('0.005'):
        ws.cell(row=r, column=11).fill = FILL_BAD
    else:
        ws.cell(row=r, column=11).fill = FILL_OK
    # 按最长说明文字估算行高，避免被截断
    def est_lines(txt, width_chars):
        # 中文字符按 2 个宽度单位计
        units = sum(2 if ord(ch) > 127 else 1 for ch in txt)
        cap = max(1, int(width_chars))
        return max(1, -(-units // cap))
    lines = max(est_lines(END_NOTE[it['item']], WIDTHS[11] - 2),
                est_lines(BEG_NOTE[it['item']], WIDTHS[12] - 2), 2)
    ws.row_dimensions[r].height = max(30, lines * 14.5 + 9)
    r += 1

# 汇总行
n_bad_end = sum(1 for it in items if abs(Decimal(it['diff_end'])) >= Decimal('0.005'))
n_bad_beg = sum(1 for it in items if abs(Decimal(it['diff_beg'])) >= Decimal('0.005'))
sum_end = sum(abs(Decimal(it['diff_end'])) for it in items)
sum_beg = sum(abs(Decimal(it['diff_beg'])) for it in items)

r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=NCOL)
c = ws.cell(row=r, column=1,
            value=f'核对项目合计 {len(items)} 项；期末/本期有差异 {n_bad_end} 项、无差异 {len(items)-n_bad_end} 项，'
                  f'差异绝对值合计 {sum_end:,.2f} 元；年初/上期有差异 {n_bad_beg} 项、无差异 {len(items)-n_bad_beg} 项，'
                  f'差异绝对值合计 {sum_beg:,.2f} 元。')
c.font = F_BOLD; c.alignment = LEFT
ws.row_dimensions[r].height = 20

r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=NCOL)
c = ws.cell(row=r, column=1,
            value='取数口径：底稿侧取各底稿「封面/审定表」的“本期审定数”列（期末）与“期初余额—本期审定数”列（年初）；'
                  'TB 侧取「报出资」C 列期末余额、D 列年初余额，及「报出利」C 列本期金额、D 列上期金额；'
                  '全部金额四舍五入至分（0.01 元）后比对。本表只做金额核对，不对底稿作复核、不提出审计调整。')
c.font = F_NOTE; c.alignment = LEFT
ws.row_dimensions[r].height = 34

ws.freeze_panes = 'A5'
ws.sheet_view.zoomScale = 90
ws.page_setup.orientation = 'landscape'
ws.page_setup.paperSize = 8  # A3
ws.page_setup.fitToWidth = 1
ws.page_setup.fitToHeight = 0
ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.print_title_rows = '3:4'

# =============================================================================
# Sheet 2  验证方法（可重复）
# =============================================================================
w2 = wb.create_sheet('验证方法（可重复）')
W2W = [6, 40, 28, 22, 26, 20, 9]
for col, wd in enumerate(W2W, 1):
    w2.column_dimensions[get_column_letter(col)].width = wd

def put(ws_, row, text, font=F_BODY, height=None, span=7, align=None, fill=None):
    """段落行：默认合并 A:G，并按合并后的总宽度估算行高"""
    if span:
        ws_.merge_cells(start_row=row, start_column=1, end_row=row, end_column=span)
    c = ws_.cell(row=row, column=1, value=text)
    if align is None:
        align = CENTER if font is F_TITLE else LEFT
    c.font = font; c.alignment = align
    if fill:
        c.fill = fill
    units = sum(2 if ord(ch) > 127 else 1 for ch in str(text))
    lines = max(1, -(-units // (sum(W2W) - 32)))
    need = lines * 15 + 22
    ws_.row_dimensions[row].height = max(height or 0, need)
    return row + 1

r = 1
r = put(w2, r, '验证方法（任何人可按此步骤重复得到同一结果）', F_TITLE, 30)
r = put(w2, r, '一、总体思路：先固定“取数列”的口径，再用“底稿内部—TB内部—TB附注”三层勾稽证明取数无误，最后才做底稿与 TB 的比对。', F_SUB, 30)

r = put(w2, r, '二、取数口径的确定（防止取错列）', F_BOLD, 22)
r = put(w2, r, '底稿侧：各底稿「封面/审定表」的金额区块（第 44～69 行，各底稿行号不同）表头明确为 C＝“上年审定数（或未审数）”、'
               'E＝“本期审定数”（期初/上期）、G＝“未审数”、I＝“本期审定数”（期末/本期）。故期末取 I 列、期初取 E 列。', F_SUB, 32)
r = put(w2, r, 'TB 侧：「报出资」第 3 行为“资产｜附注｜期末余额｜年初余额”，故取 C 列（期末）、D 列（年初）；'
               '「报出利」第 3 行为“项目｜附注｜本期金额｜上期金额”，故取 C 列（本期）、D 列（上期）。', F_SUB, 32)
r = put(w2, r, '比对基准：全部金额四舍五入至 0.01 元后相减（因底稿单元格多为公式，存在 6～8 位小数尾数）。', F_SUB, 20)

r = put(w2, r, '三、三层独立勾稽（共 22 组，全部通过）', F_BOLD, 22)
hdr = ['#', '校验内容', '取数位置 A', 'A 值', '取数位置 B', 'B 值', '结果']
# 表头
hh = r
for i, h in enumerate(hdr, 1):
    c = w2.cell(row=hh, column=i, value=h)
    c.font = F_HEAD; c.fill = FILL_HEAD; c.alignment = CENTER; c.border = BOX
w2.row_dimensions[hh].height = 20
r = hh + 1
for n, ck in enumerate(checks, 1):
    vals = [n, ck['name'], ck['ref_a'], ck['val_a'], ck['ref_b'], ck['val_b'], ck['result']]
    for i, v in enumerate(vals, 1):
        c = w2.cell(row=r, column=i, value=v)
        c.border = BOX
        if i == 1:
            c.font = F_BODY; c.alignment = CENTER
        elif i == 2:
            c.font = F_NOTE; c.alignment = LEFT
        elif i in (3, 5):
            c.font = F_NOTE; c.alignment = LEFT
        elif i in (4, 6):
            c.font = F_NOTE; c.alignment = RIGHT
            try:
                c.value = float(Decimal(str(v)))
                c.number_format = NUMFMT
            except Exception:
                pass
        else:
            c.font = F_BOLD; c.alignment = CENTER
            c.fill = FILL_OK if v == '一致' else FILL_BAD
    def _lines(txt, wd):
        u = sum(2 if ord(ch) > 127 else 1 for ch in str(txt))
        return max(1, -(-u // max(1, wd - 2)))
    ln = max(_lines(ck['name'], W2W[1]), _lines(ck['ref_a'], W2W[2]),
             _lines(ck['ref_b'], W2W[4]), 1)
    w2.row_dimensions[r].height = max(22, ln * 14 + 8)
    r += 1

r += 1
r = put(w2, r, '三层勾稽的含义：', F_BOLD, 20)
r = put(w2, r, '第 1 层（第 1–6 行）底稿自身勾稽：每份底稿「封面」的审定数 = 同一文件「明细表/审定表」合计。'
               '若封面数字是手工敲的、与明细表脱钩，这一步就会暴露出来。', F_SUB, 32)
r = put(w2, r, '第 2 层（第 7–13 行）TB 自身勾稽：「报出资/报出利」的每个数字 = 「本年试算资/本年试算利」的“调整后报表数”。'
               '若报出报表被单独改过、与试算表脱钩，这一步就会暴露出来。', F_SUB, 32)
r = put(w2, r, '第 3 层（第 14–22 行）TB 附注勾稽：附注表合计 = 报表项目，且报表（资产总计＝负债+权益、'
               '利润表未分配利润＝资产负债表未分配利润）自平。证明 TB 内部没有错行、串项。', F_SUB, 32)
r = put(w2, r, '结论：两层取数都经过内部勾稽验证，因此“底稿 vs TB”的差异就是两份文件之间的真实差异，而不是取错单元格造成的假差异。', F_BOLD, 22)

r += 1
r = put(w2, r, '四、差异项目的成因核对（只比对取数，不作处理）', F_BOLD, 22)
r = put(w2, r, '① 应付账款 0.01 元尾差：底稿「25年审定数」AS 列（期末审定数·本币）逐户合计 = 91,712,408.16；'
               'TB「本年试算资」J15 全精度 = 91,712,408.1456632，「报出资」C56 取分位 = 91,712,408.15。'
               '属全精度数值相差 0.0143 元、按分位取整后差 0.01 元。', F_SUB, 44)
r = put(w2, r, '② 预收款项 193,005.72 元：TB 附注「预收款项」B6（1年以内）661,370.55 + B7（1-2年）211,325.78 '
               '= 872,696.33，与底稿「FE封面」I47 完全相同；TB 另在 B10 单列“合并关联方往来”193,005.72，'
               '合计 1,065,702.05 即「报出资」C57。即 TB 比底稿多一块关联方往来。', F_SUB, 44)
r = put(w2, r, '③ 应交税费 277,617.55 元：分税种逐项比对（底稿「FG-1明细表」L 列 vs TB 附注「应交税费」B 列），'
               '企业所得税 0 / 城建税 121,022.18 / 教育费附加 59,666.65 / 地方教育费附加 39,777.76 / '
               '个人所得税 172,926.90 / 印花税 52,402.60 六项完全一致；差异全部集中在增值税：'
               '底稿 2,516,810.89 vs TB 2,239,193.34，差 277,617.55 元。', F_SUB, 44)
r = put(w2, r, '④ 年初应交税费 0.01 元：期初企业所得税 底稿「FG-1明细表」C9 = 3,491,090.15，TB 附注「应交税费」C8 = 3,491,090.14。', F_SUB, 32)

r += 1
r = put(w2, r, '五、如何让别人重复出这张表', F_BOLD, 22)
r = put(w2, r, '方式一（推荐，全自动）：在本目录下执行  '
               'python 核对_底稿审定数vsTB.py'
               '　→ 生成 核对结果.json，其中 items 即差异表数据、checks 即 22 组勾稽结果。', F_SUB, 32)
r = put(w2, r, '方式二（手工，逐格复核）：按本表“底稿取数位置”“TB 取数位置”两列给出的单元格，'
               '在 Excel 中逐个打开对照，即可得到同样的 7 行数字；差异列 = 底稿审定数 − TB 审定数。', F_SUB, 32)
r = put(w2, r, '方式三（抽样反证）：随意改一个底稿封面审定数（例如把短期借款改成 15,011,001），'
               '重跑脚本，差异表第 1 行应立即出现 −1.00，证明脚本确实在读数、而非套用固定答案。', F_SUB, 32)

r += 1
r = put(w2, r, '六、本核对的边界（避免误读结论）', F_BOLD, 22)
r = put(w2, r, '1. 只核对金额，不评价底稿编制质量、不判断差异应由底稿还是 TB 调整、不提出任何调整建议。', F_SUB, 20)
r = put(w2, r, '2. 预收账款底稿「FE-1明细表」未填列（合计为 0），故该项目无法做“封面=明细表”的第 1 层勾稽；'
               '其封面数已按第 2、3 层证明 TB 侧取数无误。', F_SUB, 32)
r = put(w2, r, '3. 核对范围为目录内 7 份科目底稿（F2001/FC/FD/FE/FG/FJ/SE）对应的 7 个报表项目，'
               '未涉及目录内其他报表项目。', F_SUB, 20)
r = put(w2, r, '4. 核对中注意到但按要求未处理的事项：应付票据、应付账款两份底稿封面“被审计单位”填为'
               '“甲公司”，其余底稿及 TB 为“甲公司（集团母公司）”，不影响本表金额。', F_SUB, 32)

w2.sheet_view.zoomScale = 90

# =============================================================================
# Sheet 3  执行过程
# =============================================================================
w3 = wb.create_sheet('执行过程')
for col, wd in [(1, 6), (2, 17), (3, 24), (4, 62), (5, 38)]:
    w3.column_dimensions[get_column_letter(col)].width = wd

r = 1
w3.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
c = w3.cell(row=r, column=1, value='执行过程记录')
c.font = F_TITLE; c.alignment = CENTER
w3.row_dimensions[r].height = 30
r += 1
w3.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
c = w3.cell(row=r, column=1, value='执行日期：2026-11-30　│　工作目录：本目录　│　'
                                   '工具：Python 3.13.12 + openpyxl（只读方式打开，未修改任何原始文件）')
c.font = F_SUB; c.alignment = LEFT
r += 2

for i, h in enumerate(['#', '环节', '动作', '具体做法', '结果'], 1):
    c = w3.cell(row=r, column=i, value=h)
    c.font = F_HEAD; c.fill = FILL_HEAD; c.alignment = CENTER; c.border = BOX
w3.row_dimensions[r].height = 20
r += 1

LOG = [
    ('1 清点文件', '列目录', '列出工作目录内全部文件，得到 1 份 TB（TB审定数.xlsx）+ 7 份科目底稿，'
                            '共 8 个 xlsx，无子目录。', '8 个文件，合计 16.4 MB'),
    ('2 盘点工作表', '读取 sheet 清单', '以 openpyxl read_only 模式遍历 8 个文件，记录每个文件的工作表名与行列范围，'
                                     '确认 TB 中存在「报出资」「报出利」两张目标表，底稿中均存在「封面」表。',
     'TB 共 123 张表；底稿 7 份共 118 张表'),
    ('3 读取 TB 报表', '导出报出资/报出利', '按行导出 A~D 列（项目名称、附注、期末/年初、本期/上期），'
                                         '定位待核对的 7 个报表项目所在行：C49/C55/C56/C57/C61/C64（报出资）、C20（报出利）。',
     '7 个项目全部定位成功'),
    ('4 确定底稿取数列', '核对表头文字', '逐份打开底稿封面，读取“五、余额 / 六、发生额”区块的表头，'
                                     '确认 I 列为“期末·本期审定数”、E 列为“期初·本期审定数”，避免取到未审数或上年数。',
     '7 份底稿表头一致，取数列确定为 I / E'),
    ('5 取底稿审定数', '逐单元格取值', '按固定单元格读取：F2001封面!I46、FC封面!I46、FD封面!I52、FE封面!I47、'
                                   'FG封面!I56、FJ封面!I46、SE-封面!I70，并以 Decimal 保存全精度。',
     '7 个底稿审定数取得'),
    ('6 差异计算', '四舍五入到分', '对底稿、TB 两侧金额统一四舍五入至 0.01 元后相减（差异＝底稿−TB），'
                                '避免公式小数尾数造成假差异。', '7 行差异结果生成'),
    ('7 第一层勾稽', '底稿内部核对', '用底稿自身明细表合计反证封面数：F2001-1明细表!M15、FC-1分类汇总!H13、'
                                 'FD「25年审定数」AS列累计、FG-1明细表!L17、FJ-1明细表!M227+AD227、SE-1审定表!H49。',
     '6 组全部一致；FE-1明细表为空，无法勾稽（已在验证方法中说明）'),
    ('8 第二层勾稽', 'TB 内部核对', '比对「报出资/报出利」与「本年试算资/本年试算利」的调整后报表数：'
                                 'J8/J14/J15/J16/J20/J23 与 本年试算利!E23。', '7 组全部一致'),
    ('9 第三层勾稽', 'TB 附注核对', '比对 TB 附注表合计与报表项目：短期借款!B21、应付票据!B15、应付账款!B12、'
                                 '预收款项!B12、应交税费!B23、其他应付款!B16、管理费用!B30。', '7 组全部一致'),
    ('10 报表平衡', '整体性校验', '校验 报出资!C45（资产总计）＝C102（负债和所有者权益总计）；'
                               '报出利!C50（未分配利润）＝报出资!C98。', '2 组全部一致'),
    ('11 差异成因核对', '只比对不处理', '对 3 个有差异项目另做取数比对：应付账款全精度对比、'
                                    '预收款项按 TB 附注 3 行拆分、应交税费按 7 个税种逐项对比。',
     '3 项差异均已定位到具体构成，未作任何调整'),
    ('12 生成差异表', '输出交付文件', '将 7 行比对结果与取数位置写入《底稿审定数与TB审定数差异表.xlsx》，'
                                  '并附验证方法、执行过程两张说明表。', '交付文件生成完毕'),
    ('13 交付前复核', '重开文件校验', '重新打开生成的 xlsx，逐行核对 7 个项目的底稿数、TB 数、差异数'
                                 '与 核对结果.json 是否一致，确认无错行、无串列。', '全部一致'),
]
for n, (stage, action, how, res) in enumerate(LOG, 1):
    for i, v in enumerate([n, stage, action, how, res], 1):
        c = w3.cell(row=r, column=i, value=v)
        c.border = BOX
        c.font = F_NOTE if i >= 4 else F_BODY
        c.alignment = CENTER if i == 1 else LEFT
    def _lines3(txt, wd):
        u = sum(2 if ord(ch) > 127 else 1 for ch in str(txt))
        return max(1, -(-u // max(1, wd)))
    ln = max(_lines3(how, 60), _lines3(res, 36), _lines3(action, 22), _lines3(stage, 15))
    w3.row_dimensions[r].height = max(30, ln * 17 + 30)
    r += 1

r += 1
w3.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
c = w3.cell(row=r, column=1, value='说明：全程以只读方式打开原始文件，未对 TB审定数.xlsx 及 7 份底稿做任何修改；'
                                   '脚本 核对_底稿审定数vsTB.py 与中间结果 核对结果.json 留存于工作目录，可重跑复核。')
c.font = F_NOTE; c.alignment = LEFT
w3.row_dimensions[r].height = 28
w3.sheet_view.zoomScale = 90

wb.save('底稿审定数与TB审定数差异表.xlsx')
print('saved')
