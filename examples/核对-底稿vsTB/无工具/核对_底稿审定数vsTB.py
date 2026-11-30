# -*- coding: utf-8 -*-
"""
底稿审定数 与 TB审定报表(报出资/报出利) 核对程序  v1.0
--------------------------------------------------------------------------------
用途: 逐项读取"底稿封面/审定表"的本期审定数与 TB"报出资/报出利"的期末(本期)金额,
      四舍五入至分后进行比对, 并执行 4 组可重复的交叉勾稽校验。
依赖: Python 3.13 + openpyxl
运行: python 核对_底稿审定数vsTB.py      -> 生成 核对结果.json
--------------------------------------------------------------------------------
"""
import json
from decimal import Decimal, ROUND_HALF_UP
import openpyxl

Q = Decimal('0.01')

def dec(v):
    """单元格值 -> Decimal(全精度); None/文本数字/Decimal 兼容"""
    if v is None:
        return Decimal('0')
    if isinstance(v, bool):
        return Decimal('0')
    if isinstance(v, Decimal):
        return v
    if isinstance(v, (int, float)):
        return Decimal(repr(float(v)))
    if isinstance(v, str):
        try:
            return Decimal(v.replace(',', '').strip())
        except Exception:
            return Decimal('0')
    return Decimal('0')

def r2(x):
    """四舍五入到分"""
    return Decimal(x).quantize(Q, rounding=ROUND_HALF_UP)

def load(path, read_only=False):
    return openpyxl.load_workbook(path, data_only=True, read_only=read_only)

# =============================================================================
# 一、取数清单（全部为固定单元格引用，人工可逐一复核）
# =============================================================================
# (序号, 报表项目, 底稿文件, 底稿工作表, 底稿索引号, 期末列, 期初列)
PAPER = [
    (1, '短期借款',   '短期借款.xlsx',   'F2001封面', 'F2001', 'I46', 'E46'),
    (2, '应付票据',   '应付票据.xlsx',   'FC封面',    'FC',    'I46', 'E46'),
    (3, '应付账款',   '应付账款.xlsx',   'FD封面',    'FD',    'I52', 'E52'),
    (4, '预收款项',   '预收账款.xlsx',   'FE封面',    'FE',    'I47', 'E47'),
    (5, '应交税费',   '应交税费.xlsx',   'FG封面',    'FG',    'I56', 'E56'),
    (6, '其他应付款', '其他应付款.xlsx', 'FJ封面',    'FJ',    'I46', 'E46'),
    (7, '管理费用',   '管理费用.xlsx',   'SE-封面',   'SE',    'I70', 'E70'),
]

# TB: (报表项目, 工作表, 项目名所在单元格, 期末列, 期初列)
TB_CELL = [
    ('短期借款',   '报出资', 'A49', 'C49', 'D49'),
    ('应付票据',   '报出资', 'A55', 'C55', 'D55'),
    ('应付账款',   '报出资', 'A56', 'C56', 'D56'),
    ('预收款项',   '报出资', 'A57', 'C57', 'D57'),
    ('应交税费',   '报出资', 'A61', 'C61', 'D61'),
    ('其他应付款', '报出资', 'A64', 'C64', 'D64'),
    ('管理费用',   '报出利', 'A20', 'C20', 'D20'),
]

out = {'items': [], 'checks': [], 'notes': []}

# ---- 底稿侧 ----
for no, item, f, sh, idx, c_end, c_beg in PAPER:
    wb = load(f, read_only=(f == '预收账款.xlsx'))
    ws = wb[sh]
    hdr_row = int(c_end[1:]) - 1
    out['items'].append({
        'no': no, 'item': item, 'file': f, 'sheet': sh, 'idx': idx,
        'cell_end': f'{sh}!{c_end}', 'cell_beg': f'{sh}!{c_beg}',
        'end_raw': str(dec(ws[c_end].value)),
        'beg_raw': str(dec(ws[c_beg].value)),
        'end': str(r2(dec(ws[c_end].value))),
        'beg': str(r2(dec(ws[c_beg].value))),
        'hdr': f'I{hdr_row}={ws[f"I{hdr_row}"].value} / E{hdr_row}={ws[f"E{hdr_row}"].value}',
    })
    wb.close()

# ---- TB 侧 ----
wbs = load('TB审定数.xlsx', read_only=True)
BS, PL = wbs['报出资'], wbs['报出利']
for item, sh, lab, c_end, c_beg in TB_CELL:
    ws = BS if sh == '报出资' else PL
    rec = next(r for r in out['items'] if r['item'] == item)
    rec.update({
        'tb_sheet': sh, 'tb_cell_end': f'{sh}!{c_end}', 'tb_cell_beg': f'{sh}!{c_beg}',
        'tb_label': str(ws[lab].value).strip(),
        'tb_end_raw': str(dec(ws[c_end].value)),
        'tb_beg_raw': str(dec(ws[c_beg].value)),
        'tb_end': str(r2(dec(ws[c_end].value))),
        'tb_beg': str(r2(dec(ws[c_beg].value))),
    })
    rec['diff_end'] = str(Decimal(rec['end']) - Decimal(rec['tb_end']))
    rec['diff_beg'] = str(Decimal(rec['beg']) - Decimal(rec['tb_beg']))

# =============================================================================
# 二、交叉勾稽校验（每组均给出单元格，可重复）
# =============================================================================
def chk(name, a_ref, a_val, b_ref, b_val, tol='0.005'):
    a, b = r2(dec(a_val)), r2(dec(b_val))
    d = a - b
    out['checks'].append({
        'name': name, 'ref_a': a_ref, 'val_a': str(a),
        'ref_b': b_ref, 'val_b': str(b),
        'diff': str(d), 'tol': tol,
        'result': '一致' if abs(d) <= Decimal(tol) else '不一致',
    })

# 2.1 底稿封面 <-> 底稿自身明细表(合计行)
wb1 = load('短期借款.xlsx'); chk('底稿 短期借款 封面I46 = 明细表M15', 'F2001-1明细表!M15',
    wb1['F2001-1明细表']['M15'].value, 'F2001封面!I46', wb1['F2001封面']['I46'].value); wb1.close()
wb2 = load('应付票据.xlsx'); chk('底稿 应付票据 封面I46 = 分类汇总表H13', 'FC-1分类汇总!H13',
    wb2['FC-1分类汇总']['H13'].value, 'FC封面!I46', wb2['FC封面']['I46'].value); wb2.close()
wb3 = load('管理费用.xlsx'); chk('底稿 管理费用 SE-封面!I70 = SE-1审定表!H49', 'SE-1审定表!H49',
    wb3['SE-1审定表']['H49'].value, 'SE-封面!I70', wb3['SE-封面']['I70'].value); wb3.close()
wb4 = load('应交税费.xlsx'); chk('底稿 应交税费 封面I56 = FG-1明细表!L17', 'FG-1明细表!L17',
    wb4['FG-1明细表']['L17'].value, 'FG封面!I56', wb4['FG封面']['I56'].value); wb4.close()
wb5 = load('其他应付款.xlsx'); chk('底稿 其他应付款 封面I46 = FJ-1明细表 未审M227+调整AD227', 'FJ-1明细表!M227+AD227',
    dec(wb5['FJ-1明细表']['M227'].value) + dec(wb5['FJ-1明细表']['AD227'].value),
    'FJ封面!I46', wb5['FJ封面']['I46'].value); wb5.close()

# 应付账款: 明细表全精度合计(AS列) 对比 封面
wb6 = load('应付账款.xlsx')
ws6 = wb6['25年审定数']
s6 = sum((dec(ws6.cell(row=r, column=45).value) for r in range(6, 943)), Decimal('0'))
chk('底稿 应付账款 封面I52 = 25年审定数 AS列(期末审定数本币)合计', '25年审定数!AS6:AS942 合计',
    s6, 'FD封面!I52', wb6['FD封面']['I52'].value)
out['notes'].append({'k': '底稿应付账款明细全精度合计', 'v': str(s6)})
wb6.close()

# 2.2 TB 报出资/报出利 <-> TB 本年试算表 调整后报表数
ws_bs, ws_pl = wbs['本年试算资'], wbs['本年试算利']
for item, trow in [('短期借款', 8), ('应付票据', 14), ('应付账款', 15), ('预收款项', 16),
                   ('应交税费', 20), ('其他应付款', 23)]:
    rec = next(r for r in out['items'] if r['item'] == item)
    chk(f'TB 报出资!{rec["tb_cell_end"].split("!")[1]} = 本年试算资!J{trow}(调整后报表数)',
        f'本年试算资!J{trow}', ws_bs[f'J{trow}'].value, rec['tb_cell_end'], rec['tb_end'])
chk('TB 报出利!C20 = 本年试算利!E23(调整后报表数)', '本年试算利!E23',
    ws_pl['E23'].value, '报出利!C20', next(r for r in out['items'] if r['item'] == '管理费用')['tb_end'])

# 2.3 TB 附注表合计 <-> 报表项目
for item, sh, cell in [('短期借款', '短期借款', 'B21'), ('应付票据', '应付票据', 'B15'),
                       ('应付账款', '应付账款', 'B12'), ('预收款项', '预收款项', 'B12'),
                       ('应交税费', '应交税费', 'B23'), ('其他应付款', '其他应付款', 'B16'),
                       ('管理费用', '管理费用', 'B30')]:
    rec = next(r for r in out['items'] if r['item'] == item)
    chk(f'TB 附注[{sh}]合计 {cell} = {rec["tb_cell_end"]}', f'{sh}!{cell}',
        wbs[sh][cell].value, rec['tb_cell_end'], rec['tb_end'])

# 2.4 报表整体平衡
chk('TB 报出资 资产总计C45 = 负债和所有者权益总计C102', '报出资!C45', BS['C45'].value,
    '报出资!C102', BS['C102'].value, tol='0.00')
chk('TB 报出利 未分配利润C50 = 报出资 未分配利润C98', '报出利!C50', PL['C50'].value,
    '报出资!C98', BS['C98'].value, tol='0.00')

# =============================================================================
# 三、差异项目的原因核对（仅取数比对，不作处理）
# =============================================================================
# 3.1 预收款项: TB附注拆分
ys = wbs['预收款项']
a = dec(ys['B6'].value) + dec(ys['B7'].value)   # 1年以内 + 1-2年
out['notes'].append({'k': 'TB预收款项附注 1年以内B6+1-2年B7', 'v': str(a)})
out['notes'].append({'k': 'TB预收款项附注 合并关联方往来B10', 'v': str(dec(ys['B10'].value))})

# 3.2 应交税费: 分税种比对(底稿FG-1明细表L列 vs TB附注B列)
wfg = load('应交税费.xlsx')
fg = wfg['FG-1明细表']
by_tax = []
for fg_row, tb_row in [(8, 5), (9, 8), (11, 10), (12, 13), (13, 14), (14, 9), (15, 18)]:
    by_tax.append({
        'tax': str(fg[f'A{fg_row}'].value).strip(),
        'paper': str(r2(dec(fg[f'L{fg_row}'].value))),
        'tb': str(r2(dec(wbs['应交税费'][f'B{tb_row}'].value))),
        'diff': str(r2(dec(fg[f'L{fg_row}'].value)) - r2(dec(wbs['应交税费'][f'B{tb_row}'].value))),
    })
out['notes'].append({'k': '应交税费分税种比对', 'v': by_tax})
wfg.close()

# 3.3 应付账款 全精度差
ws_tb = wbs['本年试算资']
out['notes'].append({'k': 'TB本年试算资 应付账款J15 全精度', 'v': str(dec(ws_tb['J15'].value))})

wbs.close()

with open('核对结果.json', 'w', encoding='utf-8') as fh:
    json.dump(out, fh, ensure_ascii=False, indent=1)

# ---- 控制台摘要 ----
print('=' * 96)
print(f"{'项目':<10}{'底稿(元)':>20}{'TB(元)':>20}{'期末差异':>14}")
for r in out['items']:
    print(f"{r['item']:<10}{Decimal(r['end']):>20,.2f}{Decimal(r['tb_end']):>20,.2f}{Decimal(r['diff_end']):>14,.2f}")
print('-' * 96)
print(f"{'项目':<10}{'底稿(元)':>20}{'TB(元)':>20}{'期初差异':>14}")
for r in out['items']:
    print(f"{r['item']:<10}{Decimal(r['beg']):>20,.2f}{Decimal(r['tb_beg']):>20,.2f}{Decimal(r['diff_beg']):>14,.2f}")
print('=' * 96)
bad = [c for c in out['checks'] if c['result'] != '一致']
print(f'交叉校验: 共 {len(out["checks"])} 组, 通过 {len(out["checks"]) - len(bad)} 组, 不一致 {len(bad)} 组')
for c in bad:
    print('  [不一致]', c['name'], c['val_a'], 'vs', c['val_b'], '差', c['diff'])
