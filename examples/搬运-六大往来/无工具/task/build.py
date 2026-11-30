# -*- coding: utf-8 -*-
"""把 extracted.json 写入 六大往来汇总.xlsx 的「六大往来」表，另存为 六大往来-2025_已搬运.xlsx。
采用直接改写 xl/worksheets/sheet2.xml 的方式，保证透视表/缓存/外链/表格对象等其余部件原样保留。"""
import os, re, json, zipfile, shutil, sys
from decimal import Decimal, ROUND_HALF_UP, getcontext

getcontext().prec = 40
os.chdir(os.path.dirname(os.path.abspath(__file__)))

SRC = "六大往来汇总.xlsx"
DST = "六大往来-2025_已搬运.xlsx"
Q2 = Decimal("0.01")

def RND(x, q=Q2):
    return x.quantize(q, rounding=ROUND_HALF_UP)

def num(d):
    """Decimal -> 简洁十进制字符串（去掉末尾无意义的0）"""
    s = format(d, "f")
    if "." in s:
        s = s.rstrip("0").rstrip(".")
    if s in ("", "-0"):
        s = "0"
    return s

def esc(s):
    return (str(s).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            .replace('"', "&quot;"))

rows = json.load(open("extracted.json", encoding="utf-8"))
FUNC = {"甲公司": "美元", "乙公司": "越南盾", "丙公司": "人民币"}
RMB_PER_FUNC = {"甲公司": Decimal("7.0288"),
                "乙公司": Decimal("7.0288") / Decimal("26265"),
                "丙公司": Decimal("1")}
RATES = [Decimal("0.05"), Decimal("0.15"), Decimal("0.5"), Decimal("1"), Decimal("1"), Decimal("1")]

# ---------------- 计算写入值 ----------------
out = []
adj_count = 0; adj_total = Decimal(0)
for x in rows:
    ent = x["主体"]; ccy = x["币种"] or FUNC[ent]
    orig = Decimal(x["原币"]); loc = Decimal(x["本位币"])
    rate1 = Decimal(x["汇率1"])
    # 汇率2（原币->人民币）：原币本身即人民币时严格取 1，否则 = 原币->本位币 × 本位币->人民币
    rate2 = Decimal("1") if ccy == "人民币" else rate1 * RMB_PER_FUNC[ent]
    rmb = RND(orig * rate2)
    age_loc = [Decimal(a) for a in x["账龄本位币"]]
    age_loc = (age_loc + [Decimal(0)] * 6)[:6]   # 应付账款只有 4 段，尾部补 0
    if loc != 0:
        factor = rmb / loc
        age_rmb = [RND(a * factor) for a in age_loc]
        resid = rmb - sum(age_rmb)
        if resid != 0 and any(age_loc):
            # 尾差调整到金额最大的账龄段
            idx = max(range(6), key=lambda i: abs(age_loc[i]))
            age_rmb[idx] += resid
            adj_count += 1; adj_total += resid
    else:
        age_rmb = [Decimal(0)] * 6
    if x["科目"] == "其他应收款":
        is_rel = x["关联方"] == "是"
        prov = Decimal(0) if is_rel else sum(a * t for a, t in zip(age_rmb, RATES))
    else:
        prov = None
    out.append(dict(x, 汇率2=rate2, 人民币=rmb, 账龄人民币=age_rmb, 坏账准备=prov,
                    币种=ccy))

# 自检：I=ROUND(G*H,2) 应等于底稿本位币；K 与账龄合计应等
bad = 0
for r in out:
    if RND(Decimal(r["原币"]) * Decimal(r["汇率1"])) != Decimal(r["本位币"]):
        bad += 1; print("!! 记账本位币对不上:", r["主体"], r["srcrow"], r["原币"], r["汇率1"], r["本位币"])
    if sum(r["账龄人民币"]) != r["人民币"]:
        bad += 1; print("!! 账龄合计≠人民币:", r["主体"], r["srcrow"], sum(r["账龄人民币"]), r["人民币"])
print("自检异常:", bad, "| 账龄尾差调整行数:", adj_count, "合计尾差:", adj_total)

N = len(out)
FIRST = 4
LAST = FIRST + N - 1
print("数据行:", FIRST, "-", LAST, "共", N, "行")

# ---------------- 单元格样式 ----------------
S_TEXT   = 21   # 宋体9 General 垂直居中
S_TEXT2  = 10   # TNR9 General 居中
S_TEXT3  = 22   # 宋体? 居中
S_NUM2   = 11   # #,##0.00_ 右
S_RATE4  = 12   # #,##0.0000_
S_ACC    = 13   # 会计 2 位小数
S_RATE_MANY = 25  # 新增：0.000000000000

def cell(ref, s, value=None, formula=None, text=False):
    if text:
        return f'<c r="{ref}" s="{s}" t="inlineStr"><is><t>{esc(value)}</t></is></c>'
    if formula:
        return f'<c r="{ref}" s="{s}"><f>{esc(formula)}</f><v>{num(value)}</v></c>'
    if value is None:
        return f'<c r="{ref}" s="{s}"/>'
    return f'<c r="{ref}" s="{s}"><v>{num(value)}</v></c>'

def numfmt_is_plain(d):
    """能否用 0.0000 精确表示（汇率像 7.0288、26265 这样），否则用 12 位小数格式"""
    if abs(d) >= Decimal("0.01"):
        return (d * 10000) == (d * 10000).to_integral_value()
    return False

row_xml = []
# 各数值列最大字符宽度（用于判断列宽是否够）
wmax = {c: 0 for c in "GHIJKLMNOPQRST"}
sum_rmb = sum_age = [Decimal(0)] * 6
sum_rmb_tot = Decimal(0)
sum_g = sum_i = sum_k = sum_l = Decimal(0)
sum_age = [Decimal(0)] * 6
for i, r in enumerate(out):
    rn = FIRST + i
    cells = []
    cells.append(cell(f"B{rn}", S_TEXT, r["主体"], text=True))
    cells.append(cell(f"C{rn}", S_TEXT, r["名称"], text=True))
    cells.append(cell(f"D{rn}", S_TEXT2, r["科目"], text=True))
    cells.append(cell(f"E{rn}", S_TEXT2, r["关联方"], text=True))
    cells.append(cell(f"F{rn}", S_TEXT3, r["币种"], text=True))
    g = Decimal(r["原币"]); h = Decimal(r["汇率1"])
    ii = RND(g * h); k = Decimal(r["人民币"])
    cells.append(cell(f"G{rn}", S_NUM2, g))
    cells.append(cell(f"H{rn}", S_RATE4 if numfmt_is_plain(h) else S_RATE_MANY, h))
    cells.append(cell(f"I{rn}", S_ACC, ii, formula=f"ROUND(G{rn}*H{rn},2)"))
    j = Decimal(r["汇率2"])
    cells.append(cell(f"J{rn}", S_RATE4 if numfmt_is_plain(j) else S_RATE_MANY, j))
    cells.append(cell(f"K{rn}", S_ACC, k, formula=f"ROUND(G{rn}*J{rn},2)"))
    prov = r["坏账准备"]
    if prov is not None:
        cells.append(cell(f"L{rn}", S_ACC, prov))
    ages = r["账龄人民币"]
    for col, v in zip("MNOPQR", ages):
        cells.append(cell(f"{col}{rn}", S_ACC, v))
    sup = sum(a * t for a, t in zip(ages, RATES)) if prov is not None else Decimal(0)
    s_val = (sup - prov) if (prov is not None and prov > 0) else Decimal(0)
    cells.append(cell(f"S{rn}", S_ACC, s_val,
                      formula=f"IF(L{rn}>0,SUMPRODUCT($M$2:$R$2,M{rn}:R{rn})-L{rn},0)"))
    t_val = k - sum(ages)
    cells.append(cell(f"T{rn}", S_ACC, t_val, formula=f"K{rn}-SUM(M{rn}:R{rn})"))
    row_xml.append(f'<row r="{rn}" ht="12" customHeight="1" spans="1:21">' + "".join(cells) + "</row>")
    for c, v in zip("GHIJK", [g, h, ii, j, k]):
        wmax[c] = max(wmax[c], len(f"{float(v):,.4f}"))
    for c, v in zip("MNOPQRTS", list(ages) + [s_val, t_val]):
        wmax[c] = max(wmax[c], len(f"{float(v):,.2f}"))
    sum_g += g; sum_i += ii; sum_k += k
    if prov is not None:
        sum_l += prov
    for c in range(6):
        sum_age[c] += ages[c]

# ---------------- 行1/2 汇总公式 ----------------
ranges = f"{FIRST}:{LAST}"
def sub(c):
    return f'<c r="{c}1" s="13"><f>SUBTOTAL(9,{c}{FIRST}:{c}{LAST})</f><v>{num(round(float(sum_age["MNOPQR".index(c)] if c in "MNOPQR" else 0),2))}</v></c>'

row1 = ('<row r="1" spans="1:21"><c r="I1" s="13"/><c r="K1" s="13"/>'
        + "".join(f'<c r="{c}1" s="13"><f>SUBTOTAL(9,{c}{FIRST}:{c}{LAST})</f>'
                  f'<v>{num(sum_age["MNOPQR".index(c)] if c in "MNOPQR" else Decimal(0))}</v></c>'
                  for c in "MNOPQRST") + "</row>")
row2 = ('<row r="2" spans="1:21">'
        + f'<c r="G2" s="11"><f>SUBTOTAL(9,G{FIRST}:G{LAST})</f><v>{num(sum_g)}</v></c>'
        + f'<c r="I2" s="11"><f>SUBTOTAL(9,I{FIRST}:I{LAST})</f><v>{num(sum_i)}</v></c>'
        + f'<c r="K2" s="11"><f>SUBTOTAL(9,K{FIRST}:K{LAST})</f><v>{num(sum_k)}</v></c>'
        + f'<c r="L2" s="11"><f>SUBTOTAL(9,L{FIRST}:L{LAST})</f><v>{num(sum_l)}</v></c>'
        + '<c r="M2" s="13"><v>0.05</v></c><c r="N2" s="13"><v>0.15</v></c>'
          '<c r="O2" s="13"><v>0.5</v></c><c r="P2" s="13"><v>1</v></c>'
          '<c r="Q2" s="13"><v>1</v></c><c r="R2" s="13"><v>1</v></c></row>')

print("Σ账龄:", [str(a) for a in sum_age])
print("各列最宽字符数:", wmax)
print("Σ人民币:", sum_k, "Σ原币:", sum_g, "Σ本位币:", sum_i, "Σ坏账准备:", sum_l)

# ---------------- 组装 sheet2.xml ----------------
z = zipfile.ZipFile(SRC)
xml = z.read("xl/worksheets/sheet2.xml").decode("utf-8")
i0 = xml.index("<sheetData>"); i1 = xml.index("</sheetData>") + len("</sheetData>")
head, tail = xml[:i0], xml[i1:]
# 保留第 3 行表头
m = re.search(r'<row r="3".*?</row>', xml[i0:i1], re.S)
row3 = m.group(0)
new_sheet = (head
             .replace('ref="A1:U9"', f'ref="A1:U{LAST}"')
             + "<sheetData>" + row1 + row2 + row3 + "".join(row_xml) + "</sheetData>"
             + tail.replace('ref="B3:X9"', f'ref="B3:X{LAST}"'))
assert "A1:U9" not in new_sheet and 'B3:X9' not in new_sheet

# 列宽：VND/USD 金额位数多，按实际内容加宽 G/H/I/J/K/M/N/O/P/Q
WIDTH = {5: 9.5, 7: 21, 8: 13.5, 9: 21, 10: 15.5, 11: 17.5, 13: 15, 14: 14, 15: 12, 16: 12, 17: 12}
for col, w in WIDTH.items():
    pat = rf'<col min="{col}" max="{col}"[^>]*/>'
    new_sheet = re.sub(pat, f'<col min="{col}" max="{col}" width="{w}" customWidth="1"/>', new_sheet, count=1)

# ---------------- styles.xml 增加高精度汇率格式 ----------------
styles = z.read("xl/styles.xml").decode("utf-8")
if 'numFmtId="181"' not in styles:
    styles = styles.replace('<numFmt numFmtId="180"',
                            '<numFmt numFmtId="181" formatCode="0.000000000000"/><numFmt numFmtId="180"', 1)
    styles = re.sub(r'<numFmts count="(\d+)"', lambda mm: f'<numFmts count="{int(mm.group(1))+1}"', styles, 1)
    newxf = ('<xf numFmtId="181" fontId="4" fillId="0" borderId="0" xfId="0" '
             'applyNumberFormat="1" applyFont="1"><alignment vertical="center"/></xf>')
    styles = styles.replace("</cellXfs>", newxf + "</cellXfs>", 1)
    styles = re.sub(r'<cellXfs count="(\d+)"', lambda mm: f'<cellXfs count="{int(mm.group(1))+1}"', styles, 1)

# ---------------- 写出新包 ----------------
tmp = DST + ".tmp"
with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zo:
    for item in z.infolist():
        data = z.read(item.filename)
        if item.filename == "xl/worksheets/sheet2.xml":
            data = new_sheet.encode("utf-8")
        elif item.filename == "xl/styles.xml":
            data = styles.encode("utf-8")
        zi = zipfile.ZipInfo(item.filename, date_time=item.date_time)
        zi.compress_type = item.compress_type
        zi.external_attr = item.external_attr
        zo.writestr(zi, data)
z.close()
if os.path.exists(DST):
    os.remove(DST)
os.replace(tmp, DST)
print("已写出:", DST, os.path.getsize(DST), "bytes")

json.dump([{k: (str(v) if isinstance(v, Decimal) else v) for k, v in r.items()} for r in out],
          open("built.json", "w", encoding="utf-8"), ensure_ascii=False, indent=1,
          default=lambda o: str(o))
