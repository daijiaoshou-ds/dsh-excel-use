# -*- coding: utf-8 -*-
"""独立复算校验：不动原文件，只读新文件，逐项与底稿/JSON 比对。"""
import os, json, zipfile, re
from decimal import Decimal, ROUND_HALF_UP
from openpyxl import load_workbook

os.chdir(os.path.dirname(os.path.abspath(__file__)))
DST = "六大往来-2025_已搬运.xlsx"
Q2 = Decimal("0.01")
RND = lambda x: x.quantize(Q2, rounding=ROUND_HALF_UP)
dec = lambda v: Decimal(str(v)) if v is not None else Decimal(0)

ok = True
def chk(cond, msg):
    global ok
    print(("  OK  " if cond else "  FAIL") + "  " + msg)
    if not cond:
        ok = False

# 1) 包结构：原文件所有部件仍在
z_src = zipfile.ZipFile("六大往来汇总.xlsx")
z_dst = zipfile.ZipFile(DST)
src_names = set(z_src.namelist()); dst_names = set(z_dst.namelist())
chk(src_names == dst_names, f"部件集合与原件一致（{len(dst_names)} 个），无增删")
diff = [n for n in src_names if n != "xl/worksheets/sheet2.xml" and n != "xl/styles.xml"
        and z_src.read(n) != z_dst.read(n)]
chk(not diff, f"除目标工作表与样式外，其余部件字节完全相同（差异部件：{diff[:5]}）")
print("  透视表/缓存/外链部件数：",
      sum(1 for n in dst_names if "pivot" in n), "+", sum(1 for n in dst_names if "externalLink" in n))

# 2) 读新表
wb = load_workbook(DST, data_only=False)
wbv = load_workbook(DST, data_only=True)
chk(wb.sheetnames == ["外货币性项目", "六大往来", "Sheet2", "前五大透视", "应收账款前五大"],
    f"工作表顺序/名称不变：{wb.sheetnames}")
ws, wsv = wb["六大往来"], wbv["六大往来"]
built = json.load(open("built.json", encoding="utf-8"))
N = len(built)
FIRST, LAST = 4, 4 + N - 1
chk(ws.max_row == LAST, f"数据末行 = {ws.max_row}（预期 {LAST}）")
chk(ws["C3"].value == "客户/供应商正式名称", "表头 B3:U3 保留")

# 3) 逐行复核：数值与公式
errs = []
sum_k = Decimal(0)
sum_l = Decimal(0)
sum_m = [Decimal(0)] * 6
cnt = {"主体x关联方": {}, "科目x关联方": {}}
for i, rec in enumerate(built):
    r = FIRST + i
    g = dec(wsv[f"G{r}"].value); h = dec(ws[f"H{r}"].value); j = dec(ws[f"J{r}"].value)
    ii = dec(wsv[f"I{r}"].value); k = dec(wsv[f"K{r}"].value)
    l = dec(wsv[f"L{r}"].value)
    ages = [dec(wsv[f"{c}{r}"].value) for c in "MNOPQR"]
    s = dec(wsv[f"S{r}"].value); t = dec(wsv[f"T{r}"].value)
    if wsv[f"B{r}"].value != rec["主体"] or wsv[f"C{r}"].value != rec["名称"] \
       or wsv[f"D{r}"].value != rec["科目"] or wsv[f"E{r}"].value != rec["关联方"]:
        errs.append((r, "文本列不符"))
    if RND(g * h) != ii: errs.append((r, f"G*H={RND(g*h)} 但 I={ii}"))
    if RND(g * j) != k: errs.append((r, f"G*J={RND(g*j)} 但 K={k}"))
    if ii != dec(rec["本位币"]): errs.append((r, f"I={ii} 底稿本位币={rec['本位币']}"))
    if k != dec(rec["人民币"]): errs.append((r, k, rec["人民币"]))
    if sum(ages) != k: errs.append((r, f"账龄合计={sum(ages)} ≠ 人民币余额 {k}"))
    if s != 0: errs.append((r, f"校验1={s}"))
    if t != 0: errs.append((r, f"校验2={t}"))
    key = (rec["主体"], rec["关联方"])
    cnt["主体x关联方"][key] = cnt["主体x关联方"].get(key, 0) + 1
    key2 = (rec["科目"], rec["关联方"])
    cnt["科目x关联方"][key2] = cnt["科目x关联方"].get(key2, 0) + 1
    sum_k += k; sum_l += l
    for c in range(6):
        sum_m[c] += ages[c]
chk(not errs, f"逐行核对 {N} 行：文本/汇率乘积/账龄合计/校验1/校验2 全部通过（异常 {len(errs)} 条）")
for e in errs[:10]:
    print("     ", e)

# 4) 合计行
chk(dec(wsv["K2"].value) == sum_k, f"K2 汇总 {wsv['K2'].value} = 逐行合计 {sum_k}")
chk(dec(wsv["L2"].value) == sum_l, f"L2 汇总 {wsv['L2'].value} = 逐行合计 {sum_l}")
chk(all(dec(wsv[f"{c}1"].value) == sum_m[i] for i, c in enumerate("MNOPQR")),
    f"第1行账龄汇总 = 逐行合计 {[str(x) for x in sum_m]}")
rng = f"4:{LAST}"
chk(str(ws["K2"].value) == f"=SUBTOTAL(9,K{FIRST}:K{LAST})", f"K2 公式已扩到 {FIRST}:{LAST}")

# 5) 公式确实存在（不是硬值）
fcells = [(f"I{r}", f"ROUND(G{r}*H{r},2)") for r in range(FIRST, LAST + 1)] \
       + [(f"K{r}", f"ROUND(G{r}*J{r},2)") for r in range(FIRST, LAST + 1)]
badf = [(c, ws[c].value, exp) for c, exp in fcells if ws[c].value != "=" + exp]
chk(not badf, f"I/K 两列公式存在且正确（抽样异常 {len(badf)}）")
chk(str(ws[f"S{FIRST}"].value).startswith("=IF(L4>0,SUMPRODUCT"),
    "S 列校验1公式存在")
chk(str(ws[f"T{FIRST}"].value) == "=K4-SUM(M4:R4)", "T 列校验2公式存在")

# 6) 与原表行数/内容对比：确认 template 示例行已清除
chk(all(wsv[f"A{r}"].value is None for r in range(FIRST, LAST + 1)), "A 列（原“示例行”标记）已清空")

# 7) 分口径合计（人民币）
print("\n  —— 分口径（人民币余额，元）——")
by = {}
for rec in built:
    by.setdefault((rec["主体"], rec["关联方"]), Decimal(0))
for i, rec in enumerate(built):
    r = FIRST + i
    by[(rec["主体"], rec["关联方"])] += dec(wsv[f"K{r}"].value)
for kk in sorted(by):
    print(f"     {kk[0]} × {kk[1]}：{cnt['主体x关联方'][kk]:>4} 行  {by[kk]:>18,.2f}")
print(f"     合计：{N} 行  {sum(by.values()):>18,.2f}")
bysub = {}
for i, rec in enumerate(built):
    r = FIRST + i
    bysub[(rec["科目"], rec["关联方"])] = bysub.get((rec["科目"], rec["关联方"]), Decimal(0)) + dec(wsv[f"K{r}"].value)
print("  —— 分科目 ——")
for kk in sorted(bysub):
    print(f"     {kk[0]} × {kk[1]}：{cnt['科目x关联方'][kk]:>4} 行  {bysub[kk]:>18,.2f}")
print("\n结论:", "全部通过" if ok else "存在失败项")
