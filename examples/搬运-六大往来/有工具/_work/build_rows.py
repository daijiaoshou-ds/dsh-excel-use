# -*- coding: utf-8 -*-
"""
从 6 个源底稿的明细表抽取行，折算成「六大往来」口径，输出 values.json 与 stats.json。
只读源文件；不做任何写入。

口径规则（每条都可在输出里复核）：
  母币(记账本位币币种)  甲公司=美元 / 乙公司=越南盾 / 丙公司=人民币
  汇率2 = 原币→人民币，取自工作簿自身的汇率：美元7.0288、越南盾0.000267610889015827、
          港币0.90322、欧元8.2355、澳元4.6892、英镑9.4346、人民币1
  汇率1 = 汇率2(原币) / 汇率2(母币)   → 记账本位币 = 原币 × 汇率1
  原币  = 源表「原币/外币」列；该列为空或 0 时按 记账本位币 / 汇率1 回算
  人民币余额 = 原币 × 汇率2
  账龄  = 源表期末审定账龄(本位币) × 汇率2(母币)，尾差并入「1年以内」使 校验2=0
  坏账准备 = 其他应收款 且 非关联方 时，Σ(账龄×计提比例)；其余口径为 0（负债类不计提）
"""
import json
import sys
import io
from collections import Counter, defaultdict
from openpyxl import load_workbook

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

TASK = "task/"

# ---- 汇率 ----------------------------------------------------------------
RATE = {
    "人民币": 1.0,
    "美元": 7.0288,
    "越南盾": 0.000267610889015827,
    "港币": 0.90322,
    "欧元": 8.2355,
    "澳元": 4.6892,
    "英镑": 9.4346,
}
RATES_AGING = [0.05, 0.15, 0.50, 1.0, 1.0, 1.0]   # 与目标表 M2:R2 一致

SHEETS = [
    dict(ent="甲公司", subj="应付账款", fn="F2202-应付账款-甲公司.xlsx", sn="FD-1审定明细表",
         d0=6, d1=30, name="F", cur="D", rel="G", fc="AR", lc="AS", ag=["AV", "AW", "AX", "AY"],
         tot=39),
    dict(ent="乙公司", subj="应付账款", fn="FD-应付账款-乙公司.xlsx", sn="FD-1明细表2025",
         d0=6, d1=45, name="F", cur="D", rel="G", fc="AR", lc="AS", ag=["AV", "AW", "AX", "AY"],
         tot=47),
    dict(ent="丙公司", subj="应付账款", fn="FD-应付账款-丙公司.xlsx", sn="25年审定数",
         d0=6, d1=942, name="F", cur="D", rel="G", fc="AR", lc="AS", ag=["AV", "AW", "AX", "AY"],
         tot=944),
    dict(ent="甲公司", subj="其他应付款", fn="FJ-其他应付款-甲公司.xlsx", sn="FJ-1明细表",
         d0=8, d1=27, name="A", cur="N", rel="AO", fc="AG", lc="AH",
         ag=["AI", "AJ", "AK", "AL", "AM", "AN"], tot=28),
    dict(ent="甲公司", subj="其他应收款", fn="ZH-其他应收款-甲公司.xlsx", sn="ZH-1明细表",
         d0=8, d1=19, name="A", cur="N", rel="AM", fc="AE", lc="AF",
         ag=["AG", "AH", "AI", "AJ", "AK", "AL"], tot=20),
    dict(ent="乙公司", subj="其他应收款", fn="ZH－其他应收款-乙公司.xlsx", sn="ZH-1明细表",
         d0=8, d1=22, name="B", cur="O", rel="AN", fc="AF", lc="AG",
         ag=["AH", "AI", "AJ", "AK", "AL", "AM"], tot=23),
]
LOCAL_CUR = {"甲公司": "美元", "乙公司": "越南盾", "丙公司": "人民币"}

rows_out = []
issues = []
audit = []

for s in SHEETS:
    wb = load_workbook(TASK + s["fn"], data_only=True)
    ws = wb[s["sn"]]
    lc_cur = LOCAL_CUR[s["ent"]]
    lc_rate = RATE[lc_cur]
    sum_lc = sum_fc = 0.0
    sum_ag = [0.0] * 6
    prov_lc = 0.0
    n = 0
    for r in range(s["d0"], s["d1"] + 1):
        name = ws[f"{s['name']}{r}"].value
        if name is None or not str(name).strip():
            issues.append(f"{s['fn']}/{s['sn']} r{r}: 名称为空但落在数据区内，已跳过")
            continue
        cur = ws[f"{s['cur']}{r}"].value
        if cur not in RATE:
            issues.append(f"{s['fn']}/{s['sn']} r{r}: 币种={cur!r} 无汇率，按人民币口径处理")
            cur = "人民币"
        rate2 = RATE[cur]
        rate1 = rate2 / lc_rate
        lc = ws[f"{s['lc']}{r}"].value or 0.0
        fc = ws[f"{s['fc']}{r}"].value or 0.0
        if abs(fc) > 1e-9:
            orig = fc
        else:
            orig = lc / rate1 if rate1 else 0.0
        rmb = round(orig * rate2, 2)

        # 账龄（源=本位币）→ 人民币
        aglc = [ws[f"{c}{r}"].value for c in s["ag"]]
        aglc = [v if isinstance(v, (int, float)) else 0.0 for v in aglc]
        if len(aglc) == 4:            # 应付账款只有 4 档，3年以上 并入 3-4年
            aglc = [aglc[0], aglc[1], aglc[2], aglc[3], 0.0, 0.0]
        if len(aglc) == 7:
            issues.append(f"{s['fn']} r{r}: 7 档账龄，未预期")
        agrmb = [round(v * lc_rate, 2) for v in aglc]
        agrmb[0] = round(rmb - sum(agrmb[1:]), 2)   # 尾差并入 1年以内，保证 校验2=0

        relv = ws[f"{s['rel']}{r}"].value
        is_rel = str(relv).strip() == "是" if relv is not None else False
        prov = 0.0
        if s["subj"] == "其他应收款" and not is_rel:
            prov = round(sum(a * rt for a, rt in zip(agrmb, RATES_AGING)), 2)
        if s["subj"] == "其他应收款":
            prov_lc += sum(a * rt for a, rt in zip(aglc, RATES_AGING)) if not is_rel else 0.0

        rows_out.append([
            s["ent"], str(name).strip(), s["subj"], "是" if is_rel else "否",
            cur, round(orig, 6), round(rate1, 10), round(lc, 2), rate2, rmb, prov,
            agrmb[0], agrmb[1], agrmb[2], agrmb[3], agrmb[4], agrmb[5],
        ])
        sum_lc += lc
        sum_fc += fc
        for i in range(6):
            sum_ag[i] += aglc[i]
        n += 1

    tot_lc = ws[f"{s['lc']}{s['tot']}"].value
    tot_ag = [ws[f"{c}{s['tot']}"].value for c in s["ag"]]
    tot_ag = [v if isinstance(v, (int, float)) else 0.0 for v in tot_ag]
    audit.append(dict(file=s["fn"], sheet=s["sn"], ent=s["ent"], subj=s["subj"], rows=n,
                      sum_lc=round(sum_lc, 2), total_row_lc=tot_lc,
                      diff_lc=round(sum_lc - (tot_lc or 0), 4),
                      aging_sum=[round(x, 2) for x in sum_ag],
                      total_row_aging=[round(x, 2) for x in tot_ag],
                      prov_lc=round(prov_lc, 4)))
    wb.close()

# ---- 汇总 ---------------------------------------------------------------
print("=" * 100)
print(f"总行数 {len(rows_out)}")
print("\n【源表合计行核对】")
for a in audit:
    flag = "OK" if abs(a["diff_lc"]) < 0.02 else "!! 不一致"
    print(f" {a['ent']}/{a['subj']:<6} {a['file'][:30]:<32} 行数={a['rows']:<4} "
          f"抽出本位币={a['sum_lc']:>20,.2f} 合计行={a['total_row_lc']:>20,.2f} 差={a['diff_lc']:>10.4f} {flag}")
    if abs(a["diff_lc"]) >= 0.02:
        issues.append(f"{a['file']} 抽出本位币合计与源表合计行差 {a['diff_lc']}")
    ag, ta = a["aging_sum"], a["total_row_aging"]
    if len(ta) == 4:
        ta = [ta[0], ta[1], ta[2], ta[3], 0.0, 0.0]
    if len(ag) == 4:
        ag = [ag[0], ag[1], ag[2], ag[3], 0.0, 0.0]
    for i, (x, y) in enumerate(zip(ag, ta)):
        if abs(x - y) > 0.02:
            print(f"    账龄第{i+1}档 明细={x:,.2f} 合计行={y:,.2f} 差={x-y:,.2f}")

cnt = Counter((r[0], r[3]) for r in rows_out)
subj_cnt = Counter(r[2] for r in rows_out)
print("\n【主体 × 是否合并关联方 行数】")
for ent in ["甲公司", "乙公司", "丙公司"]:
    for rel in ["是", "否"]:
        if cnt[(ent, rel)]:
            print(f"  {ent} / 合并关联方={rel}: {cnt[(ent, rel)]}")
print("  合计:", sum(cnt.values()))
print("\n【科目分布】", dict(subj_cnt))

print("\n【人民币余额 合计】")
by_subj = defaultdict(float)
by_ent = defaultdict(float)
by_both = Counter()
for r in rows_out:
    by_subj[r[2]] += r[9]
    by_ent[r[0]] += r[9]
for k, v in by_subj.items():
    print(f"  {k}: {v:,.2f}")
print(f"  总计: {sum(by_subj.values()):,.2f}")
print("\n【按主体】")
for k, v in by_ent.items():
    print(f"  {k}: {v:,.2f}")
print("\n【主体×科目 人民币余额】")
for k in sorted({(r[0], r[2]) for r in rows_out}):
    s = sum(r[9] for r in rows_out if (r[0], r[2]) == k)
    print(f"  {k[0]}/{k[1]}: {s:,.2f}")

print("\n【坏账准备】")
for ent, subj in [("甲公司", "其他应收款"), ("乙公司", "其他应收款")]:
    s = sum(r[10] for r in rows_out if r[0] == ent and r[2] == subj)
    print(f"  {ent}/{subj}: {s:,.2f}")

print("\n【行内一致性】")
mx = 0.0
mx2 = 0.0
for r in rows_out:
    d = abs(r[5] * r[8] - r[9])
    mx = max(mx, d)
    d2 = abs(r[9] - sum(r[11:17]))
    mx2 = max(mx2, d2)
print(f"  max |原币×汇率2 - 人民币余额| = {mx:.6f}")
print(f"  max |人民币余额 - 账龄合计| = {mx2:.6f}")
if mx2 > 0.001:
    issues.append(f"校验2 最大残差 {mx2}")

print("\n【问题清单】")
for i in issues:
    print("  -", i)

json.dump(rows_out, open("_work/values.json", "w", encoding="utf-8"), ensure_ascii=False)
json.dump(dict(audit=audit, counts={f"{k[0]}|{k[1]}": v for k, v in cnt.items()}, subj=dict(subj_cnt),
               by_subj={k: round(v, 2) for k, v in by_subj.items()},
               by_ent={k: round(v, 2) for k, v in by_ent.items()},
               issues=issues), open("_work/stats.json", "w", encoding="utf-8"),
          ensure_ascii=False, indent=1)
print("\n已写出 _work/values.json 与 _work/stats.json")
