# -*- coding: utf-8 -*-
"""四条修复的回归：numfmt 的 `#`、数组公式护栏、tsv 列名、表头给多了的提示。

跑法：python tests/verify_workbubby_fixes.py
"""
from __future__ import annotations

import pathlib
import json
import sys
import tempfile

ROOT = pathlib.Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "py"))

import openpyxl                                           # noqa: E402
from openpyxl.worksheet.formula import ArrayFormula        # noqa: E402
from exceluse import kit, toolset                          # noqa: E402
from exceluse.numfmt import format_number                  # noqa: E402

TMP = pathlib.Path(tempfile.mkdtemp(prefix="wbfix_"))
fails: list[str] = []


def check(name: str, got, want) -> None:
    ok = got == want
    if not ok:
        fails.append(f"{name}: 得到 {got!r}，要 {want!r}")
    print(f"  {'ok  ' if ok else 'FAIL'} {name}: {got!r}")


def text_of(blocks) -> str:
    # 慢调用（>1s）会在末尾多一个 「⏱ …」 块。它不该混进 JSON 正文，否则
    # json.loads 会报 Extra data——而且只在调用恰好慢的时候才发生，很难查。
    txt = "\n".join(b.get("text", "") for b in blocks)
    return "\n".join(ln for ln in txt.splitlines() if not ln.startswith("⏱"))


print("\n[1] numfmt：`#` 是占位符不是 0（判据存在 numfmt_oracle.json）")
check("0.########## 对 1", format_number(1.0, "0.##########"), "1.")
check("0.## 对 5", format_number(5.0, "0.##"), "5.")
check("#.## 对 0.25", format_number(0.25, "#.##"), ".25")
check("0.00 对 1", format_number(1.0, "0.00"), "1.00")
check("-0.001 按 #,##0.00", format_number(-0.001, "#,##0.00"), "0.00")

print("\n[2] 数组公式护栏：整块重写不许静默拆散")
arr = TMP / "arr.xlsx"
wb = openpyxl.Workbook()
ws = wb.active
for r in range(1, 6):
    ws[f"A{r}"] = r
    ws[f"B{r}"] = r * 2
ws["C1"] = ArrayFormula("C1:C5", "=SUM(A1:A5*B1:B5)")
ws["D1"] = "普通"
wb.save(arr)

try:
    toolset.call("xl_write", {"file": str(arr), "out": str(TMP / "arr_out.xlsx"),
                              "ops": [{"sheet": "Sheet", "range": "C1:C5",
                                       "formula": "=A1*B1"}]})
    check("不报错就写", "写成功了", "应当抛 ValueError")
except Exception as exc:
    check("拦住了", "数组公式" in str(exc), True)
    print(f"       原话：{exc}")

res = toolset.call("xl_write", {"file": str(arr), "out": str(TMP / "arr_out2.xlsx"),
                                "ops": [{"sheet": "Sheet", "range": "C1:C5",
                                         "formula": "=A1*B1",
                                         "allow_array_break": True}]})
saved = json.loads(text_of(res))
check("allow_array_break=true 放行", "output" in saved and "pivot_sources" in saved, True)
check("  C1 已经是普通公式",
      openpyxl.load_workbook(TMP / "arr_out2.xlsx")["Sheet"]["C1"].value, "=A1*B1")

print("\n[3] fmt=tsv 首行是「行号 + 列字母」")
body = text_of(toolset.call("xl_read", {"file": str(arr), "sheet": "Sheet",
                                        "region": "A1:D5", "fmt": "tsv"}))
print("       " + body.replace("\n", "\n       "))
check("首行", body.splitlines()[0], "# row\tA\tB\tC\tD")
check("行号是真实的", [ln.split("\t")[0] for ln in body.splitlines()[1:]],
      ["1", "2", "3", "4", "5"])

print("\n[4] 表头给多了要提示（不只给少了）")
hdr = TMP / "hdr.xlsx"
wb = openpyxl.Workbook()
ws = wb.active
ws["A1"] = "应收账款明细表"                      # 标题行
ws["A2"] = "客户名称"
ws["B2"] = "期末余额"
for i, v in enumerate((1200.50, 3300.00, 44.20), start=3):
    ws[f"A{i}"] = f"客户{i}"
    ws[f"B{i}"] = v
wb.save(hdr)

auto = text_of(toolset.call("xl_read", {"file": str(hdr), "sheet": "Sheet",
                                       "as": "headers"}))
print("       自动探：", [ln for ln in auto.splitlines() if "表头" in ln][:1])
over = text_of(toolset.call("xl_read", {"file": str(hdr), "sheet": "Sheet",
                                        "as": "headers", "header_rows": 5}))
warn = [ln for ln in over.splitlines() if "给多了" in ln or "已经有金额" in ln]
print("       给 5 行：", warn[:1] or "（没有提示）")
check("给了提示", bool(warn), True)

print("\n[5] pivot_extend：只撑行、不碰列")
import shutil                                              # noqa: E402

src = ROOT / "test" / "六大往来搬运" / "六大往来-2025.xlsx"
if not src.exists():
    print("  跳过：夹具不在")
else:
    work = TMP / "pivot.xlsx"
    shutil.copyfile(src, work)
    res = toolset.call("xl_write", {
        "file": str(work), "out": str(work), "pivot_extend": True,
        "ops": [{"sheet": "六大往来", "range": "A30:T30",
                 "values": [["新主体"] + [None] * 19]}]})
    d = json.loads(text_of(res))
    ext = {x["cache"]: x["to"] for x in d.get("pivot_extended") or []}
    check("扩了 4 个缓存", len(ext), 4)
    check("行到 30、列各自保留", sorted(ext.values()),
          ["A3:J30", "A3:Q30", "A3:S30", "A3:T30"])
    check("成品里指向新范围",
          sorted(s["ref"] for s in d["pivot_sources"]),
          ["A3:J30", "A3:Q30", "A3:S30", "A3:T30"])

print("\n[6] 时间格式的 0 不该让整批返回炸掉")
import datetime                                            # noqa: E402

tm = TMP / "time.xlsx"
wb = openpyxl.Workbook()
ws = wb.active
ws["A1"] = 0
ws["A1"].number_format = "hh:mm:ss"        # openpyxl 会读成 datetime.time(0,0)
ws["A2"] = "正常"
wb.save(tm)
try:
    body = text_of(toolset.call("xl_read", {"file": str(tm), "sheet": "Sheet",
                                            "region": "A1:A2", "as": "value"}))
    got = json.loads(body)["rows"]
    check("没崩，时间按显示口径", got[0][0], "00:00:00")
    check("同批的其它格还在", got[1][0], "正常")
except Exception as exc:                                   # noqa: BLE001
    check("没崩", f"抛了 {type(exc).__name__}: {exc}", "不抛异常")

print("\n[7] 表名只差一个尾随空格：要显出来并报警")
dup = TMP / "dup.xlsx"
wb = openpyxl.Workbook()
wb.active.title = "明细表"
wb.create_sheet("明细表 ")                  # 尾随空格，Excel 允许，列表里一模一样
wb.save(dup)
sheet_txt = text_of(toolset.call("xl_sheets", {"files": [str(dup)]}))
check("尾随空格被显出来了", "'明细表 '" in sheet_txt, True)
check("有重名警告", "去掉首尾空格后重名" in sheet_txt, True)

print("\n" + ("全部通过" if not fails else f"{len(fails)} 条失败："))
for f in fails:
    print("  -", f)
sys.exit(1 if fails else 0)
