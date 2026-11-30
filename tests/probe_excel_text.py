# -*- coding: utf-8 -*-
"""numfmt 的判据：真 Excel 显示成什么。

我自己的渲染器（xl_look 画图用）必须和 Excel 的 `.Text` 逐字一致——图是唯一
不可替代的通道，它算错等于证据链断了。这一条不是洁癖：实测有模型看到图上
`1.0000000000` 就判定"number_format 没写进去"，退回 General、白改两列宽，而
文件里存的格式一直是对的。

两种跑法：
    python tests/probe_excel_text.py --freeze   # 开真 Excel 采一遍，写 oracle
    python tests/probe_excel_text.py --check    # 离线比对（不走 Excel，可进 CI）

`--freeze` 需要 Windows + cscript + Excel；`--check` 什么都不需要。
"""
from __future__ import annotations

import json
import pathlib
import sys

ROOT = pathlib.Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "py"))

ORACLE = ROOT / "tests" / "numfmt_oracle.json"

# 覆盖三类：`#` 的"有就显示"、`?` 的"没有留空格"、以及 `0` 的"必须占位"。
# 用 `#.##` 这类格式的底稿很多，而这一族正是原来算错的那一族。
CASES = [
    (1.0, "0.##########"),
    (1.2345678901, "0.##########"),
    (5.0, "0.##"),
    (0.25, "#.##"),
    (1.0, "#,##0.00"),
    (1.0, "0.00"),
    (0.0, "#"),
    (0.0, "#.##"),
    (-1234.5678, "#,##0.00"),
    (1.0, "0.0?"),
    (1234567.0, "#,##0"),
    (91000.0, "#,##0.00,,"),
    (2.5, "0"),                     # 取整：Excel 远离零，Python f-string 是银行家
    (1234.5, "0"),
    (-0.001, "#,##0.00"),
    (0.30000000000000004, "0.00"),  # 浮点尾巴不该漏到图上
    (999999.999, "#,##0.00"),
    (0.123456, "0.00%"),
    (1234.0, "#,##0,"),             # 末尾逗号 = 按千缩放
    (1.0, "#,##0.0000;-0.0000;0"),  # 多节：正/负/零各一套
]

VBS = """
On Error Resume Next
Dim xl, wb, ws, r, last
Set xl = CreateObject("Excel.Application")
xl.Visible = False
xl.DisplayAlerts = False
Set wb = xl.Workbooks.Open(WScript.Arguments(0))
Set ws = wb.Worksheets(1)
last = ws.Cells(ws.Rows.Count, 1).End(-4162).Row
For r = 1 To last
  WScript.Echo r & vbTab & "[" & ws.Cells(r, 3).Text & "]"
Next
wb.Close False
xl.Quit
WScript.Echo "DONE"
"""


def _ask_excel() -> list[str]:
    import openpyxl
    from exceluse import com

    tmp = ROOT / "tests" / "_tmp_text.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    for i, (v, code) in enumerate(CASES, start=1):
        ws.cell(row=i, column=1).value = v
        ws.cell(row=i, column=2).value = code          # 仅作记录
        c = ws.cell(row=i, column=3)
        c.value = v
        c.number_format = code
    # 列宽必须够：不然 .Text 返回 ########，问出来的"真值"其实是列挤不下
    ws.column_dimensions["C"].width = 26
    wb.save(tmp)

    out = com._run_vbs(VBS, [str(com._stage(tmp))])
    got = [ln.split("\t")[1].strip()[1:-1]
           for ln in out.strip().splitlines() if "\t" in ln]
    if len(got) != len(CASES):
        raise SystemExit(f"Excel 只回了 {len(got)} 行，要 {len(CASES)} 行")
    return got


def main() -> int:
    from exceluse.numfmt import format_number

    if "--check" in sys.argv:
        oracle = json.loads(ORACLE.read_text(encoding="utf-8"))
    else:
        oracle = [""] * len(CASES) if "--freeze" not in sys.argv else _ask_excel()
        if "--freeze" in sys.argv:
            ORACLE.write_text(json.dumps(oracle, ensure_ascii=False, indent=1),
                              encoding="utf-8")
            print(f"已写 {ORACLE}（{len(oracle)} 条）\n")

    print(f"{'值':>14}  {'格式码':<18} {'Excel .Text':<18} {'我的渲染':<18} 判定")
    print("-" * 88)
    bad = 0
    for (v, code), want in zip(CASES, oracle):
        mine = format_number(v, code)
        ok = want == mine
        bad += not ok
        print(f"{v:>14}  {code:<18} {want!r:<18} {mine!r:<18} {'✓' if ok else '✗'}")
    print("-" * 88)
    print(f"一致 {len(CASES) - bad}/{len(CASES)}")
    return 1 if bad else 0


if __name__ == "__main__":
    raise SystemExit(main())
