# -*- coding: utf-8 -*-
"""xl_write 的 add_sheet / delete 两个新操作。

测的是"公式文本跟着行数走"这件事——openpyxl 的 insert_rows / delete_rows
都只挪格子不动公式文本，插行少算、删行多算，两个方向都不报错。
所以这里用手指头数得清的格子来断言：

  B1 =SUM(B4:B9)   删 4~5 行后必须是 =SUM(B4:B7)，不是 =SUM(B4:B9)
  C10 =B9*2        删完上移一行到 C8，引用必须跟着变成 =B7*2
  C2  =B5          引用整段落在被删行里 → 改不动，原样留着并点名
  汇总!A1 =明细!B9 跨表引用不动（另一个容器的行号），但要在报告里出现

  python tests/verify_write_ops.py
"""
from __future__ import annotations

import json
import pathlib
import shutil
import sys

ROOT = pathlib.Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "py"))

from openpyxl import Workbook, load_workbook  # noqa: E402
from openpyxl.worksheet.formula import ArrayFormula  # noqa: E402

from exceluse import kit, toolset  # noqa: E402

TMP = ROOT / "tests" / "_tmp_ops"
pass_n = fail_n = 0


def ok(cond, label, detail=""):
    global pass_n, fail_n
    if cond:
        pass_n += 1
        print(f"  ok   {label}")
    else:
        fail_n += 1
        print(f"  FAIL {label}   {detail}")


def build(path: pathlib.Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "明细"
    ws["A1"] = "合计"
    ws["B1"] = "=SUM(B4:B9)"
    ws["A3"] = "表头"
    for i, r in enumerate(range(4, 10), start=1):
        ws[f"A{r}"] = f"客户{i}"
        ws[f"B{r}"] = i * 10
    ws["C10"] = "=B9*2"          # 在被删块下方，要跟着上移并改引用
    ws["C2"] = "=B5"             # 单格引用，整段落在被删行里
    ws2 = wb.create_sheet("汇总")
    ws2["A1"] = "=明细!B9"       # 跨表，不动
    wb.save(path)


def main() -> int:
    if TMP.exists():
        shutil.rmtree(TMP)
    TMP.mkdir(parents=True)

    # ---------------------------------------------------------------- add_sheet
    print("\n[1] add_sheet")
    src = TMP / "a.xlsx"
    build(src)
    book = kit.Book(str(src))
    book.add_sheet("搬运说明")
    ok("搬运说明" in book.wb.sheetnames, "新表出现在工作簿里")
    ok(book.wb.sheetnames[-1] == "搬运说明", "追加在最后")
    ok(book.log[-1]["kind"] == "add_sheet", "改动记录有条目")
    try:
        book.add_sheet("搬运说明")
        ok(False, "同名再建应报错")
    except ValueError as e:
        ok("已存在" in str(e), "同名再建报错", str(e))

    # ---------------------------------------------------------------- delete
    print("\n[2] delete_rows：公式引用收回")
    src = TMP / "b.xlsx"
    build(src)
    book = kit.Book(str(src))
    entry = book.delete_rows("明细", 4, 2)
    ws = book.wb["明细"]

    ok(ws["B1"].value == "=SUM(B4:B7)", "合计区间 9→7", ws["B1"].value)
    ok(ws["A4"].value == "客户3", "第 4 行现在是原第 6 行", ws["A4"].value)
    ok(ws["C8"].value == "=B7*2", "下方公式上移两行并改引用", ws["C8"].value)
    ok(ws["C2"].value == "=B5", "落在被删行的单格引用原样保留", ws["C2"].value)
    ok(any(w["cell"] == "C2" for w in entry["unresolvable"]),
       "改不动的引用被点名", json.dumps(entry["unresolvable"], ensure_ascii=False))
    ok(ws["A1"].value == "合计", "第 1 行未被误伤", ws["A1"].value)
    ok(book.wb["汇总"]["A1"].value == "=明细!B9",
       "跨表引用不动（另一个容器的行号）", book.wb["汇总"]["A1"].value)
    print(f"  ..   跨表引用报告 {len(entry['cross_sheet_stale'])} 处："
          f"{json.dumps(entry['cross_sheet_stale'], ensure_ascii=False)}")

    # 越界要报错，不能静默少删
    try:
        book.delete_rows("明细", 100, 2)
        ok(False, "删到表尾之外应报错")
    except ValueError as e:
        ok("只到第" in str(e), "删到表尾之外报错", str(e))

    # ---------------------------------------------------------------- insert 未被带坏
    print("\n[3] insert 仍照旧撑开")
    src = TMP / "c.xlsx"
    build(src)
    book = kit.Book(str(src))
    # 在明细区**末行之后**插两行：合计的"紧贴上方"规则该把它从 B4:B9 撑到 B4:B11。
    # 插在区间起点上方则是另一码事——整段下移（Excel 本身也这么做），不在这里断言。
    book.insert_rows("明细", 10, 2)
    ok(book.wb["明细"]["B1"].value == "=SUM(B4:B11)",
       "紧贴上方插行，合计撑开", book.wb["明细"]["B1"].value)

    # ---------------------------------------------------------------- toolset 端到端
    print("\n[4] 走 xl_write 的 ops 分发（add_sheet + delete + range）")
    src = TMP / "d.xlsx"
    build(src)
    args = {
        "file": str(src), "out": str(TMP / "d_out.xlsx"),
        "ops": [
            {"sheet": "明细", "delete": {"at": 4, "count": 2}},
            {"sheet": "搬运说明", "add_sheet": {}},
            {"sheet": "搬运说明", "range": "A1:B2",
             "values": [["行数", 4], ["口径", "本次搬运"]]},
            {"sheet": "明细", "range": "A4", "value": "改过的名"},
        ],
    }
    toolset._write(args)
    out = load_workbook(TMP / "d_out.xlsx")
    ok("搬运说明" in out.sheetnames, "输出里有新表")
    ok(out["搬运说明"]["A1"].value == "行数", "新表写进去了，A1", out["搬运说明"]["A1"].value)
    ok(out["搬运说明"]["B1"].value == 4, "新表数字是数字", out["搬运说明"]["B1"].value)
    ok(out["明细"]["B1"].value == "=SUM(B4:B7)", "删行后合计收回", out["明细"]["B1"].value)
    ok(out["明细"]["A4"].value == "改过的名", "删完接着写同一张表", out["明细"]["A4"].value)
    ok("_改动记录" in out.sheetnames, "改动记录表还在")

    # ---------------------------------------------------------------- 数组公式
    print("\n[5] insert 克隆数组公式（CSE）")
    src = TMP / "e.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "明细"
    ws["B1"] = "=SUM(B4:B9)"
    for r in range(4, 10):
        ws[f"B{r}"] = r * 10
        ws[f"S{r}"] = ArrayFormula(f"S{r}", f"=IF(B{r}>0,B{r}*2,0)")
    wb.save(src)
    book = kit.Book(str(src))
    book.insert_rows("明细", 5, 3, template_row=4)
    ws = book.wb["明细"]
    ok(all(ws[f"S{r}"].value is not None for r in range(5, 8)),
       "新行拿到数组公式", [type(ws[f"S{r}"].value).__name__ for r in range(5, 8)])
    ok(getattr(ws["S5"].value, "text", "") == "=IF(B5>0,B5*2,0)",
       "公式按行平移", getattr(ws["S5"].value, "text", None))
    ok(getattr(ws["S5"].value, "ref", "") == "S5",
       "新公式的 ref 指向自己那格", getattr(ws["S5"].value, "ref", None))
    ok(getattr(ws["S8"].value, "ref", "") == "S8",
       "原有的数组公式下移后 ref 跟着走", getattr(ws["S8"].value, "ref", None))

    # ---------------------------------------------------------------- 改动记录累加
    print("\n[6] _改动记录 累加（不是每次覆盖）+ 原地写")
    src = TMP / "f.xlsx"
    build(src)
    b1 = kit.Book(str(src))
    b1.set("明细", "A1", "第一次")
    b1.save(str(src))                     # 原地写
    b2 = kit.Book(str(src))
    b2.set("明细", "C1", "第二次")
    b2.save(str(src))
    wb = load_workbook(src)
    n = wb["_改动记录"].max_row - 1 if "_改动记录" in wb.sheetnames else 0
    ok(n == 2, "两次写入的记录都在", f"{n} 行")
    ok(wb["明细"]["A1"].value == "第一次" and wb["明细"]["C1"].value == "第二次",
       "原地写两次都落住了")

    # ---------------------------------------------------------------- 样式三件
    print("\n[7] fill / wrap / row_height")
    src = TMP / "g.xlsx"
    build(src)
    toolset._write({"file": str(src), "out": str(TMP / "g_out.xlsx"), "ops": [
        {"sheet": "明细", "range": "A1:B1", "values": [["标题", "很长很长的一句话"]],
         "fill": "FFFF00", "wrap": True, "row_height": 42}]})
    ws = load_workbook(TMP / "g_out.xlsx")["明细"]
    ok(ws["A1"].fill.fgColor.rgb.endswith("FFFF00"), "底色写进去了", ws["A1"].fill.fgColor.rgb)
    ok(ws["B1"].alignment.wrap_text is True, "自动换行打开")
    ok(ws.row_dimensions[1].height == 42, "行高 42", ws.row_dimensions[1].height)

    # ---------------------------------------------------------------- _来源
    print("\n[8] _来源 只在真的给了 source 时出现")
    src = TMP / "i1.xlsx"
    build(src)
    toolset._write({"file": str(src), "out": str(TMP / "i1_out.xlsx"),
                    "ops": [{"sheet": "明细", "cell": "A2", "value": "x"}]})
    ok("_来源" not in load_workbook(TMP / "i1_out.xlsx").sheetnames, "没给 source 就不建")
    src = TMP / "i2.xlsx"
    build(src)
    toolset._write({"file": str(src), "out": str(TMP / "i2_out.xlsx"),
                    "ops": [{"sheet": "明细", "cell": "A2", "value": "x",
                             "source": "源!B4"}]})
    ok("_来源" in load_workbook(TMP / "i2_out.xlsx").sheetnames, "给了 source 才建")

    print(f"\n{'=' * 46}\n通过 {pass_n}，失败 {fail_n}")
    return 0 if fail_n == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
