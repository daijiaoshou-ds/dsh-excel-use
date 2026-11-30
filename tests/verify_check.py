# -*- coding: utf-8 -*-
"""xl_check 的区域聚合断言，以及 width_overflow 的依据字段。

第三轮那条"检测器说 0 个、图里满屏 ###"没法对账，因为返回里只有结论没有依据。
现在 count=0 时也带着 col_widths / max_need，于是"J 列宽 8.66、最宽数字要 12.6"
这种矛盾一眼能看出来，或者"J 列已经是 18，本来就不该溢出"能自证。

  python tests/verify_check.py
"""
from __future__ import annotations

import pathlib
import shutil
import sys

ROOT = pathlib.Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "py"))

from openpyxl import Workbook  # noqa: E402

from exceluse import kit  # noqa: E402

TMP = ROOT / "tests" / "_tmp_check"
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
    ws.title = "t"
    ws["A1"] = "名目"
    ws["B1"] = "金额"
    for r in range(2, 7):
        ws[f"A{r}"] = f"项{r}"
        ws[f"B{r}"] = r * 10
    wb.save(path)


def main() -> int:
    shutil.rmtree(TMP, ignore_errors=True)
    TMP.mkdir(parents=True)
    src = TMP / "c.xlsx"
    build(src)

    print("\n[1] 区域聚合断言")
    rep = kit.check(str(src), expect=[
        {"cell": "B2:B6", "equals": 200},
        {"cell": "B2:B6", "agg": "count", "equals": 5},
        {"cell": "B2:B6", "agg": "avg", "equals": 40},
        {"cell": "B2:B6", "agg": "max", "equals": 60},
        {"cell": "B2", "equals": 20},
    ], sheet="t")
    ok(rep["ok"] is True, "五项全过", rep["assertions"])
    a = {i: x for i, x in enumerate(rep["assertions"])}
    ok(a[0]["agg"] == "sum" and a[0]["cells"] == 5, "区域求和（默认 agg=sum）",
       a[0])
    ok(a[1]["actual"] == 5, "count", a[1]["actual"])
    ok(abs(a[2]["actual"] - 40) < 1e-9, "avg", a[2]["actual"])
    ok(a[3]["actual"] == 60, "max", a[3]["actual"])

    print("\n[2] 聚合断言失败要报 ok=False，并给出实际值")
    bad = kit.check(str(src), expect=[{"cell": "B2:B6", "equals": 999}], sheet="t")
    ok(bad["ok"] is False, "对不上就是 False")
    ok(bad["assertions"][0]["actual"] == 200, "实际值给出来了",
       bad["assertions"][0].get("actual"))

    print("\n[3] equals_sum_of 也能指向区域")
    rep2 = kit.check(str(src), expect=[
        {"cell": "B2:B6", "equals_sum_of": {"file": str(src), "sheet": "t",
                                            "region": "B2:B6"}}], sheet="t")
    ok(rep2["ok"] is True, "区域自比相等")

    print("\n[4] width_overflow 带依据（count=0 时也要有）")
    w = (kit.check(str(src), sheet="t", region="A1:B6").get("width_overflow") or {})
    ok(w.get("scanned") == 12, "scanned = 6 行 × 2 列", w.get("scanned"))
    ok("col_widths" in w and "max_need" in w, "带列宽与最宽数字",
       list(w.keys()))
    ok(w.get("count") == 0, "这几列装得下", w.get("count"))

    print("\n[5] 窄列 + General 长小数要报出来，且依据自洽")
    p2 = TMP / "w.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "t"
    ws.column_dimensions["A"].width = 8.43
    ws["A1"] = 0.000267610889
    ws["A2"] = 7.0288
    wb.save(p2)
    w2 = kit.check(str(p2), sheet="t", region="A1:A2")["width_overflow"]
    ok(w2["count"] == 1, "只报长小数那一格", w2["count"])
    ok(w2["col_widths"]["A"] == 8.43, "报出的列宽就是实际列宽", w2["col_widths"])
    ok(w2["max_need"]["A"] > w2["col_widths"]["A"], "最宽需求确实超过列宽",
       (w2["max_need"], w2["col_widths"]))

    print(f"\n{'=' * 46}\n通过 {pass_n}，失败 {fail_n}")
    shutil.rmtree(TMP, ignore_errors=True)
    return 0 if fail_n == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
