# -*- coding: utf-8 -*-
"""xl_read(as="headers")：把宽底稿的表头摊成一条列一行。

顺带守住 profile 的一个老 bug：不给 region 时行列对调，946×61 的表会被当成
61×946 去扫，读出来的「列形态」整片是错的、而且不报错。

  python tests/verify_headers.py
"""
from __future__ import annotations

import pathlib
import shutil
import sys

ROOT = pathlib.Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "py"))

from openpyxl import Workbook  # noqa: E402

from exceluse import profile, toolset  # noqa: E402

TMP = ROOT / "tests" / "_tmp_hdr"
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
    ws["A1"] = "序号"
    ws["B1"] = "期初数"
    ws["C1"] = "期初数"
    ws["B2"] = "本币"
    ws["C2"] = "外币"
    ws["B3"] = "元"
    ws["C3"] = "元"
    for i in range(4, 9):
        ws[f"A{i}"] = i - 3
        ws[f"B{i}"] = 100.5 * (i - 3)
        ws[f"C{i}"] = 0
    ws["D1"] = "备注"                       # 整列空
    wb.save(path)


def main() -> int:
    shutil.rmtree(TMP, ignore_errors=True)
    TMP.mkdir(parents=True)
    src = TMP / "h.xlsx"
    build(src)

    print("\n[1] headers（三层表头）")
    r = profile.headers(str(src), "明细", region="A1:D8", header_rows=3)
    cols = {c["col"]: c for c in r["cols"]}
    ok(r["cols_n"] == 4, "列数 4", r["cols_n"])
    ok(r["header_rows"] == 3, "表头 3 行", r["header_rows"])
    ok(r["data_from"] == 4, "数据从第 4 行", r["data_from"])
    ok(cols["A"]["path"] == "序号", "单层表头", cols["A"]["path"])
    ok(cols["B"]["path"] == "期初数 / 本币 / 元", "三层路径按行拼", cols["B"]["path"])
    ok(cols["C"]["path"] == "期初数 / 外币 / 元", "同组不同子列分得开", cols["C"]["path"])
    ok(cols["B"]["kind"] == "num", "数字列判成数字", cols["B"]["kind"])
    ok(cols["D"]["kind"] == "empty", "整列为空判成空列", cols["D"]["kind"])
    ok(cols["B"]["non_empty"] == 5 and cols["B"]["total"] == 5, "非空/总",
       f"{cols['B']['non_empty']}/{cols['B']['total']}")
    ok(cols["A"]["samples"] == ["1", "2"], "样本取前两个非空", cols["A"]["samples"])

    print("\n[2] _fmt_headers 的输出形状")
    text = toolset._fmt_headers(r)
    ok(text.splitlines()[0].startswith("表头 h.xlsx · 明细!A1:D8"), "抬头带表名与区域",
       text.splitlines()[0][:50])
    ok("表头路径" in text and "样本" in text, "有表头列")
    ok(len(text.splitlines()) == 7, "抬头 1 + 依据 1 + 列名 1 + 4 列 = 7 行",
       len(text.splitlines()))
    ok("表头判定依据" in text, "抬头带判定依据（A4 要的可核验）")

    print("\n[3] profile 不给 region 时不能行列对调（老 bug）")
    p = profile.profile(str(src), "明细")
    ok(p["region"] == "A1:D8", "区域是 A1:D8", p["region"])
    ok(len(p["cols"]) == 4, "列数 4（原来会报成 8）", len(p["cols"]))
    ok(p["rows"] == 8, "行数 8", p["rows"])

    print("\n[4] 表头跨度：自动探测 与 给少了要提示")
    auto = profile.headers(str(src), "明细", region="A1:D8")
    ok(auto["header_rows"] == 3, "自动探测出 3 行表头", auto["header_rows"])
    ok(auto["data_from"] == 4, "数据从第 4 行", auto["data_from"])
    ok(auto["data_rows"] == 5, "真实数据行数 5（不是采样行数）", auto["data_rows"])
    short = profile.headers(str(src), "明细", region="A1:D8", header_rows=1)
    ok(short["header_rows"] == 1, "调用方给 1 就按 1 算", short["header_rows"])
    ok(bool(short.get("warning")), "给少了要给出 warning", short.get("warning"))
    ok(toolset._fmt_headers(short).startswith("⚠"), "warning 印在抬头最上面")

    print("\n[5] 数组公式在 as=both 里要看得见")
    from openpyxl import Workbook as _WB
    from openpyxl.worksheet.formula import ArrayFormula as _AF
    from exceluse import kit
    p2 = TMP / "cse.xlsx"
    wb = _WB()
    ws = wb.active
    ws.title = "t"
    ws["S4"] = _AF("S4", "=IF(L1>0,SUMPRODUCT($M$1,$L$1)-L1,0)")
    wb.save(p2)
    cell = kit.read_region(str(p2), "t", "S4", "both")["rows"][0][0]
    ok(cell.get("t") == "array", "类型标成 array", cell.get("t"))
    ok(str(cell.get("f") or "").startswith("=IF("), "公式原文看得见", cell.get("f"))
    ok(cell.get("ref") == "S4", "带 ref", cell.get("ref"))

    print("\n[6] 纯文本表：自动探测必须认怂，不能把整张表当表头")
    p4 = TMP / "text.xlsx"
    wb = _WB()
    ws = wb.active
    ws.title = "t"
    for r in range(1, 21):
        ws[f"A{r}"] = f"名称{r}"
        ws[f"B{r}"] = "是" if r % 2 else "否"
    wb.save(p4)
    blind = profile.headers(str(p4), "t")
    ok(blind["header_rows"] == 1, "退回 1 行，而不是把 20 行都当表头",
       blind["header_rows"])
    ok("不可信" in (blind.get("warning") or ""), "明确说探测不可信",
       blind.get("warning"))

    print("\n[7] 布局扰动样本（与业务无关）")
    import datetime as _dt

    def c_date(ws):                      # 标题块里写一个真日期
        ws["A1"] = "某公司余额明细表"
        ws["B2"] = _dt.datetime(2025, 12, 31)
        for c, v in zip("ABC", ("客户", "账龄", "金额")):
            ws[f"{c}3"] = v
        for i, r in enumerate(range(4, 7)):
            ws[f"A{r}"] = f"客户{i + 1}"
            ws[f"B{r}"] = "1年以内"
            ws[f"C{r}"] = 100 * (i + 1)

    def c_page(ws):                      # 标题块里一个孤立数字（页次 3）
        ws["A1"] = "某公司余额明细表"
        ws["B2"] = 3
        for c, v in zip("ABC", ("客户", "账龄", "金额")):
            ws[f"{c}3"] = v
        for i, r in enumerate(range(4, 7)):
            ws[f"A{r}"] = f"客户{i + 1}"
            ws[f"B{r}"] = "1年以内"
            ws[f"C{r}"] = 100 * (i + 1)

    def c_words(ws):                     # 表头里夹数字文本
        ws["A1"] = "客户"
        ws["B1"] = "1年以内"
        ws["C1"] = "2025年度"
        for i, r in enumerate(range(2, 5)):
            ws[f"A{r}"] = f"客户{i + 1}"
            ws[f"B{r}"] = 10 * (i + 1)
            ws[f"C{r}"] = 20 * (i + 1)

    def c_one(ws):                       # 只有一行数据
        ws["A1"], ws["B1"] = "客户", "金额"
        ws["A2"], ws["B2"] = "客户1", 500

    for label, fn, want_h, want_d in (
            ("日期写在标题块", c_date, 3, 4),
            ("标题块孤立数字", c_page, 3, 4),
            ("表头夹数字文本", c_words, 1, 2),
            ("只有一行数据", c_one, 1, 2)):
        wb = _WB()
        ws = wb.active
        ws.title = "t"
        fn(ws)
        path = TMP / f"layout_{want_h}_{want_d}.xlsx"
        wb.save(path)
        r = profile.headers(str(path), "t")
        ok(r["header_rows"] == want_h, f"{label}：表头 {want_h} 行",
           r["header_rows"])
        ok(r["data_from"] == want_d, f"{label}：数据从第 {want_d} 行",
           r["data_from"])

    # 日期那一格不能被拼进列路径（A4 复现的是 B2 的 46022 混进路径）
    r = profile.headers(str(TMP / "layout_3_4.xlsx"), "t")
    paths = {c["col"]: c.get("path") for c in r["cols"]}
    ok("46022" not in str(paths), "日期序列号没进列路径", paths)

    print(f"\n{'=' * 46}\n通过 {pass_n}，失败 {fail_n}")
    shutil.rmtree(TMP, ignore_errors=True)
    return 0 if fail_n == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
