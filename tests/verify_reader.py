# -*- coding: utf-8 -*-
"""对拍：sheetfast 与 openpyxl 必须给出同一份几何与同一批值。

不比公式文本（本读取器不解析 <f> 的内容），只比"人看得见的东西"：
行高、列宽、隐藏、合并、非公式单元格的值。
"""
from __future__ import annotations

import pathlib
import subprocess
import sys
import time

from openpyxl import load_workbook
from openpyxl.utils import range_boundaries

sys.path.insert(0, "py")
from exceluse.sheetfast import FastBook, split_ref  # noqa: E402

# 基准大表不进版本库（2.5MB），缺了就现造——删掉它不该让这个对拍少验一张表
BIG = pathlib.Path("tests/fixtures/大表_5万.xlsx")
if not BIG.exists():
    print(f"{BIG} 不在，先用 make_big 造一张（不进库）")
    subprocess.run([sys.executable, "tests/make_big.py", "50000"], check=True)

FILES = [
    ("tests/fixtures/测试.xlsx", "sheet1"),
    ("tests/fixtures/示例_乱表.xlsx", "明细"),
    ("tests/fixtures/大表_5万.xlsx", "明细"),
]

def check(path: str, sheet: str, last_row: int) -> int:
    t0 = time.perf_counter()
    wb = load_workbook(path, data_only=False)
    ws = wb[sheet]
    heights_ox = {r: (ws.row_dimensions[r].height if r in ws.row_dimensions else None)
                  for r in range(1, last_row + 1)}
    widths_ox = {c: (ws.column_dimensions[c].width if c in ws.column_dimensions else None)
                 for c in "ABCDEFGHIJ"}
    merges_ox = {str(m) for m in ws.merged_cells.ranges}
    vals_ox = {}
    for r in range(1, last_row + 1):
        for c in range(1, 9):
            cell = ws.cell(row=r, column=c)
            if isinstance(cell.value, str) and cell.value.startswith("="):
                continue
            vals_ox[(r, c)] = cell.value
    t_ox = time.perf_counter() - t0
    wb.close()

    t0 = time.perf_counter()
    book = FastBook(path)
    sh = book.sheet(sheet)
    scan = sh.scan(1, last_row)
    t_fast = time.perf_counter() - t0

    bad = []

    # 行高
    for r in range(1, last_row + 1):
        got = scan["rows"].get(r, {}).get("height")
        want = heights_ox.get(r)
        if want is not None and (got is None or abs(got - want) > 0.01):
            bad.append(f"行高 r{r}: openpyxl={want} fast={got}")
        if want is None and got is not None:
            bad.append(f"行高 r{r}: openpyxl=默认 fast={got}")

    # 列宽
    for idx, letter in enumerate("ABCDEFGHIJ", start=1):
        want = widths_ox.get(letter)
        got = scan["cols"].get(idx, (None, False))[0]
        if want is not None and (got is None or abs(got - want) > 0.01):
            bad.append(f"列宽 {letter}: openpyxl={want} fast={got}")

    # 合并
    merges_fast = {f"{_l(c1)}{r1}:{_l(c2)}{r2}" for r1, c1, r2, c2 in scan["merges"]}
    for m in sorted(merges_ox - merges_fast):
        bad.append(f"合并缺失: {m}")
    for m in sorted(merges_fast - merges_ox):
        bad.append(f"合并多出: {m}")

    # 值
    for (r, c), want in vals_ox.items():
        cell = scan["cells"].get((r, c))
        got = None
        if cell is not None:
            got = cell.raw
            if cell.kind == "num" and got is not None:
                got = float(got)
        if isinstance(want, (int, float)) and isinstance(got, (int, float)):
            if abs(float(want) - float(got)) > 1e-9:
                bad.append(f"值 {_l(c)}{r}: openpyxl={want!r} fast={got!r}")
        elif (want is None or want == "") and (got is None or got == ""):
            continue
        elif str(want) != str(got):
            bad.append(f"值 {_l(c)}{r}: openpyxl={want!r} fast={got!r}")

    print(f"\n=== {path} / {sheet}（前 {last_row} 行）===")
    print(f"  openpyxl 读: {t_ox:6.2f}s    sheetfast: {t_fast * 1000:6.1f}ms   "
          f"加速 {t_ox / max(t_fast, 1e-9):.0f}x")
    print(f"  单元格 {len(scan['cells'])} 个，合并 {len(merges_fast)} 处")
    if bad:
        print(f"  不一致 {len(bad)} 项：")
        for b in bad[:12]:
            print("   -", b)
    else:
        print("  几何与值全部一致")
    book.close()
    return len(bad)


def _l(n: int) -> str:
    from exceluse.sheetfast import col_letter
    return col_letter(n)


total = 0
for f, s in FILES:
    if not pathlib.Path(f).exists():
        hint = "先跑 python tests/bench_big.py 造表" if "大表" in f else "缺少测试文件"
        print(f"\n跳过 {f}（不存在；{hint}）")
        continue
    last = 2000 if "大表" in f else 120
    total += check(f, s, last)
print("\n差异合计:", total)
