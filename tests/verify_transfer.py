# -*- coding: utf-8 -*-
"""验证搬运闭环：3 行模板 -> 装 5 个客户，合计要跟着变、样式公式要继承。

这是"复制粘贴"这个目标的最小可验证单元：
  A（客户科目余额表）的 5 个 1122.* 明细  ->  B（应收明细底稿）的明细区
  容器不同（列名、列数、行数都不够），搬完要能核对。
"""
from __future__ import annotations

import json
import os
import pathlib
import subprocess
import sys

ROOT = pathlib.Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "py"))

from exceluse import kit                                     # noqa: E402

A = "tests/fixtures/搬运_A_科目余额表.xlsx"
B = "tests/fixtures/搬运_B_应收明细底稿.xlsx"
OUT = "tests/搬运_B_已完成.xlsx"

CUSTOMERS = [
    ("甲公司", 1200000, 300000, 100000, 1400000),
    ("乙公司", 850000, 120000, 60000, 910000),
    ("丙公司", 430000, 0, 180000, 250000),
    ("丁公司", 2600000, 900000, 0, 3500000),
    ("戊公司", 95000, 40000, 85000, 50000),
]


def main() -> None:
    book = kit.Book(B)
    ws = book.wb["应收账款明细表"]

    # 1) 明细区只有 3 行（4-6），第 7 行是合计；要在合计前插 2 行
    print("插行前 C7 =", ws["C7"].value)
    entry = book.insert_rows("应收账款明细表", at=7, count=2, template_row=6)
    print("插行:", entry["after"])
    for m in entry["moved"]:
        print(f"  引用调整 {m['cell']}: {m['before']}  ->  {m['after']}")

    # 2) 新行应该已经带上边框和坏账准备公式
    for r in (7, 8):
        print(f"  第{r}行 边框={ws.cell(row=r, column=3).border.left.style} "
              f"坏账准备={ws.cell(row=r, column=7).value}")

    # 3) 五个客户一次写进 B4:F8
    book.set_range("应收账款明细表", "B4:F8", values=[list(c) for c in CUSTOMERS],
                   number_format="#,##0.00",
                   source="科目余额表!B4:G8（1122.01-1122.05）")
    for i, _ in enumerate(CUSTOMERS, start=1):
        ws.cell(row=3 + i, column=1, value=i)

    info = book.save(OUT)
    print("保存:", info["output"], "改动", info["changes"], "条")

    # 4) 真引擎重算，再看合计对不对
    r = kit.recalc(OUT)
    print("重算:", r.get("engine"), r.get("secs"), "s")

    wb = kit.load_workbook(OUT, data_only=True)
    wsv = wb["应收账款明细表"]
    got = wsv["C9"].value
    want = sum(c[1] for c in CUSTOMERS)
    print(f"\n合计 C9 = {got}   期望 = {want}   {'OK' if got == want else '不一致'}")
    print(f"坏账准备 G9 = {wsv['G9'].value}（应为期末余额和的 5%）")
    print(f"期末余额 F9 = {wsv['F9'].value}")

    # 5) 跨表核对：B 的合计必须等于 A 里那五个客户的期初借方之和
    rpt = kit.check(OUT, [{"sheet": "应收账款明细表", "cell": "C9",
                           "equals_sum_of": {"file": A, "sheet": "科目余额表",
                                             "region": "C4:C8"}}])
    a = rpt["assertions"][0]
    print(f"\n跨表核对 C9 = {a['actual']:,.0f} vs {a['expected_from']} = {a['expected']:,.0f}"
          f"   {'OK' if a['ok'] else '不一致'}")

    # 跑完把产物清掉，只留两本夹具底稿——否则每跑一次就在 tests/fixtures 里攒三个 xlsx。
    # 删不掉不算失败：Windows 上 WPS / 云同步会抓刚生成的文件做缩略图，句柄不在我们手上。
    if (got == want) and a["ok"]:
        for name in ("搬运_B_已完成.xlsx", "搬运_B_已完成_changes.json",
                     "搬运_B_已填3行.xlsx", "搬运_B_已填3行_changes.json"):
            try:
                (pathlib.Path("tests") / name).unlink(missing_ok=True)
            except OSError:
                pass
        print("\n产物已清理（夹具 搬运_A / 搬运_B 底稿保留，可重跑）")


if __name__ == "__main__":
    main()
