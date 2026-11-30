# -*- coding: utf-8 -*-
"""按行数造一张同构的账表，用来量"表到底多大才需要换语言"。

用法：python tests/make_big.py 500000
"""
from __future__ import annotations

import os
import sys
import time

from openpyxl import Workbook

rows = int(sys.argv[1]) if len(sys.argv) > 1 else 100_000
path = f"tests/fixtures/大表_{rows // 10000}万.xlsx" if rows >= 10_000 else f"tests/fixtures/大表_{rows}.xlsx"
if os.path.exists(path):
    print(f"已存在 {path}（{os.path.getsize(path) / 1e6:.1f} MB）")
    raise SystemExit

t = time.perf_counter()
wb = Workbook(write_only=True)
ws = wb.create_sheet("明细")
ws.append(["单号", "客户", "科目", "数量", "单价", "金额", "税率", "税额", "日期", "备注"])
for i in range(2, rows + 2):
    ws.append([f"D{i:07d}", f"客户{i % 997}", "主营业务收入" if i % 3 else "其他业务收入",
               i % 50, 12.5, f"=D{i}*E{i}", 0.13, f"=F{i}*G{i}", "2026-11-25", "基准"])
wb.save(path)
print(f"{rows:,} 行 x 10 列：{time.perf_counter() - t:.1f}s，{os.path.getsize(path) / 1e6:.1f} MB -> {path}")
