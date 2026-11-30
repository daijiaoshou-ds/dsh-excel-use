# -*- coding: utf-8 -*-
"""大表基准：一张 5 万行 × 10 列的表，量清楚"看一页"到底花在哪。

只回答一个问题：大数据场景的瓶颈是 Python 这个语言，还是
「全量 load_workbook + 整本复制到临时目录」这个实现？
"""
from __future__ import annotations

import os
import time
import tracemalloc

from openpyxl import Workbook, load_workbook

ROWS = 50_000
COLS = 10
PATH = "tests/fixtures/大表_5万.xlsx"

if not os.path.exists(PATH):
    t = time.perf_counter()
    wb = Workbook(write_only=True)
    ws = wb.create_sheet("明细")
    ws.append(["单号", "客户", "科目", "数量", "单价", "金额", "税率", "税额", "日期", "备注"])
    for i in range(2, ROWS + 2):
        ws.append([f"D{i:07d}", f"客户{i % 997}", "主营业务收入", i % 50,
                   12.5, f"=D{i}*E{i}", 0.13, f"=F{i}*G{i}", "2026-11-25", "基准"])
    wb.save(PATH)
    print(f"生成 {ROWS:,} 行 x {COLS} 列：{time.perf_counter() - t:.1f}s，"
          f"{os.path.getsize(PATH) / 1e6:.1f} MB")

print(f"文件 {os.path.getsize(PATH) / 1e6:.1f} MB\n")

# 1) 复制到临时目录（每次 tool 调用 com._stage 都干这个）
t = time.perf_counter()
import shutil
shutil.copyfile(PATH, "tests/_copy.xlsx")
t_copy = time.perf_counter() - t
print(f"整本复制到临时目录      {t_copy:6.2f}s   <- 每次调用都做一次")

# 2) openpyxl 全量解析
tracemalloc.start()
t = time.perf_counter()
wb = load_workbook(PATH, data_only=False)
t_load = time.perf_counter() - t
_, peak = tracemalloc.get_traced_memory()
tracemalloc.stop()
dim = wb["明细"].dimensions
print(f"openpyxl 全量解析       {t_load:6.2f}s   峰值内存 {peak / 1e6:.0f} MB   used range={dim}")
del wb

# 3) 只为画 50 行，但要付上面全部代价
t = time.perf_counter()
wb = load_workbook(PATH, data_only=False)
t_page = time.perf_counter() - t
print(f"渲染一页(50行)的解析代价 {t_page:6.2f}s   <- 画 50 行，解析 5 万行")
del wb

os.remove("tests/_copy.xlsx")
