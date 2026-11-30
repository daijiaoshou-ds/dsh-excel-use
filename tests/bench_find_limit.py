# -*- coding: utf-8 -*-
"""xl_find 的批量上限：50 个文本查询还快不快，超了会不会挡。"""
from __future__ import annotations

import os
import pathlib
import sys
import time

ROOT = pathlib.Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "py"))

from exceluse import find                                     # noqa: E402

# 语料目录：随便一个装着若干工作簿的目录。仓库里不放真实底稿，
# 想复现实测就自己指一个过去，比如
#   EXCELUSE_CORPUS="D:/some/where/full-of-xlsx" python tests/bench_find.py
D = pathlib.Path(os.environ.get("EXCELUSE_CORPUS", "corpus"))
if not D.is_dir():
    sys.exit(f"语料目录不存在：{D}\n设 EXCELUSE_CORPUS 指向一个装了 .xlsx 的目录再跑。")
FILES = [str(p) for p in sorted(D.glob("*.xlsx"))
         if not p.name.startswith("~$") and "核对表" not in p.name]

words = ["账面余额", "期初", "期末", "合计", "调整", "重分类", "关联方", "应收账款",
         "应付账款", "预收", "增值税", "企业所得税", "印花税", "工资", "社保",
         "折旧", "摊销", "利息", "手续费", "押金", "保证金", "备用金", "往来",
         "暂估", "发票", "凭证", "科目", "明细", "审定", "未审", "外币", "汇率",
         "人民币", "原币", "借方", "贷方", "余额", "发生额", "累计", "结转",
         "计提", "冲回", "核销", "坏账", "账龄", "合并", "抵销", "内部", "交易", "库存"]

for n in (10, 25, 50):
    t0 = time.perf_counter()
    r = find.find(FILES, value=words[:n])
    dt = time.perf_counter() - t0
    total = sum(x["hit_count"] for x in r["results"])
    print(f"{n:2} 个文本查询：{dt:5.2f}s   命中合计 {total} 处")

try:
    find.find(FILES, value=words + words[:1])
except ValueError as exc:
    print("\n51 个时被挡住：", exc)
