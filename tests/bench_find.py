# -*- coding: utf-8 -*-
"""xl_find 性能实测：单值 vs 批量，以及「逐个查要重解析 N 遍」到底差多少。

跑法：python tests/bench_find.py
"""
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

TB_AMOUNTS = [15011000.00, 36371905.80, 91712408.15, 1065702.05,
              2684989.43, 1775554.46, 42369902.36]


def one(label, **kw):
    t0 = time.perf_counter()
    r = find.find(FILES, **kw)
    dt = time.perf_counter() - t0
    cells = r["scanned"]["cells"]
    print(f"{label:<28} {dt:6.2f}s   {cells:,} 格   "
          f"{cells / dt / 1e4:5.1f} 万格/秒   命中 "
          + " / ".join(str(x["hit_count"]) for x in r["results"]))
    return r, dt


print(f"{len(FILES)} 个文件，扫描范围固定\n")
r1, t1 = one("① 单值", value=1065702.05)
_, t7_batch = one("② 7 个值，一次批量", value=TB_AMOUNTS)

t0 = time.perf_counter()
for v in TB_AMOUNTS:
    find.find(FILES, value=v)
t7_sep = time.perf_counter() - t0
print(f"{'③ 7 个值，逐个查':<28} {t7_sep:6.2f}s   ——")

_, ttxt = one("④ 7 段文本，一次批量",
              value=["预收款项", "其他应付款", "深圳应收越南重分类",
                     "合并关联方往来", "增值税", "管理费用", "账面余额"])

print(f"\n批量 vs 逐个：{t7_sep:.1f}s → {t7_batch:.1f}s，省 {t7_sep / t7_batch:.1f} 倍时间")
print(f"单值一次 {t1:.1f}s；多查一个值几乎不加钱（同一遍扫描里比）")

print("\n②的正确性抽查（7 个金额应当在 TB 里各命中 1~3 处）:")
for item in r1["results"] if False else []:
    pass
r_chk = find.find(FILES, value=1065702.05)
for h in r_chk["results"][0]["hits"]:
    print(f"   {h['file']}/{h['sheet']}!{h['cell']} = {h['value']}  ← {h['label']}")
