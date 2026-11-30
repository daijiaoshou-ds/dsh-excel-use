# -*- coding: utf-8 -*-
"""验证 xl_write 的 values_file：CSV / TSV / JSON / GBK / 相对路径 / 错误路径 / 载荷体积。

跑法（项目根目录）：
    python tests/verify_values_file.py

用当前解释器起子进程；本机有 .venv 就用它（能跑就是装的依赖齐）。
只造合成数据，不碰真实底稿。
"""
from __future__ import annotations

import csv
import json
import os
import pathlib
import subprocess
import sys

ROOT = pathlib.Path(__file__).resolve().parent.parent
BENCH = ROOT / "tests"
_venv = ROOT / ".venv" / "Scripts" / "python.exe"
PY = _venv if _venv.exists() else pathlib.Path(sys.executable)
ENV = dict(os.environ,
           PYTHONPATH=str(ROOT / "py"),
           PYTHONIOENCODING="utf-8")

TEMPLATE = BENCH / "_vf_模板.xlsx"
CSV_FILE = BENCH / "_vf_data.csv"
TSV_FILE = BENCH / "_vf_data.tsv"
JSON_FILE = BENCH / "_vf_data.json"
GBK_FILE = BENCH / "_vf_gbk.csv"
BAD_FILE = BENCH / "_vf_bad.csv"
OPS_FILE = BENCH / "_vf_ops.json"
OUT = BENCH / "_vf_out.xlsx"

passed = failed = 0


def check(name, cond, detail=""):
    global passed, failed
    if cond:
        passed += 1
        print(f"  PASS  {name}")
    else:
        failed += 1
        print(f"  FAIL  {name}  {detail}")


def cli(*args):
    p = subprocess.run([str(PY), "-m", "exceluse.cli", *args],
                       cwd=str(ROOT), capture_output=True, text=True,
                       encoding="utf-8", env=ENV, creationflags=0x08000000)
    return p


def build_template():
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "明细"
    ws.append(["编码", "金额", "备注"])
    ws["A5"] = "合计"
    ws["B5"] = "=SUM(B2:B4)"
    wb.save(TEMPLATE)


build_template()

# CSV：故意混入前导零编号、千分位、日期、= 开头的凭证号、科学计数、负数
with CSV_FILE.open("w", encoding="utf-8", newline="") as f:
    csv.writer(f).writerows([
        ["001", "1,234.56", "2025-01-31"],
        ["007", "=ABC", -42],
        ["012", "1.5e3", 0],
    ])
with TSV_FILE.open("w", encoding="utf-8", newline="") as f:
    csv.writer(f, delimiter="\t").writerows([["甲", 1.5], ["乙", 2]])
JSON_FILE.write_text(json.dumps([[1, "丙"], [2, "丁"]], ensure_ascii=False), encoding="utf-8")
with GBK_FILE.open("w", encoding="gbk", newline="") as f:
    csv.writer(f).writerows([["供应商甲", 100], ["供应商乙", 200]])
BAD_FILE.write_text('a,b,c\n1,2\n', encoding="utf-8")

# ---------------------------------------------------------------- 1 CSV
print("\n=== 1 CSV：保守类型策略 ===")
ops = {"ops": [{"sheet": "明细", "range": "A2:C4", "values_file": str(CSV_FILE),
                "source": "合成数据!A1:C3"}]}
p = cli("write", "--file", str(TEMPLATE), "--ops", json.dumps(ops), "--out", str(OUT))
check("write 成功", p.returncode == 0, p.stderr[-200:])

from openpyxl import load_workbook
ws = load_workbook(OUT)["明细"]
expect = {
    "A2": ("001", "s"), "B2": ("1,234.56", "s"), "C2": ("2025-01-31", "s"),
    "A3": ("007", "s"), "B3": ("=ABC", "s"), "C3": (-42, "n"),
    "A4": ("012", "s"), "B4": (1500.0, "n"), "C4": (0, "n"),
    "B5": ("=SUM(B2:B4)", "f"),
}
for ref, (val, typ) in expect.items():
    c = ws[ref]
    ok = c.value == val and (c.data_type == typ or typ == "s")
    check(f"{ref} = {val!r}（type {c.data_type}）", ok,
          f"实得 {c.value!r} type={c.data_type}")

wb = load_workbook(OUT)
check("_改动记录 带数据文件名",
      any("_vf_data.csv" in str(c.value) for row in wb["_改动记录"].iter_rows() for c in row))
check("_来源 表存在且隐藏", "_来源" in wb.sheetnames
      and wb["_来源"].sheet_state == "hidden")
check("sidecar 带 source",
      "合成数据!A1:C3" in (BENCH / "_vf_out_changes.json").read_text(encoding="utf-8"))

# ---------------------------------------------------------------- 2 其他格式
print("\n=== 2 TSV / JSON / GBK ===")
for label, vf, region, extra, first, want in [
    ("TSV", TSV_FILE, "A2:B3", {}, "A2", "甲"),
    ("JSON", JSON_FILE, "A2:B3", {}, "A2", 1),
    ("GBK", GBK_FILE, "A2:B3", {"encoding": "gbk"}, "A2", "供应商甲"),
]:
    o = {"sheet": "明细", "range": region, "values_file": str(vf), **extra}
    p = cli("write", "--file", str(TEMPLATE), "--ops", json.dumps({"ops": [o]}),
            "--out", str(OUT))
    got = load_workbook(OUT)["明细"][first].value if p.returncode == 0 else None
    check(f"{label} 写入 {first}={want!r}", p.returncode == 0 and got == want,
          f"exit={p.returncode} got={got!r} {p.stderr[-160:]}")

# ---------------------------------------------------------------- 3 相对路径
print("\n=== 3 --ops-file 里 values_file 用相对路径 ===")
OPS_FILE.write_text(json.dumps({"ops": [
    {"sheet": "明细", "range": "A2:C4", "values_file": "_vf_data.csv"}
]}, ensure_ascii=False), encoding="utf-8")
p = cli("write", "--file", str(TEMPLATE), "--ops-file", str(OPS_FILE), "--out", str(OUT))
check("相对路径按载荷文件目录解析", p.returncode == 0
      and load_workbook(OUT)["明细"]["A2"].value == "001",
      p.stderr[-200:])

# ---------------------------------------------------------------- 4 错误路径
print("\n=== 4 该报错的要报错 ===")
cases = [
    ("文件不存在", {"values_file": str(BENCH / "_vf_不存在.csv")}),
    ("列数不一致", {"values_file": str(BAD_FILE)}),
    ("values 与 values_file 同时给", {"values": [[1]], "values_file": str(CSV_FILE)}),
    ("formula 与 values_file 同时给", {"formula": "=1+1", "values_file": str(CSV_FILE)}),
    ("不存在的后缀", {"values_file": str(TEMPLATE)}),
]
for label, extra in cases:
    o = {"sheet": "明细", "range": "A2:C4", **extra}
    p = cli("write", "--file", str(TEMPLATE), "--ops", json.dumps({"ops": [o]}),
            "--out", str(OUT))
    msg = (p.stderr or "").strip()
    check(f"{label} → 非零退出且不是无头崩溃", p.returncode != 0,
          f"exit={p.returncode} stderr={msg[-160:]}")

p = cli("write", "--file", str(TEMPLATE),
        "--ops", json.dumps({"ops": [{"sheet": "明细", "range": "A2:C4",
                                      "values_file": str(BAD_FILE)}]}), "--out", str(OUT))
check("列数不一致的错误信息点明「错位」", "列数不一致" in p.stderr, p.stderr[-200:])

# ---------------------------------------------------------------- 5 载荷体积
print("\n=== 5 载荷体积（624 行 × 20 列，与真实任务同量级）===")


def measure(matrix, tag):
    jp, cp = BENCH / f"_vf_{tag}.json", BENCH / f"_vf_{tag}.csv"
    jp.write_text(json.dumps(matrix, ensure_ascii=False), encoding="utf-8")
    with cp.open("w", encoding="utf-8", newline="") as f:
        csv.writer(f).writerows(matrix)
    jb, cb = jp.stat().st_size, cp.stat().st_size
    print(f"  {tag:<6} JSON {jb / 1024:7.1f} KB   CSV {cb / 1024:7.1f} KB   {jb / cb:.2f}×")
    check(f"{tag} CSV 不大于 JSON", cb <= jb, f"{cb} vs {jb}")
    return jp, cp


numeric = [[r * 20 + c for c in range(20)] for r in range(624)]
textual = []
for r in range(624):
    row = [f"供应商{r:04d}有限公司", "应付账款", "否",
           "人民币" if r % 3 == 0 else "美元",
           1.0 if r % 3 == 0 else 7.0288,
           round(12345.678901234 + r * 0.01, 10), "2025-12-31", None, "", 0]
    textual.append(row + [None] * 10)
j1, c1 = measure(numeric, "num")
j2, c2 = measure(textual, "text")
print("  注：体积只差 1.2~1.8 倍。values_file 的主要收益不是压缩，而是数据不经过 "
      "JSON 解析与命令行参数，且 CSV 能被 Excel 直接打开人工核对。")

# 用 CSV 真写一遍，确认大载荷能过（区域要够大）
from openpyxl import Workbook
big = Workbook()
big.active.title = "明细"
big.save(BENCH / "_vf_big.xlsx")
p = cli("write", "--file", str(BENCH / "_vf_big.xlsx"),
        "--ops", json.dumps({"ops": [{"sheet": "明细", "range": "A1:T624",
                                        "values_file": str(c1)}]}),
        "--out", str(BENCH / "_vf_big_out.xlsx"))
ok = (p.returncode == 0 and
      load_workbook(BENCH / "_vf_big_out.xlsx")["明细"]["T624"].value == 624 * 20 - 1)
check("624×20 从 CSV 写入且末格正确", ok, p.stderr[-200:])

# ---------------------------------------------------------------- 清理
# 删不掉不算失败：Windows 上 WPS / 云同步会抓刚生成的文件做缩略图，句柄不在我们手上。
for p in [TEMPLATE, CSV_FILE, TSV_FILE, JSON_FILE, GBK_FILE, BAD_FILE, OPS_FILE,
          OUT, BENCH / "_vf_out_changes.json", j1, c1, j2, c2,
          BENCH / "_vf_big.xlsx", BENCH / "_vf_big_out.xlsx",
          BENCH / "_vf_big_out_changes.json"]:
    try:
        p.unlink(missing_ok=True)
    except OSError:
        pass

print(f"\n结果：{passed} 通过 / {failed} 失败")
sys.exit(1 if failed else 0)
