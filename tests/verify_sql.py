# -*- coding: utf-8 -*-
"""xl_sql 的对拍：同一次统计，read 路径与 SQL 路径必须给出同一个数。

顺序：复制到临时目录 -> recalc -> 两条路各算一遍 -> 比对。
不碰仓库里的素材文件。
"""
from __future__ import annotations

import json
import os
import pathlib
import shutil
import subprocess
import sys
import tempfile
import time

ROOT = pathlib.Path(__file__).resolve().parent.parent
PY = ROOT / "py"
ENV = dict(os.environ, PYTHONPATH=str(PY), PYTHONIOENCODING="utf-8")
PYTHON = sys.executable


def run(*args, timeout=600):
    t = time.perf_counter()
    p = subprocess.run([PYTHON, "-m", "exceluse.cli", *args],
                       capture_output=True, text=True, encoding="utf-8",
                       env=ENV, timeout=timeout, creationflags=0x08000000)
    dt = time.perf_counter() - t
    if p.returncode:
        raise RuntimeError(p.stderr[-600:])
    return json.loads(p.stdout), dt


def main():
    tmp = pathlib.Path(tempfile.mkdtemp(prefix="sqlverify_"))
    work = tmp / "乱表.xlsx"
    shutil.copyfile(ROOT / "tests/fixtures/示例_乱表.xlsx", work)
    print(f"临时副本：{work}")

    info, dt = run("recalc", "--file", str(work))
    print(f"recalc        {dt:6.2f}s  engine={info.get('engine')}")

    # 路径一：read 读值，Python 分组
    vals, dt1 = run("read", "--file", str(work), "--sheet", "明细",
                    "--region", "A5:F113", "--as", "value")
    detail, sub = [], 0.0
    for row in vals["rows"]:
        if row[1] == "小计":
            if isinstance(row[5], (int, float)):
                sub += row[5]
        elif isinstance(row[5], (int, float)):
            detail.append(row[5])
    print(f"read 路径      {dt1:6.2f}s  明细 {len(detail)} 行 = {sum(detail):,.2f}")

    # 路径二：SQL 一次算完
    q = ("SELECT SUM(CASE WHEN 供应商名称='小计' THEN 0 ELSE 期末余额 END) AS 明细合计, "
         "SUM(CASE WHEN 供应商名称='小计' THEN 期末余额 ELSE 0 END) AS 小计合计, "
         "COUNT(*) AS 行数 FROM t")
    res, dt2 = run("sql", "--file", str(work), "--sheet", "明细",
                   "--header-row", "4", "--region", "A4:F113", "--query", q)
    row = res["rows"][0]
    print(f"SQL 路径       {dt2:6.2f}s  明细合计 = {row[0]:,.2f}  小计合计 = {row[1]:,.2f}")
    print(f"                       表内行数 = {row[2]}，建表行数 = {res['table_rows']}，"
          f"无缓存公式 = {res['formula_no_cache']}，转换失败 = {res['coerce_failed']['count']}")

    a, b = round(sum(detail), 2), round(row[0], 2)
    print()
    print(f"两条路一致：{'是' if abs(a - b) < 0.01 else '否'}   read={a:,.2f}  sql={b:,.2f}")

    # 大表：扫全表的耗时
    big = ROOT / "tests" / "大表_5万.xlsx"
    if big.exists():
        q2 = ("SELECT 科目, COUNT(*) AS 笔数, ROUND(SUM(数量),2) AS 数量合计, "
              "ROUND(AVG(数量),2) AS 均值 FROM t GROUP BY 1 ORDER BY 3 DESC")
        res2, dt3 = run("sql", "--file", str(big), "--sheet", "明细", "--query", q2)
        print(f"\n大表 5 万行   {dt3:6.2f}s  返回 {res2['row_count']} 组"
              f"（建表 {res2['table_rows']} 行）")
        for r in res2["rows"][:3]:
            print("   ", r)

        q3 = ("SELECT 客户, SUM(数量) AS 合计 FROM t GROUP BY 1 "
              "HAVING SUM(数量) > 4000 ORDER BY 2 DESC")
        res3, dt4 = run("sql", "--file", str(big), "--sheet", "明细", "--query", q3)
        print(f"大表 HAVING   {dt4:6.2f}s  命中 {res3['row_count']} 个客户"
              f"{'（已截断）' if res3['truncated'] else ''}")

    shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    main()
