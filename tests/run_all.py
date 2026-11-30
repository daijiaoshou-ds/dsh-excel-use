# -*- coding: utf-8 -*-
"""一条命令跑完所有回归套件。

  python tests/run_all.py              # 全套
  python tests/run_all.py reader sql   # 只跑名字里含这些词的

缺席的夹具会先造出来（`make_fixtures.py` / `make_big.py`），仓库里不放 xlsx。
任何一套非零退出就算整体失败；跑完给一张表。
"""
from __future__ import annotations

import pathlib
import subprocess
import sys
import time

ROOT = pathlib.Path(__file__).resolve().parent.parent
TESTS = pathlib.Path(__file__).resolve().parent
FIX = TESTS / "fixtures"


def ensure_fixtures() -> None:
    if not all((FIX / n).exists() for n in ("示例_乱表.xlsx", "测试.xlsx")):
        print("造夹具…")
        subprocess.run([sys.executable, str(TESTS / "make_fixtures.py")], check=True, cwd=ROOT)
    if not (FIX / "大表_5万.xlsx").exists():
        print("造 5 万行大表（约 5 秒）…")
        subprocess.run([sys.executable, str(TESTS / "make_big.py"), "50000"],
                       check=True, cwd=ROOT)
    print()


def main(argv: list[str]) -> int:
    ensure_fixtures()
    picks = [a for a in argv[1:] if not a.startswith("-")]
    suites = sorted(TESTS.glob("verify_*.py"))
    if picks:
        suites = [p for p in suites if any(k in p.stem for k in picks)]

    rows = []
    for p in suites:
        t0 = time.perf_counter()
        r = subprocess.run([sys.executable, str(p)], capture_output=True, text=True,
                           encoding="utf-8", errors="replace", cwd=ROOT, timeout=600)
        dt = time.perf_counter() - t0
        tail = [ln for ln in (r.stdout or "").splitlines()
                if ln.strip().startswith(("结果：", "通过 "))]
        rows.append((p.stem, r.returncode, dt, tail[-1] if tail else (r.stderr or "").strip()[-60:]))

    bad = [r for r in rows if r[1] != 0]
    print(f"{'套件':<26}{'耗时':>7}   结果")
    print("-" * 72)
    for name, code, dt, note in rows:
        mark = "OK  " if code == 0 else "FAIL"
        print(f"{mark} {name:<22}{dt:>6.1f}s   {note}")
    print("-" * 72)
    print(f"{len(rows) - len(bad)} / {len(rows)} 通过")
    return 0 if not bad else 1


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
