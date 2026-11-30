# -*- coding: utf-8 -*-
"""护栏：这套工具是不是在往「专家系统」滑。

改了五轮，每轮都是照同一套测试集的反馈改的。这本身没有错，问题在于
**错的方式**：如果改动是"把某次失败变成一条机制"，越改越通用；
如果改动是"给这套底稿加一条规则"，越改越窄，而且窄了不报错。

所以这里挡四件事，都是机械可判的：

  1. 夹具标识符不能出现在可执行代码里。表名、文件名、客户名进了代码，
     说明某次改动是照着这份底稿写的，换一份就废。
  2. 给模型看的文字（INSTRUCTIONS + 工具描述 + 参数说明）不许超过预算。
     规则越多越像专家系统，而且每轮都要重发——这是唯一有硬成本的一处。
     加规则之前先问：能不能改成机制？不能的话，删掉哪一条？
  3. 单个工具的参数不许超过 14 个。参数膨胀是"什么都往一个工具里塞"的
     症状，正确做法通常是拆成两个工具。
  4. 通用业务词出现在给模型看的文字里只提示不拦——举例是有价值的，
     但要让漂移看得见。

  python tests/verify_generic.py
"""
from __future__ import annotations

import pathlib
import sys

ROOT = pathlib.Path(__file__).resolve().parent.parent
PKG = ROOT / "py" / "exceluse"
sys.path.insert(0, str(ROOT / "py"))

from exceluse import toolset  # noqa: E402

# 这一套测试底稿的标识符。它们不该以任何形式进代码。
FIXTURE = ["六大往来", "裕富", "F2202", "与TB核对", "审定数", "平阳", "永拓"]

# 通用业务词。举例可以，逻辑不行——出现在给模型看的文字里只提示。
GENERIC = ["往来", "应付", "应收", "账龄", "坏账", "汇率", "本位币", "关联方", "科目"]

INSTR_CHARS = 1700          # 当前 1456；超了说明规则开始堆
MAX_PARAMS = 14             # 当前最大 xl_look 13

pass_n = fail_n = hint_n = 0


def ok(cond, label, detail=""):
    global pass_n, fail_n
    if cond:
        pass_n += 1
        print(f"  ok   {label}")
    else:
        fail_n += 1
        print(f"  FAIL {label}   {detail}")


def hint(msg):
    global hint_n
    hint_n += 1
    print(f"  ..   {msg}")


def code_lines(path):
    """可执行行：跳过整行注释、跳过 docstring 内部。"""
    in_doc = False
    for i, ln in enumerate(path.read_text(encoding="utf-8").splitlines(), 1):
        s = ln.strip()
        if s.count('"""') == 1:
            in_doc = not in_doc
            continue
        if in_doc or s.startswith("#") or not s:
            continue
        yield i, s.split("#", 1)[0]


def main() -> int:
    print("\n[1] 夹具标识符不许进可执行代码")
    bad = 0
    for p in sorted(PKG.glob("*.py")):
        for i, body in code_lines(p):
            for w in FIXTURE:
                if w in body:
                    bad += 1
                    print(f"  FAIL {p.name}:{i} 含夹具标识符 {w!r}")
    ok(bad == 0, f"{len(list(PKG.glob('*.py')))} 个文件都干净", f"{bad} 处")

    print("\n[2] 给模型看的文字不许超预算")
    n = len(toolset.INSTRUCTIONS)
    ok(n <= INSTR_CHARS, f"INSTRUCTIONS {n} 字 ≤ {INSTR_CHARS}",
       f"超了 {n - INSTR_CHARS} 字——先想办法改成机制，或删一条旧规则")

    print(f"\n[3] 单工具参数不许超 {MAX_PARAMS}")
    fat = [(s["name"], len(s["inputSchema"].get("properties") or {}))
           for s in toolset.SPECS]
    over = [f"{k}({v})" for k, v in fat if v > MAX_PARAMS]
    ok(not over, f"{len(fat)} 个工具都在预算内", "超了：" + ", ".join(over))

    print("\n[4] 通用业务词出现在给模型看的文字里（提示，不拦）")
    blobs = [("INSTRUCTIONS", toolset.INSTRUCTIONS)]
    for s in toolset.SPECS:
        blobs.append((s["name"], s["description"]))
        for k, v in (s["inputSchema"].get("properties") or {}).items():
            blobs.append((f"{s['name']}.{k}", str(v.get("description") or "")))
    for where, text in blobs:
        hit = [w for w in GENERIC if w in text]
        if hit:
            hint(f"{where}: {', '.join(hit)}")
    if not hint_n:
        print("  一处都没有")

    print(f"\n{'=' * 46}\n通过 {pass_n}，失败 {fail_n}，提示 {hint_n}")
    return 0 if fail_n == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
