# -*- coding: utf-8 -*-
"""文本护栏：模型读到的工具名，必须是真存在的工具。

为什么需要它：`SPECS` 是从 `toolset.py` 生成的，两个前端永远一致；但
`INSTRUCTIONS`、README 这些是**手写**的。合并 `xl_overview` 进 `xl_look` 那次，
代码全对、测试全绿，唯独系统提示里还写着"xl_look / xl_overview"——模型照着做，
吃一个 `unknown tool`，白白多一次往返。生成的东西不会漂，手写的东西会。

**只守模型读得到的文本**，因为那里写错才有代价：

  1. `toolset.INSTRUCTIONS`（进系统提示）
  2. 每个工具的名字 / 描述 / 参数描述（进工具清单）
  3. README.md 开头那段工具清单（人第一眼看的地方）

文档里的历史记录（bug 日志、v0.8 那批）提到已删掉的工具是**事实**，不该拦构建，
所以 `docs/` 与 README 其余部分只做提示、不计失败。

用法：python tests/verify_texts.py
"""
from __future__ import annotations

import pathlib
import re
import sys

ROOT = pathlib.Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "py"))

from exceluse.toolset import INSTRUCTIONS, SPECS  # noqa: E402

NAMES = {t["name"] for t in SPECS}
TOKEN = re.compile(r"xl_[a-z_]+")
NUM = {"八": 8, "九": 9, "十": 10, "十一": 11, "十二": 12, "十三": 13}
COUNT = re.compile(r"(十一|十二|十三|十|九|八)个工具")

fails: list[str] = []
warns: list[str] = []


def scan(label: str, text: str, *, hard: bool, line_map: list[str] | None = None) -> None:
    for i, line in enumerate(text.splitlines(), 1):
        for name in TOKEN.findall(line):
            if name in NAMES:
                continue
            where = f"{label}:{i}" if line_map is None else f"{line_map[i - 1]}"
            msg = f"{where} 提到了不存在的工具 {name}"
            (fails if hard else warns).append(msg)


print("=== 1 系统提示（INSTRUCTIONS）===")
scan("INSTRUCTIONS", INSTRUCTIONS, hard=True)
for m in COUNT.finditer(INSTRUCTIONS):
    if NUM[m.group(1)] != len(SPECS):
        fails.append(f"INSTRUCTIONS 说「{m.group(0)}」，实际 {len(SPECS)} 个")
print(f"  {len(INSTRUCTIONS)} 字，提到 {len(set(TOKEN.findall(INSTRUCTIONS)))} 个工具名")

print("=== 2 工具清单（名字 / 描述 / 参数描述）===")
for tool in SPECS:
    scan(f"{tool['name']}.description", tool["description"], hard=True)
    for pname, pspec in (tool["inputSchema"].get("properties") or {}).items():
        desc = pspec.get("description") if isinstance(pspec, dict) else None
        if desc:
            scan(f"{tool['name']}.{pname}", desc, hard=True)
print(f"  {len(SPECS)} 个工具：{', '.join(t['name'] for t in SPECS)}")

print("=== 3 README 开头的工具清单 ===")
readme = ROOT / "README.md"
if readme.exists():
    lines = readme.read_text(encoding="utf-8").splitlines()
    start = next((i for i, l in enumerate(lines) if "同一份工具层" in l), None)
    if start is None:
        warns.append("README 里找不到「同一份工具层」那段，清单检查跳过")
    else:
        end = next((i for i in range(start + 1, len(lines)) if not lines[i].strip()), len(lines))
        block = "\n".join(lines[start:end])
        scan("README", block, hard=True)
        for m in COUNT.finditer(block):
            if NUM[m.group(1)] != len(SPECS):
                fails.append(f"README 开头说「{m.group(0)}」，实际 {len(SPECS)} 个")
        print(f"  行 {start + 1}-{end}：{len(set(TOKEN.findall(block)))} 个工具名")
else:
    warns.append("没有 README.md")

print("=== 4 文档（只提示，不计失败）===")
for path in sorted(ROOT.glob("docs/*.md")):
    text = path.read_text(encoding="utf-8")
    before = len(warns)
    scan(f"docs/{path.name}", text, hard=False)
    if len(warns) > before:
        print(f"  {path.name}: {len(warns) - before} 处历史/过期提及")

print()
for w in warns:
    print(f"  HINT {w}")
if fails:
    for f in fails:
        print(f"  FAIL {f}")
    print(f"\n结果：{len(fails)} 处失败")
    raise SystemExit(1)
print(f"结果：0 处失败（提示 {len(warns)} 条，不计失败）")
