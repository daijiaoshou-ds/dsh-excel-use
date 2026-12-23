# -*- coding: utf-8 -*-
"""DSH 传输层：一次性调用。工具层在 `toolset.py`。

DSH 的插件是 Node 写的，每次工具调用起一个短命 Python 进程：

    python -m exceluse.dsh --tools
        → {"tools": [...], "instructions": "..."}

    python -m exceluse.dsh call <工具名>      （参数从 stdin 读 JSON）
        → {"content": [{"type": "text", ...}, {"type": "image", "path": ...}]}

三个刻意的选择：

1. **参数走 stdin，不走命令行。** ops 里的 values 矩阵几百行就是几十万字符，
   Windows 命令行上限约 32K——走 argv 迟早在某个真实任务上炸，而且炸得很隐蔽
   （报的是「参数太长」，不是「数据太大」）。

2. **image 块只给路径**，字节由 JS 读文件后交给 `attachments.saveImage`：
   harness 会按模型路由降采样。在这里编成 base64 就绕过了那一步，
   一张 1300×1350 的图直接进上下文是几十万 token。

3. **出错一律 stderr + 退出码 1。** JS 那边原样转成工具错误，模型看到的是
   "工作表不存在：sheet3 / 文件里可选的工作表：sheet1, Sheet2"，不是 traceback。
"""
from __future__ import annotations

import json
import sys

from .toolset import (CATALOG, LOADER_SPEC, SPECS, call, friendly,
                      instructions_text)


def _utf8(stream) -> None:
    try:
        stream.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass


class _StdoutGuard:
    """执行期间把 stdout 挪到 stderr：底层任何一句 print 都会把 JSON 冲坏。"""

    def __enter__(self):
        self._saved = sys.stdout
        sys.stdout = sys.stderr
        return self

    def __exit__(self, *exc):
        sys.stdout = self._saved
        return False


def _emit(obj: dict) -> None:
    sys.stdout.write(json.dumps(obj, ensure_ascii=False) + "\n")
    sys.stdout.flush()


def _fail(message: str) -> int:
    sys.stderr.write(message.rstrip() + "\n")
    sys.stderr.flush()
    return 1


USAGE = """用法：
  python -m exceluse.dsh --tools              列出工具规格与 instructions
  python -m exceluse.dsh call <工具名>        参数从 stdin 读 JSON
"""


def main(argv: list[str] | None = None) -> int:
    _utf8(sys.stdout)
    _utf8(sys.stderr)
    _utf8(sys.stdin)

    args = list(sys.argv[1:] if argv is None else argv)
    if not args:
        return _fail(USAGE)

    verb = args[0]

    if verb == "--tools":
        # instructions 由 toolset 统一拼（含相对路径基准），MCP 那边 initialize 读同一份。
        # loader 是 DSH 独有的常驻入口（MCP 直接列 11 个工具），描述同样由 toolset 给。
        _emit({"tools": SPECS, "instructions": instructions_text(),
               "catalog": CATALOG, "loader": LOADER_SPEC})
        return 0

    if verb != "call" or len(args) < 2:
        return _fail(USAGE)

    name = args[1]
    raw = sys.stdin.read() or ""
    try:
        payload = json.loads(raw) if raw.strip() else {}
        if not isinstance(payload, dict):
            raise ValueError("参数必须是一个 JSON 对象")
        with _StdoutGuard():
            content = call(name, payload)
    except Exception as exc:                     # 错误信息要给模型能据此改的那种
        return _fail(f"{name} 失败：{friendly(exc)}")

    _emit({"content": content})
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except KeyboardInterrupt:
        raise SystemExit(0)
