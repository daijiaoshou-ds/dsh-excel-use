# -*- coding: utf-8 -*-
"""convert：把 .xls / .xlsb 另存为 .xlsx。

为什么必须有这一层：整条读取链路（sheetfast、openpyxl）只认 OOXML。
审计现场甩过来的老底稿还常常是 .xls，不转就一点都读不了——上一轮两个
越南主体的文件就是 .xls，只能靠仓库外的脚本手工转一次。

转换走本机表格引擎（和 recalc 同一个后端），不引入 xlrd 之类的第三方解析器：
xls 是 BIFF 二进制格式，能读它的库和能读 OOXML 的库是两套完全不同的东西，
为了偶尔一次转换去养一个解析器不划算。

**转换是有损的**：宏、图表、条件格式、部分自定义数字格式在 SaveAs 到 xlsx
时不保证保留。这里只用它取单元格值和表头结构，别的不要指望。
"""
from __future__ import annotations

import pathlib

from . import com
from .sheetfast import FastBook

LEGACY = {".xls", ".xlsb", ".xltx", ".xltm", ".xlt"}

_VBS = """
On Error Resume Next
Dim xl, wb, src, dst
src = WScript.Arguments(0)
dst = WScript.Arguments(1)
Set xl = CreateObject("Excel.Application")
If xl Is Nothing Then
  WScript.Echo "NOENGINE " & Err.Description
  WScript.Quit 1
End If
xl.Visible = False
xl.DisplayAlerts = False
Set wb = xl.Workbooks.Open(src)
If wb Is Nothing Then
  WScript.Echo "OPENFAIL " & Err.Description
  WScript.Quit 1
End If
wb.SaveAs dst, 51
If Err.Number <> 0 Then
  WScript.Echo "SAVEFAIL " & Err.Description
  WScript.Quit 1
End If
wb.Close False
xl.Quit
WScript.Echo "DONE"
"""


def needs_convert(path: str | pathlib.Path) -> bool:
    return pathlib.Path(path).suffix.lower() in LEGACY


def to_xlsx(src: str | pathlib.Path, dst: str | pathlib.Path | None = None,
            force: bool = False) -> dict:
    """把一本老格式工作簿另存为 xlsx，返回转换结果。

    dst 省略时落在源文件旁边（同名 .xlsx）。已存在且 force=False 时跳过——
    转一次要好几秒，重复调用同一批文件不该反复付这个钱。
    """
    src_p = pathlib.Path(src).resolve()
    if not src_p.exists():
        raise FileNotFoundError(f"文件不存在：{src_p}")
    if not needs_convert(src_p):
        raise ValueError(f"{src_p.suffix} 不是老格式，不需要转换")
    if not com.available():
        raise com.ComError(
            "转换 .xls 需要本机装 Excel 或 WPS：这是 BIFF 二进制格式，"
            "纯 Python 侧没有零依赖的读法")
    dst_p = pathlib.Path(dst).resolve() if dst else src_p.with_suffix(".xlsx")
    if dst_p.exists() and not force:
        info = _describe(dst_p)
        return {"source": str(src_p), "output": str(dst_p), "skipped": True, **info}

    # SaveAs 不会替你建目录，父目录不存在时报的是"无效的过程调用或参数"，
    # 完全看不出跟路径有关
    dst_p.parent.mkdir(parents=True, exist_ok=True)
    com._run_vbs(_VBS, [str(src_p), str(dst_p)], timeout=300)
    if not dst_p.exists() or dst_p.stat().st_size == 0:
        raise com.ComError(f"引擎报告成功但没生成文件：{dst_p}")
    info = _describe(dst_p)
    return {"source": str(src_p), "output": str(dst_p), "skipped": False, **info}


def _describe(p: pathlib.Path) -> dict:
    """转完立刻读一遍：确认它是能打开的 OOXML，顺便把表名带回去。

    不验这一步的话，"转换成功"可能只是一个 0 字节或半截的文件，
    要到后面 xl_sheets 才炸，错误信息就离现场很远了。
    """
    with FastBook(p) as b:
        names = list(b.sheet_names)
    return {"sheets": len(names), "names": names[:12],
            "bytes": p.stat().st_size,
            "more": max(0, len(names) - 12)}
