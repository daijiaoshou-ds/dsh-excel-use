# -*- coding: utf-8 -*-
"""A 组那 12 条坑对应修复的回归。

跑法：python tests/verify_new_tools.py
"""
from __future__ import annotations

import json
import pathlib
import sys
import tempfile

ROOT = pathlib.Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "py"))

import openpyxl                                              # noqa: E402
from exceluse import toolset                                 # noqa: E402

TMP = pathlib.Path(tempfile.mkdtemp(prefix="newtools_"))
fails: list[str] = []


def check(name, got, want):
    ok = got == want
    if not ok:
        fails.append(f"{name}: 得到 {got!r}，要 {want!r}")
    print(f"  {'ok  ' if ok else 'FAIL'} {name}: {got!r}")


def text_of(blocks) -> str:
    # 慢调用（>1s）末尾会多一个 ⏱ 块；它不该混进 JSON 正文
    txt = "\n".join(b.get("text", "") for b in blocks if b.get("type") == "text")
    return "\n".join(ln for ln in txt.splitlines() if not ln.startswith("⏱"))


TB = ROOT / ".." / ".." / "底稿核对1-1" / "TB审定数.xlsx"

print("\n[1] xl_find：跨文件找值，带同行标签")
if not TB.exists():
    print("  跳过：核对夹具不在")
else:
    txt = text_of(toolset.call("xl_find", {
        "files": [str(TB), str(TB.parent / "预收账款.xlsx")],
        "value": 1065702.05}))
    print("       " + txt.replace("\n", "\n       "))
    check("命中了报出资C57", "报出资!C57" in txt, True)
    check("标签是预收款项", "预收款项" in txt, True)

    miss = text_of(toolset.call("xl_find", {"files": [str(TB)], "value": 98765432.11}))
    check("找不到时说的是结论", "命中 0 处" in miss and "结论" in miss, True)

    batch = text_of(toolset.call("xl_find", {
        "files": [str(TB)],
        "value": [1065702.05, 872696.33, 98765432.11]}))
    print("       " + batch.replace("\n", "\n       "))
    check("批量：3 个查询都出现了",
          sum(1 for v in ("1065702.05", "872696.33", "98765432.11") if v in batch), 3)
    check("批量：说了几个查询", "3 个查询" in batch, True)
    from exceluse import find as find_mod
    keep, find_mod.MAX_TOTAL_CELLS = find_mod.MAX_TOTAL_CELLS, 50_000
    try:
        stop = text_of(toolset.call("xl_find", {"files": [str(TB)], "value": 1065702.05}))
        check("撞到总格数上限要停并说清", "结果不完整" in stop, True)
    finally:
        find_mod.MAX_TOTAL_CELLS = keep
    check("批量：没命中的那个仍然说结论", "命中 0 处" in batch, True)

print("\n[2] xl_write create：从零建交付表 + 合并 + 加粗 + 不写改动记录")
new = TMP / "new.xlsx"
res = json.loads(text_of(toolset.call("xl_write", {
    "file": str(new), "create": True, "changelog": False,
    "ops": [
        {"sheet": "差异表", "cell": "A1", "value": "科目", "bold": True, "merge": "A1:C1"},
        {"sheet": "差异表", "range": "A2:C2", "values": [["预收款项", 872696.33, -193005.72]]},
        {"sheet": "说明", "add_sheet": {}},
        {"sheet": "说明", "cell": "A1", "value": "本表只比对金额"},
    ]})))
check("文件生成了", new.exists(), True)
wb = openpyxl.load_workbook(new)
check("表名", wb.sheetnames, ["差异表", "说明"])
check("没有 _改动记录", "_改动记录" in wb.sheetnames, False)
check("A1 合并了", [str(r) for r in wb["差异表"].merged_cells.ranges], ["A1:C1"])
check("表头加粗", wb["差异表"]["A1"].font.bold, True)
check("值写进去了", wb["差异表"]["C2"].value, -193005.72)
check("没有 _changes.json", (TMP / "new_changes.json").exists(), False)

print("\n[3] merge 会吞值时必须报错")
try:
    toolset.call("xl_write", {"file": str(new), "out": str(TMP / "m.xlsx"),
                              "ops": [{"sheet": "差异表", "merge": "A2:C2",
                                       "bold": True}]})
    check("拦住了", "没报错", "报错")
except Exception as exc:
    check("拦住了", "会吞掉" in str(exc), True)
    print(f"       原话：{exc}")

print("\n[4] xl_recalc out=：重算到副本，原件不动")
src = TMP / "src.xlsx"
wb = openpyxl.Workbook()
ws = wb.active
ws["A1"] = 2
ws["A2"] = 3
ws["A3"] = "=A1*A2"
wb.save(src)
before = (src.stat().st_size, src.stat().st_mtime_ns)
copy = TMP / "copy.xlsx"
r = json.loads(text_of(toolset.call("xl_recalc", {"file": str(src), "out": str(copy)})))
check("副本生成了", copy.exists(), True)
check("原件一个字节没动", (src.stat().st_size, src.stat().st_mtime_ns), before)
check("副本里算出了 6", openpyxl.load_workbook(copy, data_only=True)["Sheet"]["A3"].value, 6)

print("\n[5] xl_look coords=false 关掉坐标表")
look_on = text_of(toolset.call("xl_look", {"file": str(src), "sheet": "Sheet",
                                           "region": "A1:A3"}))
look_off = text_of(toolset.call("xl_look", {"file": str(src), "sheet": "Sheet",
                                            "region": "A1:A3", "coords": False}))
check("默认有坐标表", "像素/坐标对照" in look_on, True)
check("关掉后没有", "像素/坐标对照" in look_off, False)
check("关掉后仍说图片尺寸", "px" in look_off, True)

print("\n[6] xl_sql：一列里数字和文本混着要提醒")
mix = TMP / "mix.xlsx"
wb = openpyxl.Workbook()
ws = wb.active
ws.append(["科目", "借方", "备注"])
ws.append(["增值税", 100.5, "正常"])
ws.append(["城建税", "√", "正常"])
ws.append(["教育费附加", 200.0, "正常"])
wb.save(mix)
out = text_of(toolset.call("xl_sql", {
    "file": str(mix), "sheet": "Sheet", "header_row": 1,
    "query": 'SELECT 科目, 借方 FROM t'}))
print("       " + out.replace("\n", "\n       "))
check("报了混列", "选错了列" in out, True)
check("没把纯文本列也报", out.count("选错了列") <= 1, True)

print("\n[7] xl_formulas 空区域：说清是「没内容」还是「没公式」")
empty = text_of(toolset.call("xl_formulas", {"file": str(mix), "sheet": "Sheet",
                                             "region": "A1:A1"}))
check("常量区说是常量", "没有一条公式" in empty or "常量" in empty, True)

print("\n" + ("全部通过" if not fails else f"{len(fails)} 条失败："))
for f in fails:
    print("  -", f)
sys.exit(1 if fails else 0)
