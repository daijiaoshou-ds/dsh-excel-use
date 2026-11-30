# -*- coding: utf-8 -*-
"""契约验证：图与格之间的对账。

这一组不验"值对不对"（那是 verify_reader 的事），验的是**工具对调用方的承诺**：
  - 隐藏列在图上不占宽度（文案早就这么写了）
  - scale 放大后，返回的坐标/px_per_point 也跟着放大
  - <dimension> 标签撒谎时，默认 region 不跟着撒谎
  - 数字显示取整与 Excel 一致（half-up，不是 Python 的 half-even）
  - xl_read 不会一次返回几万行
  - 插行后指向本表的跨表引用，要么被调整，要么被点名

用法：python tests/verify_contract.py
"""
from __future__ import annotations

import json
import pathlib
import re
import shutil
import subprocess
import sys
import time
import zipfile

ROOT = pathlib.Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "py"))

from openpyxl import Workbook, load_workbook          # noqa: E402

from exceluse import numfmt, viewport                 # noqa: E402
from exceluse.kit import Book                         # noqa: E402

TMP = ROOT / "tests" / "_tmp_contract"
PY = sys.executable
FAILED: list[str] = []
N_PASS = 0


def ok(cond, label, detail=""):
    global N_PASS
    if cond:
        N_PASS += 1
        print(f"  PASS  {label}")
    else:
        FAILED.append(label)
        print(f"  FAIL  {label}" + (f"  [{detail}]" if detail else ""))


def fresh() -> pathlib.Path:
    """清空临时目录再交出去。

    在 Windows 上"删不掉"是常态而不是异常：WPS / 云同步 / 搜索索引会去抓刚生成的
    xlsx 做缩略图，句柄不在我们手上，进程退了也还在。测试不该因为这个当场死掉，
    所以先尽力清，清不掉就把旧目录改名让开，再用一个干净的新目录。
    """
    if TMP.exists():
        shutil.rmtree(TMP, ignore_errors=True)
    if TMP.exists():
        stale = TMP.with_name(f"{TMP.name}.old{int(time.time())}")
        try:
            TMP.rename(stale)
        except OSError:
            pass
    TMP.mkdir(parents=True, exist_ok=True)
    return TMP


def make_grid(path: pathlib.Path, rows=8, cols=4, sheet="s"):
    wb = Workbook()
    ws = wb.active
    ws.title = sheet
    for r in range(1, rows + 1):
        for c in range(1, cols + 1):
            ws.cell(row=r, column=c, value=f"{chr(64 + c)}{r}")
    wb.save(path)
    return path


# ------------------------------------------------------------------ 1 隐藏列
def case_hidden_col():
    print("\n=== 1 隐藏列：文案说不占宽度，图上就得真不占 ===")
    p = fresh() / "hidden.xlsx"
    make_grid(p)
    wb = load_workbook(p)
    ws = wb["s"]
    ws.column_dimensions["C"].hidden = True
    ws.column_dimensions["C"].width = 30
    wb.save(p)

    meta = viewport.look(str(p), "s", "A1:D8", outdir=str(TMP / "shot"))
    ok("C" in meta.get("hidden_cols", []), "hidden_cols 里报了 C",
       str(meta.get("hidden_cols")))
    widths = meta["cols"]["width_pt"]
    ok(widths[2] == 0, "C 列宽度为 0pt", f"width_pt={widths}")
    xs = meta["cols"]["x_offsets"]
    ok(xs[3] - xs[2] == 0, "C 列在图上宽度为 0px", f"x_offsets={xs}")
    # 图宽只该由 A/B/D 三列决定
    a, b, d = widths[0], widths[1], widths[3]
    expect = sum(round(w * meta["pixels"]["px_per_point"]) for w in (a, b, d))
    ok(abs(meta["pixels"]["width"] - expect) < 60,
       "图宽只算可见列", f"图宽={meta['pixels']['width']} 可见列合计≈{expect}")


# ------------------------------------------------------------------ 2 scale
def case_scale():
    print("\n=== 2 scale：图放大，坐标表也得放大 ===")
    p = TMP / "hidden.xlsx"
    m1 = viewport.look(str(p), "s", "A1:D8", scale=1.0, outdir=str(TMP / "shot"))
    m2 = viewport.look(str(p), "s", "A1:D8", scale=1.5, outdir=str(TMP / "shot"))

    r = m2["pixels"]["width"] / m1["pixels"]["width"]
    ok(1.4 < r < 1.6, "图宽放大约 1.5×", f"{m1['pixels']['width']} → {m2['pixels']['width']}")
    pr = m2["pixels"]["px_per_point"] / m1["pixels"]["px_per_point"]
    ok(1.4 < pr < 1.6, "px_per_point 跟着放大", f"{m1['pixels']['px_per_point']} → {m2['pixels']['px_per_point']}")
    y1, y2 = m1["rows"]["y_offsets"], m2["rows"]["y_offsets"]
    ok(y2[1] and y1[1] and 1.4 < y2[1] / max(y1[1], 1) < 1.6,
       "y_offsets 跟着放大", f"{y1[:3]} → {y2[:3]}")
    ok(m1["image"] != m2["image"], "两张图不互相覆盖", f"{m1['image']} vs {m2['image']}")


# ------------------------------------------------------- 3 撒谎的 dimension
def case_dimension():
    print("\n=== 3 dimension 撒谎：默认 region 不该跟着只画一个格 ===")
    p = fresh() / "liar.xlsx"
    make_grid(p)
    patched = TMP / "liar2.xlsx"
    with zipfile.ZipFile(p) as zin, zipfile.ZipFile(patched, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if re.match(r"xl/worksheets/sheet1\.xml$", item.filename):
                data = re.sub(rb'<dimension ref="[^"]*"', b'<dimension ref="A1"', data, count=1)
            zout.writestr(item, data)

    meta = viewport.look(str(patched), "s", None, outdir=str(TMP / "shot"))
    ok(meta["region_rendered"].endswith("D8"), "默认 region 覆盖到 D8",
       meta["region_rendered"])
    ok(meta["rows"]["count"] >= 8, "行数按实际内容算", str(meta["rows"]["count"]))


# --------------------------------------------------- 4b shrink / centerContinuous
def case_align():
    print("\n=== 4b 对齐属性：shrinkToFit / centerContinuous 要认得 ===")
    from openpyxl.styles import Alignment

    from exceluse.sheetfast import FastBook

    p = fresh() / "align.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "s"
    ws["A1"] = "1,234,567.89"
    ws.column_dimensions["A"].width = 6
    ws["A1"].alignment = Alignment(shrinkToFit=True)
    ws["A2"] = "连续居中"
    ws["A2"].alignment = Alignment(horizontal="centerContinuous")
    wb.save(p)

    with FastBook(str(p)) as book:
        scan = book.sheet("s").scan(1, 2)
        xf1 = book.sheet("s").xf(scan["cells"][(1, 1)].style)
        xf2 = book.sheet("s").xf(scan["cells"][(2, 1)].style)
    ok(xf1.align.shrink is True, "shrinkToFit 读出来了", str(xf1.align))
    ok((xf2.align.horizontal or "").lower() == "centercontinuous",
       "centerContinuous 原样保留", str(xf2.align))

    meta = viewport.look(str(p), "s", "A1:A2", outdir=str(TMP / "shot"))
    ok(pathlib.Path(meta["image"]).exists(), "这两种对齐能渲染出来")


# ------------------------------------------------------------------ 4 舍入
def case_rounding():
    print("\n=== 4 显示取整：Excel 是 half-up ===")
    cases = [
        (1234.5, "0", "1235"),
        (1235.5, "0", "1236"),
        (1.005, "0.00", "1.01"),
        (2.675, "0.00", "2.68"),
        (-1234.5, "#,##0", "-1,235"),
        (0.5, "0", "1"),
        (1234.4, "0", "1234"),
        (2.664, "0.00", "2.66"),
    ]
    for v, code, want in cases:
        got = numfmt.format_number(v, code)
        ok(got == want, f"{v} 按 {code} 显示 {want}", f"得到 {got}")


# ------------------------------------------------------------ 5 read 上限
def case_read_cap():
    print("\n=== 5 xl_read：超过上限要截断，并告诉怎么取剩下的 ===")
    p = fresh() / "wide.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "s"
    ws.append(["序号", "名称", "金额"])
    for i in range(1, 3001):
        ws.append([i, f"项目{i}", i * 1.5])
    wb.save(p)

    out = subprocess.run([PY, "-m", "exceluse.cli", "read", "--file", str(p),
                          "--sheet", "s", "--region", "A1:C3001"],
                         capture_output=True, text=True, encoding="utf-8",
                         cwd=str(ROOT / "py"))
    try:
        data = json.loads(out.stdout)
    except Exception:
        ok(False, "read 返回合法 JSON", (out.stdout or out.stderr)[:200])
        return
    rows = data.get("rows") or []
    ok(len(rows) <= 600, "返回行数有上限", f"{len(rows)} 行")
    ok(data.get("truncated") is True, "明确标注 truncated", str(data.get("truncated")))
    ok(bool(data.get("hint")), "给出后续取数建议", str(data.get("hint"))[:80])


# ------------------------------------------------------------ 5b 中间空行
def case_read_gaps():
    print("\n=== 5b 读取：中间空行不能让后面的行往前挪 ===")
    from exceluse.kit import read_region

    p = fresh() / "gap.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "s"
    ws["A1"], ws["B1"] = "名称", "金额"
    ws["A2"], ws["B2"] = "甲", 10
    # 第 3 行整行空着（底稿里分节就是这么留的）
    ws["A4"], ws["B4"] = "乙", 20
    ws["A5"], ws["B5"] = "丙", 30
    wb.save(p)

    out = read_region(p, "s", "A1:B5")
    rows = out["rows"]
    ok(len(rows) == 5, "返回 5 行，与 region 一致", str(len(rows)))
    ok(rows[2] == [None, None], "第 3 行是空行", str(rows[2]))
    ok(rows[3][0] == "乙", "第 4 行还是乙（没前移）", str(rows[3]))

    # 请求超出实际数据的范围：多出来的部分补空行，不缩短
    out2 = read_region(p, "s", "A1:B9")
    ok(len(out2["rows"]) == 9, "超出数据的行补空行", str(len(out2["rows"])))


# ------------------------------------------------------ 6 插行跨表引用
def case_insert_cross():
    print("\n=== 6 插行：指向本表的跨表引用不能静默不动 ===")
    p = fresh() / "cross.xlsx"
    wb = Workbook()
    d = wb.active
    d.title = "明细"
    for i in range(1, 7):
        d.cell(row=i, column=3, value=i * 10)
    d["C7"] = "=SUM(C4:C6)"
    h = wb.create_sheet("汇总")
    h["A1"] = "=SUM(明细!C4:C6)"
    h["A2"] = "=明细!C7"
    h["A3"] = "=SUM(明细!C:C)"
    wb.save(p)

    book = Book(p)
    entry = book.insert_rows("明细", at=6, count=1)
    book.save(p, changelog=False)

    stale = entry.get("cross_sheet_stale") or []
    cells = {s["cell"] for s in stale}
    ok("A1" in cells, "汇总!A1（区域引用）被点名", str(stale))
    ok("A2" in cells, "汇总!A2（单格引用）被点名", str(stale))
    ok("A3" not in cells, "整列引用不算风险，不误报", str(stale))
    ok(entry.get("cross_sheet_stale_total", 0) >= 2, "给了总数", str(entry.get("cross_sheet_stale_total")))

    wb2 = load_workbook(p)
    ok(wb2["明细"]["C8"].value == "=SUM(C4:C7)", "本表公式仍被正确撑开",
       str(wb2["明细"]["C8"].value))


# ------------------------------------------------------ 6b 行内区间不撑开
def case_insert_inline():
    print("\n=== 6b 插行：行内区间不撑开，跨行合计要撑开 ===")
    from exceluse.kit import Book as KitBook

    p = fresh() / "inline.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "s"
    for r in range(1, 6):
        ws.cell(row=r, column=3, value=100)
        ws.cell(row=r, column=12, value=40)      # L
        ws.cell(row=r, column=13, value=60)      # M
        # 行内校验：这一行的余额 = 这一行的账龄合计。与插多少行无关
        ws.cell(row=r, column=19, value=f"=C{r}-SUM(L{r}:M{r})")
    # 跨行合计：合计行在 r7（插入点），引用一直覆盖到 r6 = 紧贴插入点上方，
    # 这种才该撑开。C1:C5 那种离插入点还隔一行的，按规则就该不动。
    ws.cell(row=7, column=3, value="=SUM(C2:C6)")
    wb.save(p)

    book = KitBook(p)
    book.insert_rows("s", at=7, count=3)
    book.save(p, changelog=False)

    wb2 = load_workbook(p)
    ws2 = wb2["s"]
    ok(ws2["S1"].value == "=C1-SUM(L1:M1)", "行内校验没被撑开",
       str(ws2["S1"].value))
    ok(ws2["S5"].value == "=C5-SUM(L5:M5)", "最后一行模板也没被撑开",
       str(ws2["S5"].value))
    # 合计行本身被推下去 3 行（r7 -> r10），区间撑开到 C2:C9
    ok(ws2["C10"].value == "=SUM(C2:C9)", "紧贴插入点上方的跨行合计要撑开",
       str(ws2["C10"].value))


# ------------------------------------------------------------- 7 5万行不误伤
def case_big_dimension():
    print("\n=== 7 大表不被 dimension 校验拖慢/改错 ===")
    big = ROOT / "tests" / "fixtures" / "大表_5万.xlsx"
    if not big.exists():
        # 删掉基准表不该让这一组失去覆盖：现造一张，不进版本库
        print("  基准表不在，先造（make_big）")
        subprocess.run([PY, str(ROOT / "tests" / "make_big.py"), "50000"],
                       check=True, cwd=str(ROOT))
    import time
    t = time.perf_counter()
    meta = viewport.look(str(big), "明细", "A1:J40", outdir=str(TMP / "shot"))
    dt = time.perf_counter() - t
    ok(meta["rows"]["count"] == 40, "指定 region 时按 region 画", str(meta["rows"]["count"]))
    ok(dt < 3.0, "看一页仍在一秒量级", f"{dt:.2f}s")


# ------------------------------------------------------- 8 列宽溢出预警
def case_width_overflow():
    print("\n=== 8 列宽溢出：图上的 ### 要能在 check 里提前报 ===")
    from exceluse.kit import check

    p = fresh() / "width.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "s"
    ws["A1"] = 0.000267610889          # 14 个字符塞进 8.66 的列
    ws.column_dimensions["A"].width = 8.66
    ws["B1"] = "一长串中文备注文字"      # 文本不会变 ###，不该报
    ws.column_dimensions["B"].width = 6
    ws["C1"] = 1234.5                 # 列够宽，不该报
    ws.column_dimensions["C"].width = 20
    wb.save(p)

    r = check(p, sheet="s", region="A1:C1")
    of = r.get("width_overflow") or {}
    ok(of.get("count") == 1, "只报 1 格（文本不算）", str(of.get("count")))
    ok((of.get("cols") or {}).get("A") == 1, "定位到 A 列", str(of.get("cols")))
    ok(r["ok"] is True, "溢出不改变断言结论：它是显示问题，不是数据错")


def case_overview_geometry():
    """缩略图的三条契约：预算用满、坐标跟图一致、表头不被行边界切。

    这一组是"表头看不清"这条报告逼出来的。原实现传 px_per_pt=1.0，而那个参数
    只缩放行高（列宽走 COL_PX，与它无关），于是 60 行只画出 947px——预算 1500px
    只用了 63%，11pt 的字画成 11px，表头汉字糊成黑点，看起来像被切了一半。
    实际没被切（墨迹上下留白对称），是"画得太小 + 两轴不同比例"。
    """
    print("\n=== 8b 缩略图：预算用满 / 坐标同坐标系 / 表头完整 ===")
    from openpyxl.styles import Alignment, Font

    from PIL import Image

    from exceluse import render

    d = fresh()
    p = d / "ov.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "s"
    ws["A1"] = "某公司 应付账款辅助明细表"
    ws.merge_cells("A1:D1")
    ws.row_dimensions[1].height = 30
    ws.row_dimensions[2].height = 18
    ws.row_dimensions[3].height = 22
    for i, name in enumerate(["序号", "供应商名称", "期初余额", "期末余额"], start=1):
        c = ws.cell(row=3, column=i, value=name)
        c.font = Font(bold=True, size=11)
        c.alignment = Alignment(horizontal="center", vertical="center")
    for r in range(4, 61):
        ws.cell(row=r, column=1, value=r - 3)
        ws.cell(row=r, column=2, value=f"客户{r - 3}号")
        ws.cell(row=r, column=3, value=(r - 3) * 100.5)
        ws.cell(row=r, column=4, value=(r - 3) * 1.5)
    ws.column_dimensions["B"].width = 22
    wb.save(p)

    m = viewport.overview(str(p), "s", outdir=str(d / "shot"))
    h = m["pixels"]["height"]

    # 一、预算要用满。旧版 947/1500 = 63%，字白小了一圈。
    ok(h >= 0.9 * 1500, "1500px 的预算至少用掉 90%", f"{h}/1500")
    ok(m["px_per_row"] >= 20, "每行 ≥20px（旧版 15.78）", str(m["px_per_row"]))

    # 二、两轴必须同一个倍率。列宽按 COL_PX（1.897 基准）算，行高若用 1.0，
    #     图就纵向压扁 53%。断言 px_per_point 已按 scale 换算。
    want = round(render.PX_PER_PT * m["scale"], 3)
    ok(abs(m["px_per_point"] - want) < 0.011,
       "px_per_point = PX_PER_PT × scale（两轴一致）",
       f'{m["px_per_point"]} vs {want}')
    ok(m["scale"] < 1.0, "确实缩放过（1.897 起画、缩进预算）", str(m["scale"]))

    # 三、坐标要跟图片同一坐标系，否则模型按 y 定位会整体偏。
    ys = [v for v in m["rows"]["y_offsets"] if v is not None]
    ok(all(ys[i] <= ys[i + 1] for i in range(len(ys) - 1)), "y_offsets 单调递增")
    ok(ys[-1] < h, "y_offsets 不超过图高", f"max={ys[-1]:.1f} h={h}")

    # 四、表头墨迹必须落在行内，上下都要有留白——这才是"没被切"的证据。
    im = Image.open(m["image"]).convert("RGB")
    y0, y1 = ys[2], ys[3]                     # 第 3 行是表头
    xs = [v for v in m["cols"]["x_offsets"] if v is not None]
    x0, x1 = int(xs[1]) + 8, int(xs[2]) - 8   # 第 2 列中段，避开左右边框
    ink = []
    for y in range(int(y0) + 1, int(y1) - 1):
        dark = sum(1 for x in range(x0, x1) if sum(im.getpixel((x, y))) < 380)
        if dark and dark < 0.8 * (x1 - x0):    # 整行深色 = 边框线，不是字
            ink.append(y)
    ok(bool(ink), "表头行里扫得到墨迹", str(len(ink)))
    if ink:
        ok(ink[0] > y0 and ink[-1] < y1 - 1,
           "表头文字完整落在行内（上下都没被切）",
           f"墨迹 {ink[0]}..{ink[-1]}，行 {y0:.1f}..{y1:.1f}")


def main() -> int:
    case_hidden_col()
    case_scale()
    case_dimension()
    case_align()
    case_rounding()
    case_read_cap()
    case_read_gaps()
    case_insert_cross()
    case_insert_inline()
    case_big_dimension()
    case_width_overflow()
    case_overview_geometry()
    print(f"\n结果：{N_PASS} 通过 / {len(FAILED)} 失败")
    for f in FAILED:
        print("  -", f)
    if not FAILED and TMP.exists():
        shutil.rmtree(TMP, ignore_errors=True)      # 全过就清场；有失败留着现场看图
    return 0 if not FAILED else 1


if __name__ == "__main__":
    sys.exit(main())
