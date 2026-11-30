# -*- coding: utf-8 -*-
"""
比对脚本（无第三方依赖，直接读 OOXML，可被他人重复执行）
  1) 原件缓存值   ← 原始 xlsx
  2) Excel 引擎重算值 ← _work/recalc/ 下的副本（xl_recalc 产出）
  3) 底稿审定数 - TB审定数 = 差异
输出 _work/02_compare.json
"""
import os, re, json, zipfile, sys

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
RC   = os.path.join(BASE, "_work", "recalc")

WP = [  # 科目, 文件, sheet, 行, 期末列, 期初列
    ("短期借款",  "短期借款.xlsx",  "F2001封面", 46, "I", "E"),
    ("应付票据",  "应付票据.xlsx",  "FC封面",    46, "I", "E"),
    ("应付账款",  "应付账款.xlsx",  "FD封面",    52, "I", "E"),
    ("预收款项",  "预收账款.xlsx",  "FE封面",    47, "I", "E"),
    ("应交税费",  "应交税费.xlsx",  "FG封面",    56, "I", "E"),
    ("其他应付款","其他应付款.xlsx","FJ封面",    46, "I", "E"),
    ("管理费用",  "管理费用.xlsx",  "SE-封面",   70, "I", "E"),
]
TB = [
    ("短期借款",  "报出资", 49), ("应付票据", "报出资", 55),
    ("应付账款",  "报出资", 56), ("预收款项", "报出资", 57),
    ("应交税费",  "报出资", 61), ("其他应付款","报出资", 64),
    ("管理费用",  "报出利", 20),
]

NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
RNS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"

_sheet_cache = {}

def sheet_map(z):
    """sheet 名 -> worksheets/sheetN.xml 路径"""
    if z.filename in _sheet_cache:
        return _sheet_cache[z.filename]
    wb = z.read("xl/workbook.xml").decode("utf-8", "ignore")
    rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8", "ignore")
    rid2t = dict(re.findall(r'Id="([^"]+)"[^>]*Target="([^"]+)"', rels))
    m = {}
    for name, rid in re.findall(r'<sheet[^>]*name="([^"]*)"[^>]*r:id="([^"]*)"', wb):
        t = rid2t.get(rid, "")
        t = t.lstrip("/")
        if not t.startswith("xl/"):
            t = "xl/" + t
        m[name.replace("&amp;", "&")] = t
    _sheet_cache[z.filename] = m
    return m

def read_cell(path, sheet, cell):
    """返回单元格缓存数值；非数值返回 None"""
    with zipfile.ZipFile(path) as z:
        sm = sheet_map(z)
        target = sm.get(sheet)
        if target is None:
            raise KeyError(f"{os.path.basename(path)} 无工作表 {sheet}")
        xml = z.read(target).decode("utf-8", "ignore")
    pat = re.compile(r'<c r="%s"(?:\s[^>]*)?>(.*?)</c>' % cell, re.S)
    m = pat.search(xml)
    if not m:
        return None
    body = m.group(1)
    vm = re.search(r"<v>(.*?)</v>", body, re.S)
    if not vm:
        return None
    s = vm.group(1).strip()
    if s == "":
        return None
    try:
        return float(s)
    except ValueError:
        return None

def d(a, b):
    return None if (a is None or b is None) else round(a - b, 6)

def main():
    rows, engine = [], []
    for (name, fn, sh, r, colC, colB), (_, tsh, tr) in zip(WP, TB):
        o_path = os.path.join(BASE, fn)
        r_path = os.path.join(RC, fn)
        o_tb   = os.path.join(BASE, "TB审定数.xlsx")
        r_tb   = os.path.join(RC, "TB审定数.xlsx")

        wpe_o, wpb_o = read_cell(o_path, sh, f"{colC}{r}"), read_cell(o_path, sh, f"{colB}{r}")
        wpe_r, wpb_r = read_cell(r_path, sh, f"{colC}{r}"), read_cell(r_path, sh, f"{colB}{r}")
        tbe_o, tbb_o = read_cell(o_tb, tsh, f"C{tr}"), read_cell(o_tb, tsh, f"D{tr}")
        tbe_r, tbb_r = read_cell(r_tb, tsh, f"C{tr}"), read_cell(r_tb, tsh, f"D{tr}")

        rows.append(dict(
            科目=name, 底稿文件=fn, 底稿位置=f"{sh}!{colC}{r}",
            底稿期初位置=f"{sh}!{colB}{r}",
            底稿期末=wpe_r, 底稿期初=wpb_r,
            TB位置=f"{tsh}!C{tr}", TB期初位置=f"{tsh}!D{tr}",
            TB期末=tbe_r, TB期初=tbb_r,
            期末差异=d(wpe_r, tbe_r), 期初差异=d(wpb_r, tbb_r),
        ))
        engine.append(dict(
            科目=name,
            底稿期末_缓存=wpe_o, 底稿期末_重算=wpe_r,
            底稿期初_缓存=wpb_o, 底稿期初_重算=wpb_r,
            TB期末_缓存=tbe_o, TB期末_重算=tbe_r,
            TB期初_缓存=tbb_o, TB期初_重算=tbb_r,
            一致=all(abs((a or 0) - (b or 0)) < 1e-6 for a, b in
                    [(wpe_o, wpe_r), (wpb_o, wpb_r), (tbe_o, tbe_r), (tbb_o, tbb_r)]),
        ))

    with open(os.path.join(BASE, "_work", "02_compare.json"), "w", encoding="utf-8") as f:
        json.dump(dict(comparison=rows, engine_check=engine), f, ensure_ascii=False, indent=1)
    for r in rows:
        print(f"{r['科目']:<6} 底稿={r['底稿期末']!r:>22}  TB={r['TB期末']!r:>22}  期末差异={r['期末差异']!r:>12}  期初差异={r['期初差异']!r:>12}")
    print("引擎一致性:", all(e["一致"] for e in engine))

if __name__ == "__main__":
    main()
