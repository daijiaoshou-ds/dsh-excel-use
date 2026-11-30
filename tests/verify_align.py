# -*- coding: utf-8 -*-
"""对齐诊断的判据验证。

只验"能不能查出来"，不验"该不该合并"——后者是人的判断，工具不给结论。
六条判据：多层表头成路径、同名不同义、全角/半角、目标缺口、表头给错的提示、
列序一致（能不能按位置直接竖接）。
"""
from __future__ import annotations

import pathlib
import shutil
import sys

ROOT = pathlib.Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "py"))

from openpyxl import Workbook                       # noqa: E402

from exceluse import align                          # noqa: E402

TMP = ROOT / "tests" / "_tmp_align"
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
    if TMP.exists():
        shutil.rmtree(TMP)
    TMP.mkdir(parents=True)
    return TMP


def two_layer(path: pathlib.Path, hyphen: str = "-", swap: bool = False):
    """两层表头：第 1 行是两个合并分组，第 2 行是子列名。

    『1年以内』会在"期初数"和"期末数"下各出现一次——同名不同义的最小复现。
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "s"
    ws["A1"] = "期初数"
    ws.merge_cells("A1:D1")
    ws["E1"] = "期末数"
    ws.merge_cells("E1:H1")
    left = ["外币", "本币", "1年以内", f"1{hyphen}2年"]
    right = ["外币", "本币", "1年以内", f"1{hyphen}2年"]
    if swap:                       # 同一个集合，换顺序：路径集合相同、列序不同
        left = ["本币", "外币", f"1{hyphen}2年", "1年以内"]
    for i, name in enumerate(left):
        ws.cell(row=2, column=1 + i, value=name)
    for i, name in enumerate(right):
        ws.cell(row=2, column=5 + i, value=name)
    wb.save(path)
    return path


def flat(path: pathlib.Path, cols: list[str]):
    wb = Workbook()
    ws = wb.active
    ws.title = "s"
    for i, name in enumerate(cols):
        ws.cell(row=1, column=1 + i, value=name)
    wb.save(path)
    return path


def main() -> int:
    fresh()

    a = two_layer(TMP / "a.xlsx")
    b = two_layer(TMP / "b.xlsx", hyphen="－")        # 全角连字符
    c = flat(TMP / "c.xlsx", ["主体", "客户名称", "原币", "人民币余额"])

    print("\n=== 1 多层表头 -> 列路径 ===")
    ca = align.read_container(a, "s", header_row=1, header_rows=2)
    paths = [p["path"] for p in ca["paths"]]
    ok(paths[0] == "期初数 / 外币", "第 1 列路径带分组", str(paths[0]))
    ok(paths[2] == "期初数 / 1年以内", "合并块内的列取到组名", str(paths[2]))
    ok(paths[6] == "期末数 / 1年以内", "同一名字落在另一个分组", str(paths[6]))
    ok(len(ca["paths"]) == 8, "列数为 8", str(len(ca["paths"])))

    print("\n=== 2 同名不同义（attention 那条）===")
    amb = align.align([ca, align.read_container(b, "s", 1, 2)])["ambiguity"]
    names = {x["leaf"] for x in amb}
    ok("1年以内" in names, "1年以内 被标为歧义", str(names))
    hit = next((x for x in amb if x["leaf"] == "1年以内"), None)
    ok(hit and len(hit["paths"]) == 2, "它对应两条不同路径", str(hit and hit["paths"]))
    ok(hit and all(("期初" in x["path"]) or ("期末" in x["path"]) for x in hit["paths"]),
       "两条路径分别落在期初/期末")
    ok(hit and all("samples" in x for x in hit["paths"]), "每条路径都带了样本值",
       str(hit and hit["paths"][:1]))

    print("\n=== 3 全角/半角归一化 ===")
    cb = align.read_container(b, "s", 1, 2)
    pair = align.align([ca, cb])["pairs"][0]
    ok(pair["same_path"] == 8, "全角 1－2年 与半角 1-2年 算同一条路径",
       f"same_path={pair['same_path']}")
    ok(pair["order_identical"] is True, "列序一致")

    print("\n=== 4 目标容器独有的列 ===")
    cc = align.read_container(c, "s", 1, 1)
    into = align.align([ca, cc], into=2)["into"]
    tiers = {r["path"]: r["tier"] for r in into["cols"]}
    ok(tiers.get("主体") == "none", "主体 在源侧完全没有", str(tiers.get("主体")))
    ok(tiers.get("人民币余额") == "none", "人民币余额 也没有", str(tiers.get("人民币余额")))
    ok(all(r["tier"] in ("exact", "leaf", "fuzzy", "none") for r in into["cols"]),
       "档位只有 four 种")

    print("\n=== 5 表头给错的提示 ===")
    wrong = align.read_container(a, "s", header_row=1, header_rows=1)
    ok(wrong["header_hint"] is not None, "给出提示", str(wrong["header_hint"]))
    ok("表头" in (wrong["header_hint"] or ""), "提示指向表头行")

    print("\n=== 6 列序不一致要能查出来 ===")
    d = two_layer(TMP / "d.xlsx", swap=True)
    cd = align.read_container(d, "s", 1, 2)
    pair2 = align.align([ca, cd])["pairs"][0]
    ok(pair2["order_identical"] is False, "换过列序 -> order_identical=False")
    ok(pair2["same_path"] == 8, "但路径集合仍然相同")

    print("\n=== 7 一边独有 ===")
    e = flat(TMP / "e.xlsx", ["外币", "金额", "备注"])
    ce = align.read_container(e, "s", 1, 1)
    p3 = align.align([cc, ce])["pairs"][0]
    ok(p3["only_a_total"] == 4, "a 侧 4 列全独有", str(len(p3["only_a"])))
    ok(all("samples" in x for x in p3["only_a"]), "差异列带样本值",
       str(p3["only_a"][:1]))
    ok(p3["only_b_total"] == 3, "b 侧 3 列全独有", str(p3["only_b"]))

    print(f"\n结果：{N_PASS} 通过 / {len(FAILED)} 失败")
    for f in FAILED:
        print("  -", f)
    if not FAILED and TMP.exists():
        shutil.rmtree(TMP, ignore_errors=True)
    return 0 if not FAILED else 1


if __name__ == "__main__":
    sys.exit(main())
