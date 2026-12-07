# -*- coding: utf-8 -*-
"""xl_find：这个数（或这段字）在不在这、落在哪。

**它是探针，不是主力。** 它回答「有这个东西、在这几个格子」，不回答「这张表在讲
什么」——结构、口径、层级仍然要靠 `xl_look` 和 `xl_read(as="headers")`。把命中
当成结构线索（"这个数出现在 L 列，所以 L 列是科目"）是在从巧合里读结构。

为什么单开一个工具：审计/核对里最高频的动作是「这个数在哪」。`xl_sql` 要求先知道
sheet，`xl_read` 要求先知道 region，两样都不知道时就只能写脚本扫全库（实测有人
为此写了 80 行 openpyxl 遍历）。

**只列候选，不下结论。** 拿"答案"当搜索键去扫表，是核对里最容易自证的动作：
命中不等于对上——同一笔金额可能在报表、附注、试算、底稿里各出现一次，也可能一次
都不出现（那才是真差异）。所以每一处都给 `表!格` + 同行左侧标签，让"命中几处、
各自在哪"本身成为证据。

读法用 `sheetfast`（自己的 OOXML 解析），不用 openpyxl：几份真实底稿的 autoFilter
是坏的，openpyxl 解析到那张表就抛 ValueError，而 autoFilter 跟"这个数在哪"毫无
关系。坏表不该让整个扫描失败，也不该被静默跳过。
"""
from __future__ import annotations

import math
import pathlib

from openpyxl.utils import get_column_letter

from .sheetfast import FastBook

MAX_SHEET_CELLS = 400_000       # 单表上限（行×列），超了不扫，进 skipped
MAX_TOTAL_CELLS = 8_000_000     # 单次扫描总上限（约 38 秒）：没有索引，是线性扫
MAX_QUERIES = 50                # 一次最多查多少个值
_LABEL_MAX = 40
_TOUCH = 0.5                    # 存命中上限 = max_hits × 这个倍数，防止爆内存


def _num(v):
    """能当数字用的就返回 float，否则 None。千分位、不间断空格都容忍。"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        s = v.strip().replace(",", "").replace("\u00a0", "")
        if not s:
            return None
        try:
            return float(s)
        except ValueError:
            return None
    return None


def _label_of(cells: dict, r: int, c: int) -> str | None:
    """同行左侧最近的一段文字。

    只往左找：报表的行标签在左边，列标签在上方。往右找会把数值旁的备注当成
    标签，反而更像"对上了"。找不到就是 None，不编。
    """
    for j in range(c - 1, 0, -1):
        cell = cells.get((r, j))
        if cell is None:
            continue
        raw = cell.raw
        if isinstance(raw, str) and raw.strip():
            # 数字串不算标签：左边一格是 0 的那种表很多，返回「← 0」不如不给
            if _num(raw) is not None:
                continue
            return raw.strip().replace("\n", " ")[:_LABEL_MAX]
    return None


def find(files, value, sheet: str | None = None,
         tolerance: float = 0.005, max_hits: int = 20) -> dict:
    """在 files 里找 value（可以是一批值）。

    数值按 |差| ≤ tolerance；文本按子串包含。**一次扫描查完所有值**——
    逐个查要把整本表重新解析一遍，7 个值就是 7 倍时间。
    """
    queries = list(value) if isinstance(value, (list, tuple)) else [value]
    if not queries:
        raise ValueError("value 不能为空")
    if len(queries) > MAX_QUERIES:
        raise ValueError(f"一次最多查 {MAX_QUERIES} 个值（给了 {len(queries)} 个），"
                         "分成几批，或把范围缩小到某几个 sheet")

    # 把查询分成「数值」和「文本」两组，各自用最快的匹配方式
    tol = float(tolerance)
    cents: dict[int, list[tuple[int, float]]] = {}
    texts: list[tuple[int, str]] = []
    kinds: list[str] = []
    for i, q in enumerate(queries):
        n = _num(q)
        if n is not None:
            kinds.append("num")
            cents.setdefault(int(round(n * 100)), []).append((i, n))
        else:
            kinds.append("text")
            texts.append((i, str(q)))
    # 容差换算成「分」的窗口：±0.005 就是相邻 1 分，自己给更大容差时窗口跟着放宽
    win = int(math.ceil(abs(tol) * 100)) + 1

    cap = max(1, int(max_hits))
    store_cap = cap * _TOUCH
    hits: list[list[dict]] = [[] for _ in queries]
    overflow = [False] * len(queries)
    skipped: list[dict] = []
    partial: list[dict] = []
    scanned = {"files": 0, "sheets": 0, "cells": 0}
    stopped = False

    for fp in files:
        path = pathlib.Path(fp)
        try:
            book = FastBook(path)
        except Exception as exc:                        # noqa: BLE001
            skipped.append({"file": path.name, "sheet": None,
                            "why": f"打不开：{type(exc).__name__}: {str(exc)[:60]}"})
            continue
        scanned["files"] += 1
        try:
            for meta in book.sheets_meta():
                if stopped:
                    break
                name = meta["name"]
                if sheet and name != sheet:
                    continue
                try:
                    sh = book.sheet(name)
                    nrow, _ncol = sh.extent()
                    scanned["sheets"] += 1
                    got = 0
                    for _r1, _r2, cells in sh.iter_cells(1, max(nrow, 1)):
                        scanned["cells"] += len(cells)
                        if scanned["cells"] > MAX_TOTAL_CELLS:
                            stopped = True
                            break
                        got += len(cells)
                        for (r, c), cell in cells.items():
                            raw = cell.raw
                            if raw is None or raw == "":
                                continue
                            matched: list[tuple[int, object]] = []
                            n = _num(raw) if cents else None
                            if n is not None:
                                base = int(round(n * 100))
                                for off in range(-win, win + 1):
                                    for idx, tgt in cents.get(base + off, ()):
                                        if abs(n - tgt) <= tol + 1e-12:
                                            matched.append((idx, round(n, 6)))
                            if texts and isinstance(raw, str):
                                for idx, s in texts:
                                    if s in raw:
                                        matched.append((idx, raw))
                            if not matched:
                                continue
                            label = None                      # 同一格只算一次左侧标签
                            for idx, shown in matched:
                                if len(hits[idx]) >= store_cap:
                                    overflow[idx] = True
                                    continue
                                if label is None:
                                    label = _label_of(cells, r, c)
                                hits[idx].append({
                                    "file": path.name,
                                    "sheet": name,
                                    "cell": f"{get_column_letter(c)}{r}",
                                    "value": shown,
                                    "label": label,
                                })
                        # 上限按"真的扫了多少格"算，不按 dimension 的行×列算。
                        # 后者会被残留格式撑爆：977 行 × 16366 列 = 1600 万，
                        # 而真实内容只有 1.7 万格——按面积判会把整张表跳过不扫。
                        if got >= MAX_SHEET_CELLS:
                            partial.append({
                                "file": path.name, "sheet": name,
                                "why": f"只扫到第 {_r2} 行（已扫 {got:,} 格，"
                                       f"到单表上限 {MAX_SHEET_CELLS:,}），后面的行没扫"})
                            break
                    if stopped:
                        break
                except Exception as exc:                    # noqa: BLE001
                    # 一张表读不动不该让整个扫描失败——但要报出来，不静默少扫。
                    skipped.append({"file": path.name, "sheet": name,
                                    "why": f"读不动：{type(exc).__name__}: {str(exc)[:60]}"})
                    continue
        finally:
            book.zf.close()

    results = []
    for i, q in enumerate(queries):
        item = {"query": q, "kind": kinds[i], "hit_count": len(hits[i]),
                "hits": hits[i][:cap]}
        if len(hits[i]) > cap or overflow[i]:
            item["truncated"] = True
        if kinds[i] == "num" and abs(_num(q)) < 1e-9:
            item["note"] = "你找的是 0：整本表的空格都会被命中，结果基本无意义"
        results.append(item)

    out = {"scanned": scanned, "query_count": len(queries), "results": results}
    if len(queries) > 1:
        out["note"] = (f"一次扫描查完 {len(queries)} 个值；逐个查要把表重新解析 "
                       f"{len(queries)} 遍")
    if stopped:
        # 说清楚"扫到一半停了"，别让半份结果看着像全份
        out["stopped"] = (f"已扫 {scanned['cells']:,} 格，到达单次上限 "
                          f"{MAX_TOTAL_CELLS:,}（约 38 秒），结果不完整；"
                          "先用 xl_sheets 缩到几本，或用 sheet= 限定表名")
    if skipped:
        out["skipped"] = skipped
    if partial:
        out["partial"] = partial
        out["partial_note"] = ("这些表只扫了一部分，命中数不代表全表——"
                               "要提高上限或缩小范围，用 sheet= 指定表名")
    return out
