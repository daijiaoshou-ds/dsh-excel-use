# -*- coding: utf-8 -*-
"""出一张 A/B 成本对比图（纯手写 SVG，不依赖 matplotlib）。

  python tests/make_ab_chart.py     ->  docs/assets/ab-cost.svg

数字来自 examples/ 那两次任务的实测：量到 present（交付）那一刻截断，
所以它量的是"做到交付"的成本，不是"这场对话一共花了多少"。
要改数字只改 DATA，图由脚本重画——图上的数不手填。
"""
from __future__ import annotations

import pathlib

ROOT = pathlib.Path(__file__).resolve().parent.parent
OUT = ROOT / "docs" / "assets" / "ab-cost.svg"

# 任务 -> (有工具 M tokens, 无工具 M tokens, 有工具请求数, 无工具请求数)
DATA = {
    "搬运 1049 条往来（18 列）": (5.87, 22.19, 48, 136),
    "核对 7 个科目对到分": (8.54, 13.07, 74, 104),
}

W, H = 900, 340
PAD = 22
LABEL_W = 196          # 左侧任务名那一栏
BAR_X = PAD + LABEL_W
BAR_MAX = 400
RIGHT = BAR_X + BAR_MAX + 40   # 倍数那一列
ROW_H = 104
TOP = 100
BAR_H = 24
GAP = 10

FONT = "system-ui,-apple-system,'Segoe UI','Microsoft YaHei',sans-serif"
INK, MUTED, GRID = "#1f2328", "#57606a", "#d8dee4"


def esc(s: str) -> str:
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def main() -> int:
    worst = max(max(v[0], v[1]) for v in DATA.values())
    scale = BAR_MAX / worst

    p: list[str] = [
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{W}" height="{H}" '
        f'viewBox="0 0 {W} {H}" role="img" '
        f'aria-label="两个任务的交付 token 对比：有工具 vs 无工具">',
        f'<rect width="{W}" height="{H}" fill="#ffffff"/>',
        f'<text x="{PAD}" y="36" font-family="{FONT}" font-size="17" font-weight="600" '
        f'fill="{INK}">同样一道题，有工具 vs 没工具</text>',
        f'<text x="{PAD}" y="59" font-family="{FONT}" font-size="12.5" fill="{MUTED}">'
        f'量到「交付」那一刻为止的总 token。两组任务说明逐字一致，'
        f'只有能不能调工具这一件事不同。</text>',
    ]

    # 图例
    for dx, color, name in ((0, "#2f6feb", "有工具"), (86, "#b8c2cc", "无工具")):
        p.append(f'<rect x="{BAR_X + dx}" y="70" width="12" height="12" rx="2" fill="{color}"/>')
        p.append(f'<text x="{BAR_X + dx + 18}" y="80" font-family="{FONT}" font-size="12" '
                 f'fill="{INK}">{name}</text>')

    for i, (task, (a, b, ra, rb)) in enumerate(DATA.items()):
        y = TOP + i * ROW_H
        mult = b / a
        p.append(f'<text x="{PAD}" y="{y + 18}" font-family="{FONT}" font-size="13.5" '
                 f'font-weight="600" fill="{INK}">{esc(task)}</text>')
        p.append(f'<text x="{PAD}" y="{y + 36}" font-family="{FONT}" font-size="11.5" '
                 f'fill="{MUTED}">请求数 {ra} → {rb}</text>')

        for j, (val, color) in enumerate(((a, "#2f6feb"), (b, "#b8c2cc"))):
            by = y + 46 + j * (BAR_H + GAP)
            w = val * scale
            p.append(f'<rect x="{BAR_X}" y="{by}" width="{w:.1f}" height="{BAR_H}" '
                     f'rx="3" fill="{color}"/>')
            # 数值写在条内右端：永远不会顶出画布
            ink = "#ffffff" if color == "#2f6feb" else INK
            p.append(f'<text x="{BAR_X + w - 9:.1f}" y="{by + BAR_H - 7}" '
                     f'text-anchor="end" font-family="{FONT}" font-size="12.5" '
                     f'font-weight="600" fill="{ink}">{val:.2f}M</text>')

        p.append(f'<text x="{RIGHT}" y="{y + 58}" font-family="{FONT}" font-size="22" '
                 f'font-weight="600" fill="{INK}">{mult:.2f}×</text>')
        p.append(f'<text x="{RIGHT}" y="{y + 76}" font-family="{FONT}" font-size="11" '
                 f'fill="{MUTED}">无工具 / 有工具</text>')

        if i == 0:
            p.append(f'<line x1="{PAD}" y1="{y + ROW_H - 18}" x2="{W - PAD}" '
                     f'y2="{y + ROW_H - 18}" stroke="{GRID}" stroke-width="1"/>')

    p.append(f'<text x="{PAD}" y="{H - 14}" font-family="{FONT}" font-size="11.5" '
             f'fill="{MUTED}">搬运是 1049 行 × 18 列，一次写入吃掉一批，省下的是几十次读改写；'
             f'核对只有七个点，工具几乎不省动作，只把「看结构」从盲试变成看图。</text>')
    p.append("</svg>")

    OUT.parent.mkdir(parents=True, exist_ok=True)
    OUT.write_text("\n".join(p), encoding="utf-8")
    print(f"已生成 {OUT.relative_to(ROOT)}（{OUT.stat().st_size} 字节）")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
