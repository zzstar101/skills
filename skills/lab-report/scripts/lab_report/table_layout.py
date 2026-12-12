"""三线表自适应列宽求解与字符宽度估算（纯算法模块，不依赖 python-docx）。"""

from __future__ import annotations

import re
import unicodedata


def cm_to_twips(cm: float) -> int:
    """与 python-docx `int(Cm(cm).twips)` 完全一致的厘米到 twips 换算。"""
    return int(round(int(cm * 360000) / 635.0))


def display_em(s: str) -> float:
    w = 0.0
    for ch in s:
        if ch == "\u3000":
            w += 1.0
        elif unicodedata.east_asian_width(ch) in ("W", "F"):
            w += 1.0
        elif ch.isascii():
            w += 0.5
        else:
            w += 1.0
    return w


def text_units(s: str, size_pt: float) -> float:
    w = 0.0
    for ch in s:
        if ch == "\u3000" or unicodedata.east_asian_width(ch) in ("W", "F"):
            w += size_pt
        elif ch.isdigit():
            w += size_pt * 0.5
        elif ch in ".,:;'\"":
            w += size_pt * 0.28
        elif ch == "%":
            w += size_pt * 0.83
        elif ch in "-—–":
            w += size_pt * 0.35
        elif ch == "~":
            w += size_pt * 0.5
        elif ch == " ":
            w += size_pt * 0.25
        elif ch == "/":
            w += size_pt * 0.28
        elif ch in "()[]":
            w += size_pt * 0.33
        elif ch.isupper():
            w += size_pt * 0.63
        elif ch.isascii():
            w += size_pt * 0.5
        else:
            w += size_pt
    return w


def unbreakable_units(s: str, size_pt: float) -> float:
    """最长不可断片段宽度（pt）：避免长数字或拉丁词被从中间劈开。"""
    best = 0.0
    cur = ""
    for ch in s:
        if ch == "\u3000" or unicodedata.east_asian_width(ch) in ("W", "F"):
            best = max(best, text_units(cur, size_pt), text_units(ch, size_pt))
            cur = ""
        elif ch in "/ ":
            best = max(best, text_units(cur, size_pt))
            cur = ""
        else:
            cur += ch
    return max(best, text_units(cur, size_pt))


def solve_column_widths(
    rows: list[list[str]],
    total_tw: int,
    size_pt: float,
    margin_tw: int,
) -> tuple[list[int], list[float], bool]:
    """给定表格数据与总可用宽度（twips），返回各列宽（twips）、各列最小不可断宽（pt）与是否溢出。"""
    ncol = max(len(r) for r in rows)
    text_total = total_tw - ncol * 2 * margin_tw
    avail_pt = text_total / 20.0
    need: list[float] = []
    want: list[float] = []
    for c in range(ncol):
        cells = [r[c] for r in rows if c < len(r)]
        n = max(unbreakable_units(v, size_pt) for v in cells) + size_pt * 0.45
        w = max(text_units(v, size_pt) for v in cells) + size_pt * 0.6
        need.append(n)
        want.append(min(max(w, n), avail_pt * 0.60))

    sum_need = sum(need)
    overflow = sum_need > avail_pt
    if overflow:
        widths = [v * avail_pt / sum_need for v in need]
    else:
        widths = list(need)
        gap = avail_pt - sum(widths)
        rest: list[int] = []
        for i in sorted(range(ncol), key=lambda j: want[j] - widths[j]):
            shortfall = want[i] - widths[i]
            if 0.05 < shortfall <= size_pt * 3.2 and shortfall <= gap + 0.05:
                widths[i] += shortfall
                gap -= shortfall
            elif shortfall > 0.05:
                rest.append(i)
        if gap > 0.05 and rest:
            span = sum(want[i] - widths[i] for i in rest) or 1.0
            k = min(1.0, gap / span)
            for i in rest:
                widths[i] += (want[i] - widths[i]) * k
            gap = avail_pt - sum(widths)
        if gap > 0.5:
            tot = sum(widths) or 1.0
            widths = [w + gap * w / tot for w in widths]

    min_tw = cm_to_twips(0.8)
    tw = [max(min_tw, int(round(w / avail_pt * text_total))) for w in widths]
    diff = text_total - sum(tw)
    i = 0
    guard = 0
    while diff != 0 and guard < 400000:
        guard += 1
        j = i % ncol
        step = 1 if diff > 0 else -1
        if tw[j] + step >= min_tw:
            tw[j] += step
            diff -= step
        i += 1
    return [w + 2 * margin_tw for w in tw], need, overflow


def choose_table_layout(rows: list[list[str]], avail_tw: int) -> tuple[float, int, list[int], bool]:
    """根据列数与是否溢出自动选择字号、边距与列宽。"""
    ncol = max(len(r) for r in rows)
    size_pt, margin_tw = (9.0, cm_to_twips(0.06)) if ncol >= 7 else (10.5, 108)
    widths, _need_pt, overflow = solve_column_widths(rows, avail_tw, size_pt, margin_tw)
    downgraded = False
    if overflow:
        size_pt, margin_tw = (8.5, cm_to_twips(0.05))
        widths, _need_pt, _overflow = solve_column_widths(rows, avail_tw, size_pt, margin_tw)
        downgraded = True
    return size_pt, margin_tw, widths, downgraded


def detect_numeric_columns(rows: list[list[str]]) -> list[int]:
    """识别除表头外全部为数字/百分比/区间的列索引（用于设置 noWrap 防数字折断）。"""
    if not rows:
        return []
    ncol = max(len(r) for r in rows)
    return [
        c
        for c in range(ncol)
        if all(re.fullmatch(r"[-+]?[\d.,%~/]+", r[c]) for r in rows[1:] if c < len(r) and r[c].strip())
    ]
