"""PDF 转换、PyMuPDF 几何提取与分项排版自检器。"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path

from .config import ReportConfig
from .constants import (
    BIG_TITLES,
    DEFAULT_MARGIN_LR_CM,
    DEFAULT_MARGIN_TB_CM,
    DEFAULT_TABLE_TOTAL_TW,
    FIG_MAX_H_CM,
)
from .env import BuildError, convert_docx_to_pdf, log, norm_key
from .manifest import BuildManifest, TableRecord

WIDTH_LADDER = (14.2, 13.0, 12.0)


@dataclass(frozen=True)
class TextLine:
    x0: float
    x1: float
    y: float
    text: str
    size: float


@dataclass
class PageLayout:
    number: int
    images: list[tuple[float, float, float, float]] = field(default_factory=list)
    texts: list[TextLine] = field(default_factory=list)
    maxx: float = 0.0
    fonts: list[str] = field(default_factory=list)
    hlines: list[tuple[float, float, float]] = field(default_factory=list)
    vlines: list[tuple[float, float, float]] = field(default_factory=list)


@dataclass
class PdfLayout:
    pages: int
    width: float
    height: float
    sheets: list[PageLayout]


@dataclass
class CheckResult:
    pdf_path: Path | None = None
    pages: int = 0
    problems: list[str] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    forced_breaks: set[str] = field(default_factory=set)
    shrink: dict[str, float] = field(default_factory=dict)
    gaps: list[tuple[int, float]] = field(default_factory=list)


def extract_pdf_layout(pdf_path: Path, out_dir: Path) -> PdfLayout:
    """使用 PyMuPDF 直接逐页导出 PNG 并提取几何元素（不再拉起字符串子进程）。"""
    try:
        import fitz
    except Exception as exc:
        raise BuildError(f"无法导入 PyMuPDF (fitz)，请确认已安装 PyMuPDF：{exc}") from exc

    sheets: list[PageLayout] = []
    with fitz.open(str(pdf_path)) as doc:
        page_w, page_h = float(doc[0].rect.width), float(doc[0].rect.height)
        for i, page in enumerate(doc):
            pix = page.get_pixmap(dpi=110)
            pix.save(str(out_dir / f"page-{i + 1:02d}.png"))

            info = PageLayout(number=i + 1)
            for b in page.get_text("dict")["blocks"]:
                if b["type"] == 1:
                    bb = b["bbox"]
                    info.images.append((round(bb[0], 1), round(bb[1], 1), round(bb[2], 1), round(bb[3], 1)))
                else:
                    for ln in b["lines"]:
                        spans = ln["spans"]
                        for sp in spans:
                            info.fonts.append(sp["font"])
                        txt = "".join(sp["text"] for sp in spans)
                        lb = ln["bbox"]
                        info.texts.append(
                            TextLine(
                                x0=round(lb[0], 1),
                                x1=round(lb[2], 1),
                                y=round(lb[1], 1),
                                text=txt,
                                size=round(max(sp["size"] for sp in spans), 1),
                            )
                        )
            for dr in page.get_drawings():
                r = dr["rect"]
                if r.height < 2.5 and r.width > 15:
                    info.hlines.append((round(r.x0, 1), round(r.x1, 1), round(r.y0, 1)))
                elif r.width < 2.5:
                    info.vlines.append((round(r.x0, 1), round(r.y0, 1), round(r.y1, 1)))
                info.maxx = max(info.maxx, round(r.x1, 1))
            sheets.append(info)
        return PdfLayout(pages=doc.page_count, width=page_w, height=page_h, sheets=sheets)


def check_blank_pages(pdf: PdfLayout) -> list[str]:
    problems: list[str] = []
    for s in pdf.sheets:
        non_empty_text = "".join(t.text.strip() for t in s.texts)
        if not non_empty_text and not s.images:
            problems.append(f"p{s.number} 为空白页（无文字也无图片）")
    return problems


def check_image_bounds(
    pdf: PdfLayout,
    *,
    total_tw: int,
    margin_l: float,
    margin_t: float,
    margin_b: float,
) -> list[str]:
    log("── 自检：图片位置 ──")
    problems: list[str] = []
    cell_r = margin_l + total_tw * 0.05 - 5.4
    for s in pdf.sheets:
        for x0, y0, x1, y1 in s.images:
            flag = ""
            if x1 > cell_r + 4:
                problems.append(f"p{s.number} 图片右边越界：x1={x1} > {cell_r:.0f}")
                flag = " ← 越界"
            if y1 > pdf.height - margin_b + 3 or y0 < margin_t - 3:
                problems.append(f"p{s.number} 图片纵向越界：{y0}~{y1}")
                flag += " ← 纵向越界"
            log(f"  p{s.number:>2}  图 {x1 - x0:6.1f}×{y1 - y0:6.1f}pt  x[{x0:.0f},{x1:.0f}] y[{y0:.0f},{y1:.0f}]{flag}")
    return problems


def check_cover_underlines(pdf: PdfLayout, *, expected_ul: int, margin_l: float) -> list[str]:
    log("── 自检：封面下划线 ──")
    problems: list[str] = []
    if not pdf.sheets:
        return problems
    rows: dict[int, tuple[float, float]] = {}
    for x0, x1, y in pdf.sheets[0].hlines:
        if x0 > margin_l + 10 and (x1 - x0) < pdf.width * 0.75:
            k = round(y)
            lo, hi = rows.get(k, (x0, x1))
            rows[k] = (min(lo, x0), max(hi, x1))
    for y in sorted(rows):
        lo, hi = rows[y]
        log(f"  下划线 x[{lo:.1f} → {hi:.1f}] y={y}  长度 {hi - lo:.1f}pt")
    ends = [hi for lo, hi in rows.values() if hi - lo > 30]
    if len(ends) >= 2:
        spread = max(ends) - min(ends)
        log(f"  下划线 {len(ends)} 条，右端散布 {spread:.1f}pt")
        if spread > 2.5:
            problems.append(f"封面下划线右端不齐（差 {spread:.1f}pt）")
    elif expected_ul and len(ends) < expected_ul:
        problems.append(f"封面下划线只识别到 {len(ends)} 条（应为 {expected_ul} 条）")
    return problems


def check_fonts(pdf: PdfLayout) -> tuple[list[str], list[str]]:
    log("── 自检：字体 ──")
    problems: list[str] = []
    notes: list[str] = []
    fonts = sorted({f for s in pdf.sheets for f in s.fonts})
    log("  " + "、".join(fonts))
    for f in fonts:
        if re.search(r"DejaVu|Noto Sans CJK.*not|missing", f, re.I):
            problems.append(f"疑似字体回退：{f}")
    if not any(re.search(r"SimSun|SimSong|Songti", f, re.I) for f in fonts):
        notes.append("PDF 中未出现 SimSun/宋体，LibreOffice 使用了替代字体（页数与留白仅供参照）")
    return problems, notes


def check_text_and_captions(
    pdf: PdfLayout,
    cfg: ReportConfig,
    manifest: BuildManifest | None,
    *,
    applied_shrink: dict[str, float],
    margin_r: float,
    margin_b: float,
) -> tuple[list[str], set[str], dict[str, float]]:
    log("── 自检：标题-内容是否同页、文本框是否越界 ──")
    problems: list[str] = []
    fixes: set[str] = set()
    shrink: dict[str, float] = {}
    nat = manifest.fig_nat if manifest else {}
    right_limit = pdf.width - margin_r + 14

    for s in pdf.sheets:
        for t in s.texts:
            if t.x1 > right_limit:
                problems.append(f"p{s.number} 文本越右边界：x1={t.x1:.0f} 「{t.text[:18]}」")

    for i, s in enumerate(pdf.sheets):
        txts = s.texts
        for t in txts:
            if t.text.strip() in BIG_TITLES.values():
                body_below = [x for x in txts if x.y > t.y + 6 and len(x.text.strip()) >= 15]
                if not body_below:
                    log(f"  ! p{s.number} 大标题「{t.text.strip()}」停在页底（仅提示）")
        for t in txts:
            stripped = t.text.strip()
            if cfg.fig_num_re.match(stripped) and t.size <= 11.2:
                above = [b for b in s.images if b[3] <= t.y + 4 and t.y - b[3] < 90]
                if not above:
                    where = f"p{pdf.sheets[i - 1].number} 底部有图" if i and pdf.sheets[i - 1].images else "上方没有图片"
                    problems.append(f"p{s.number} 图题「{t.text[:16]}」与图分离（{where}）")
                    key = norm_key(t.text)
                    fixed = False
                    if i and key in nat:
                        prev_imgs = pdf.sheets[i - 1].images
                        if prev_imgs:
                            b = prev_imgs[-1]
                            nat_w, ratio = nat[key]
                            cur_w = applied_shrink.get(key, nat_w)
                            # 预留图后距(4pt) + 图题前距(10pt) + 行高(~15pt) + 图题后距(12pt) + 单元格底边距缓冲(~7pt)
                            max_h_pt = (pdf.height - margin_b) - b[1] - 48
                            w_just = round((max_h_pt / 72 * 2.54) / ratio, 2)
                            if 10.5 <= w_just < cur_w - 0.05:
                                shrink[key] = w_just
                                log(f"    ↑ 「{t.text[:16]}」缩到 {w_just:.2f}cm 可与图题留在 p{pdf.sheets[i - 1].number}")
                                fixed = True
                    if not fixed:
                        fixes.add(key)
            if cfg.tab_num_re.match(stripped) and t.size <= 11.2:
                below = [x for x in txts if x.y > t.y + 2 and x.y - t.y < 40]
                if not below:
                    problems.append(f"p{s.number} 表题「{t.text[:16]}」下方没有表格内容（可能跨页分离）")
                    fixes.add(norm_key(t.text))
    return problems, fixes, shrink


def check_caption_completeness(
    pdf: PdfLayout,
    cfg: ReportConfig,
    manifest: BuildManifest | None,
    *,
    expect_fig: int | None,
    expect_tab: int | None,
) -> tuple[list[str], set[str]]:
    log("── 自检：图表齐全性 ──")
    problems: list[str] = []
    fixes: set[str] = set()
    seen_fig: set[int] = set()
    seen_tab: set[int] = set()
    for s in pdf.sheets:
        for t in s.texts:
            m = cfg.fig_num_re.match(t.text.strip())
            if m:
                seen_fig.add(int(m.group(1)))
            m = cfg.tab_num_re.match(t.text.strip())
            if m:
                seen_tab.add(int(m.group(1)))

    ef = expect_fig if expect_fig is not None else (manifest.n_fig if manifest else 0)
    et = expect_tab if expect_tab is not None else (manifest.n_tab if manifest else 0)
    miss_fig = [i for i in range(1, ef + 1) if i not in seen_fig] if ef else []
    miss_tab = [i for i in range(1, et + 1) if i not in seen_tab] if et else []
    log(f"  图题命中 {len(seen_fig)}/{ef} {sorted(seen_fig)}，表题命中 {len(seen_tab)}/{et} {sorted(seen_tab)}")
    if miss_fig:
        problems.append(f"缺图题：编号 {miss_fig}（PDF 中未找到）")
    if miss_tab:
        problems.append(f"缺表题：编号 {miss_tab}（PDF 中未找到）")
        for tb in (manifest.tables if manifest else []):
            m = cfg.tab_num_re.match(tb.cap.strip())
            if m and int(m.group(1)) in miss_tab:
                fixes.add(tb.key)
    if (ef or et) and not miss_fig and not miss_tab:
        log(f"  ✔ {ef} 图 {et} 表全部命中")
    return problems, fixes


def _table_rules(sheet: PageLayout) -> list[tuple[float, float, float]]:
    return sorted(
        (h[2], h[0], h[1])
        for h in sheet.hlines
        if 280.0 <= h[1] - h[0] <= 430.0 and h[0] > 82.0
    )


def _cap_lines(sheet: PageLayout, tab_num_re: re.Pattern[str]) -> list[tuple[float, int, str]]:
    out: list[tuple[float, int, str]] = []
    for t in sheet.texts:
        m = tab_num_re.match(t.text.strip())
        if m and t.size <= 11.2:
            out.append((t.y, int(m.group(1)), t.text))
    return sorted(out)


def _row_bases(sheet: PageLayout, y0: float, y1: float) -> list[float]:
    buckets: dict[int, set[int]] = {}
    for t in sheet.texts:
        if y0 <= t.y <= y1:
            buckets.setdefault(round(t.y / 3.0), set()).add(round(t.x0 / 3.0))
    ks = sorted(k for k, cols in buckets.items() if len(cols) >= 3)
    merged: list[int] = []
    for k in ks:
        if merged and k - merged[-1] <= 2:
            continue
        merged.append(k)
    return [k * 3.0 for k in merged]


def _base_text(sheet: PageLayout, ybase: float) -> str:
    cells = [t for t in sheet.texts if abs(t.y - ybase) <= 3.5]
    cells.sort(key=lambda t: t.x0)
    return norm_key("".join(t.text for t in cells))


def _find_broken_numbers(lines: list[TextLine], rows: list[list[str]]) -> list[str]:
    by_x: dict[int, list[TextLine]] = {}
    for t in lines:
        by_x.setdefault(round(t.x0 / 3.0), []).append(t)
    known = {norm_key(v) for r in rows for v in r if v.strip()}
    breaks: list[str] = []
    for group in by_x.values():
        group.sort(key=lambda t: t.y)
        for a, b2 in zip(group, group[1:]):
            ga, gb = a.text.rstrip(), b2.text.lstrip()
            if not ga or not gb:
                continue
            if ga[-1] not in "0123456789.,%~" or gb[0] not in "0123456789.,":
                continue
            if not 0 < b2.y - a.y < 16.0:
                continue
            ka, kab = norm_key(ga), norm_key(ga + gb)
            if kab in known and ka not in known:
                breaks.append((ga + "⏎" + gb)[:26])
    return breaks


def check_tables_layout(
    pdf: PdfLayout,
    cfg: ReportConfig,
    manifest: BuildManifest | None,
    *,
    margin_t: float,
    margin_b: float,
) -> tuple[list[str], set[str]]:
    log("── 自检：表格跨页、表头重复、数字折断 ──")
    problems: list[str] = []
    fixes: set[str] = set()
    tables: list[TableRecord] = manifest.tables if manifest else []
    page_bottom = pdf.height - margin_b

    for idx, tb in enumerate(tables):
        short = tb.cap[:18]
        m = cfg.tab_num_re.match(tb.cap.strip())
        tno = int(m.group(1)) if m else idx + 1
        pno: int | None = None
        ycap: float | None = None
        for i, sheet in enumerate(pdf.sheets):
            for y, n_, _t in _cap_lines(sheet, cfg.tab_num_re):
                if n_ == tno:
                    pno, ycap = i, y
                    break
            if pno is not None:
                break
        if pno is None or ycap is None:
            problems.append(f"表「{short}」的题注在 PDF 中找不到，无法判定版式")
            continue

        rules = [r for r in _table_rules(pdf.sheets[pno]) if r[0] > ycap + 1]
        if not rules:
            problems.append(f"p{pno + 1} 表「{short}」下方没有表格内容（题注与表分离）")
            fixes.add(tb.key)
            continue

        next_cap = [y for y, _n, _t in _cap_lines(pdf.sheets[pno], cfg.tab_num_re) if y > ycap + 1]
        lim = next_cap[0] if next_cap else page_bottom
        own_rules = [r for r in rules if r[0] < lim]
        split = len(own_rules) < 3
        top_y = own_rules[0][0] if own_rules else rules[0][0]
        last_y = own_rules[-1][0] if own_rules else rules[-1][0]

        band0, band1 = top_y - 8, (page_bottom if split else last_y + 6)
        lines = [t for t in pdf.sheets[pno].texts if band0 <= t.y <= band1]
        breaks = _find_broken_numbers(lines, tb.rows)

        status: list[str] = []
        if split:
            n_left = max(0, len(_row_bases(pdf.sheets[pno], top_y + 4, last_y)) - 1)
            status.append(f"跨页 p{pno + 1}/{pno + 2}（本页数据行 {n_left}）")
            nxt = pdf.sheets[pno + 1] if pno + 1 < len(pdf.sheets) else None
            if nxt is not None:
                tops = _row_bases(nxt, margin_t, margin_t + 120)
                hdr = norm_key("".join(tb.rows[0]))
                status.append("表头已重复" if (tops and _base_text(nxt, tops[0]) == hdr) else "表头未重复")
            if tb.keep:
                fixes.add(tb.key)
                problems.append(f"表「{short}」跨页（p{pno + 1}→p{pno + 2}）")
        else:
            status.append("未跨页")

        if breaks:
            problems.append(f"表「{short}」有 {len(breaks)} 处数字折断：" + "；".join(breaks[:4]))
            status.append(f"数字折断 {len(breaks)} 处")
        else:
            status.append("数字未折断")
        log(f"  表 {tb.cap[:8]:<9} {tb.nrows}×{tb.ncol:<2} {tb.size:.1f}pt  " + " / ".join(status))
    return problems, fixes


def check_page_gaps(
    pdf: PdfLayout,
    cfg: ReportConfig,
    manifest: BuildManifest | None,
    *,
    margin_t: float,
    margin_b: float,
) -> tuple[list[tuple[int, float]], dict[str, float], list[str]]:
    log("── 自检：页内大块空白 ──")
    gaps: list[tuple[int, float]] = []
    shrink: dict[str, float] = {}
    notes: list[str] = []
    nat = manifest.fig_nat if manifest else {}

    cap_allow, slack = 24.0, 2.0
    soft_cm = 12.0
    soft = soft_cm / 2.54 * 72
    w_min_cm = WIDTH_LADDER[-1]

    for idx, s in enumerate(pdf.sheets):
        ys = [t.y for t in s.texts] + [b[3] for b in s.images]
        if not ys or idx == len(pdf.sheets) - 1:
            continue
        gap = pdf.height - margin_b - max(ys)
        if gap <= 120:
            continue
        if gap > soft:
            gaps.append((s.number, gap))
            log(f"  p{s.number} 底部空白 {gap:.0f}pt = {gap / 72 * 2.54:.1f}cm（> {soft_cm:g}cm）")
        else:
            log(f"  p{s.number} 底部空白 {gap:.0f}pt = {gap / 72 * 2.54:.1f}cm（正常留白）")
        handled = False
        if gap > soft and idx + 1 < len(pdf.sheets):
            nxt = pdf.sheets[idx + 1]
            head = [b for b in nxt.images if b[1] <= margin_t + 8]
            if head:
                b = head[0]
                img_h = b[3] - b[1]
                cap = next(
                    (
                        t.text
                        for t in sorted(nxt.texts, key=lambda v: v.y)
                        if cfg.fig_num_re.match(t.text.strip()) and t.y > b[3] - 6
                    ),
                    None,
                )
                if cap:
                    handled = True
                    key = norm_key(cap)
                    if img_h + cap_allow <= gap + 2:
                        log("    ↑ 图本身放得下，受 keep-with-next 影响，留待下遍观察")
                    elif key in nat:
                        _bw, ratio = nat[key]
                        fit_w = None
                        for w in WIDTH_LADDER[1:]:
                            h = min(ratio * w, FIG_MAX_H_CM)
                            if h / 2.54 * 72 + cap_allow + slack <= gap:
                                fit_w = w
                                break
                        if fit_w is not None:
                            shrink[key] = fit_w
                            log(f"    ↑ 把「{cap[:18]}」缩到 {fit_w:.1f}cm 即可留在本页")
                        else:
                            notes.append(
                                f"p{s.number} 底部空白 {gap / 72 * 2.54:.1f}cm：「{cap[:18]}」缩到 {w_min_cm:g}cm 仍放不下"
                            )
        if not handled and gap > soft:
            notes.append(f"p{s.number} 底部空白 {gap / 72 * 2.54:.1f}cm：表格行/大图整块下移到下一页")
    return gaps, shrink, notes


def run_selfcheck(
    cfg: ReportConfig,
    docx_path: Path,
    *,
    manifest: BuildManifest | None = None,
    expect_fig: int | None = None,
    expect_tab: int | None = None,
    applied_shrink: dict[str, float] | None = None,
) -> CheckResult:
    if not cfg.soffice:
        log("")
        log("! 未检测到 LibreOffice (soffice)，跳过 PDF 转换与几何自检（.docx 已生成完毕）。")
        log("  安装 LibreOffice 后重跑 `--check` 即可自动导出 PDF 并逐页自检。")
        return CheckResult()

    if manifest is None:
        manifest = BuildManifest.load(cfg.manifest_path)
        if manifest is not None:
            log(f"  · 已加载构建清单：{cfg.relp(cfg.manifest_path)}")

    pdf_dir = cfg.build_dir / "pdf"
    pdf_dir.mkdir(parents=True, exist_ok=True)
    for old in pdf_dir.glob("*.png"):
        old.unlink()

    log("")
    log("── 自检：转 PDF ──")
    pdf_path, conv_out = convert_docx_to_pdf(docx_path, pdf_dir, cfg.soffice)
    if pdf_path is None or not pdf_path.exists():
        raise BuildError("转 PDF 失败：\n" + conv_out)
    log(f"  · PDF：{pdf_path}")

    pdf = extract_pdf_layout(pdf_path, pdf_dir)
    margin_l = margin_r = DEFAULT_MARGIN_LR_CM / 2.54 * 72
    margin_t = margin_b = DEFAULT_MARGIN_TB_CM / 2.54 * 72
    log(f"  · 页数：{pdf.pages}，页面 {pdf.width:.1f}×{pdf.height:.1f}pt（A4=595×842），PNG → {pdf_dir}")

    problems: list[str] = []
    notes: list[str] = []
    fixes: set[str] = set()
    shrink: dict[str, float] = {}

    total_tw = manifest.total_tw if manifest else DEFAULT_TABLE_TOTAL_TW
    expected_ul = manifest.cover_count if manifest else len(cfg.cover_fields)

    problems.extend(check_blank_pages(pdf))
    problems.extend(check_image_bounds(pdf, total_tw=total_tw, margin_l=margin_l, margin_t=margin_t, margin_b=margin_b))
    problems.extend(check_cover_underlines(pdf, expected_ul=expected_ul, margin_l=margin_l))

    font_probs, font_notes = check_fonts(pdf)
    problems.extend(font_probs)
    notes.extend(font_notes)

    cap_probs, cap_fixes, cap_shrink = check_text_and_captions(
        pdf,
        cfg,
        manifest,
        applied_shrink=applied_shrink or {},
        margin_r=margin_r,
        margin_b=margin_b,
    )
    problems.extend(cap_probs)
    fixes |= cap_fixes
    shrink.update(cap_shrink)

    comp_probs, comp_fixes = check_caption_completeness(
        pdf, cfg, manifest, expect_fig=expect_fig, expect_tab=expect_tab
    )
    problems.extend(comp_probs)
    fixes |= comp_fixes

    tab_probs, tab_fixes = check_tables_layout(pdf, cfg, manifest, margin_t=margin_t, margin_b=margin_b)
    problems.extend(tab_probs)
    fixes |= tab_fixes

    gaps, gap_shrink, gap_notes = check_page_gaps(pdf, cfg, manifest, margin_t=margin_t, margin_b=margin_b)
    for k, v in gap_shrink.items():
        shrink[k] = min(shrink[k], v) if k in shrink else v
    notes.extend(gap_notes)

    log("")
    log("=" * 70)
    if problems:
        log(f"自检发现 {len(problems)} 个问题：")
        for p in problems:
            log("  ! " + p)
    else:
        log("自检通过：无空白页、图片未越界、封面下划线齐平、图表题同页、无字体回退。")
    if notes:
        log(f"提示 {len(notes)} 处（通常不影响交付）：")
        for n in notes:
            log("  · " + n)
    log("=" * 70)

    return CheckResult(
        pdf_path=pdf_path,
        pages=pdf.pages,
        problems=problems,
        notes=notes,
        forced_breaks=fixes,
        shrink=shrink,
        gaps=gaps,
    )
