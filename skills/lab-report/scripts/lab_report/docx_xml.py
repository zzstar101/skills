"""底层 OOXML / python-docx 排版原语与文档归一化工具。"""

from __future__ import annotations

from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from docx.text.paragraph import Paragraph

from .constants import DEFAULT_TABLE_COLS_TW, FONT_CN, FONT_EN, FONT_MONO, SZ_BODY_PT
from .env import log


def set_run(
    run,
    *,
    size=None,
    bold=None,
    mono: bool = False,
    cn: str = FONT_CN,
    en: str = FONT_EN,
    underline=None,
    color: str | None = None,
):
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    if mono:
        rFonts.set(qn("w:ascii"), FONT_MONO)
        rFonts.set(qn("w:hAnsi"), FONT_MONO)
        rFonts.set(qn("w:cs"), FONT_MONO)
        rFonts.set(qn("w:eastAsia"), FONT_MONO)
    else:
        rFonts.set(qn("w:ascii"), en)
        rFonts.set(qn("w:hAnsi"), en)
        rFonts.set(qn("w:cs"), en)
        rFonts.set(qn("w:eastAsia"), cn)
    rFonts.set(qn("w:hint"), "eastAsia")
    if size is not None:
        run.font.size = size
        szCs = rPr.find(qn("w:szCs"))
        if szCs is None:
            szCs = OxmlElement("w:szCs")
            rPr.append(szCs)
        szCs.set(qn("w:val"), str(int(size.pt * 2)))
    if bold is not None:
        run.font.bold = bold
    if underline is not None:
        run.font.underline = underline
    if color is not None:
        run.font.color.rgb = RGBColor.from_string(color)
    return run


def add_text(
    par,
    text,
    *,
    size,
    bold=None,
    mono: bool = False,
    cn: str = FONT_CN,
    en: str = FONT_EN,
    underline=None,
    color: str | None = None,
):
    """写一段文本；把 U+00B2（²）拆成真正的上标 2，避免 SimSun/Times 出现全角空隙。"""
    chunks = str(text).split("\u00b2")
    for i, chunk in enumerate(chunks):
        if chunk:
            set_run(
                par.add_run(chunk),
                size=size,
                bold=bold,
                mono=mono,
                cn=cn,
                en=en,
                underline=underline,
                color=color,
            )
        if i < len(chunks) - 1:
            run = par.add_run("2")
            set_run(
                run,
                size=size,
                bold=bold,
                mono=mono,
                cn=cn,
                en=en,
                underline=underline,
                color=color,
            )
            run.font.superscript = True


def set_indent(par, *, first_line_chars=None, first_line_pt=None, left_cm=None, right_cm: float = 0.0):
    pPr = par._p.get_or_add_pPr()
    ind = pPr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        pPr.append(ind)
    for attr in (
        "w:firstLine",
        "w:firstLineChars",
        "w:start",
        "w:startChars",
        "w:left",
        "w:end",
        "w:endChars",
        "w:right",
    ):
        if ind.get(qn(attr)) is not None:
            del ind.attrib[qn(attr)]
    if left_cm is not None:
        ind.set(qn("w:start"), str(int(Cm(left_cm).twips)))
        ind.set(qn("w:startChars"), "0")
    if right_cm:
        ind.set(qn("w:end"), str(int(Cm(right_cm).twips)))
        ind.set(qn("w:endChars"), "0")
    if first_line_chars is not None:
        ind.set(qn("w:firstLineChars"), str(int(first_line_chars * 100)))
        ind.set(qn("w:firstLine"), str(int((first_line_chars * SZ_BODY_PT) * 20)))
    elif first_line_pt is not None:
        ind.set(qn("w:firstLine"), str(int(first_line_pt * 20)))
        ind.set(qn("w:firstLineChars"), "0")
    return ind


def disable_grid_snap(par) -> None:
    """关掉「对齐到文档网格」，避免母版 docGrid 把 1.5 倍行距拉散。"""
    pPr = par._p.get_or_add_pPr()
    el = pPr.find(qn("w:snapToGrid"))
    if el is None:
        el = OxmlElement("w:snapToGrid")
        succ = [qn("w:ind"), qn("w:jc"), qn("w:rPr"), qn("w:sectPr")]
        idx = len(pPr)
        for i, child in enumerate(pPr):
            if child.tag in succ:
                idx = i
                break
        pPr.insert(idx, el)
    el.set(qn("w:val"), "0")


def shade_paragraph(par, fill: str) -> None:
    pPr = par._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    pPr.append(shd)


def _border_el(tag: str, sz: int, val: str = "single"):
    el = OxmlElement(tag)
    if val == "none":
        el.set(qn("w:val"), "none")
        el.set(qn("w:sz"), "0")
    else:
        el.set(qn("w:val"), val)
        el.set(qn("w:sz"), str(sz))
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "000000")
    return el


def set_table_three_line(table, header_rows: int = 1) -> None:
    """三线表：上下框 1.5pt，表头下细线 0.5pt，无竖线与内部横线。"""
    tblPr = table._tbl.tblPr
    old = tblPr.find(qn("w:tblBorders"))
    if old is not None:
        tblPr.remove(old)
    borders = OxmlElement("w:tblBorders")
    borders.append(_border_el("w:top", 12))
    borders.append(_border_el("w:left", 0, "none"))
    borders.append(_border_el("w:bottom", 12))
    borders.append(_border_el("w:right", 0, "none"))
    borders.append(_border_el("w:insideH", 0, "none"))
    borders.append(_border_el("w:insideV", 0, "none"))
    tblPr.append(borders)
    for cell in table.rows[header_rows - 1].cells:
        tcPr = cell._tc.get_or_add_tcPr()
        old_tc = tcPr.find(qn("w:tcBorders"))
        if old_tc is not None:
            tcPr.remove(old_tc)
        tcB = OxmlElement("w:tcBorders")
        tcB.append(_border_el("w:bottom", 4))
        tcPr.append(tcB)


def set_table_outer_grid(table, sz: int = 4) -> None:
    """标准实线网格（供独立模式生成外层 5×4 实验报告框线）。"""
    tblPr = table._tbl.tblPr
    old = tblPr.find(qn("w:tblBorders"))
    if old is not None:
        tblPr.remove(old)
    borders = OxmlElement("w:tblBorders")
    for tag in ("w:top", "w:left", "w:bottom", "w:right", "w:insideH", "w:insideV"):
        borders.append(_border_el(tag, sz))
    tblPr.append(borders)


def set_table_borders_none(table) -> None:
    tblPr = table._tbl.tblPr
    old = tblPr.find(qn("w:tblBorders"))
    if old is not None:
        tblPr.remove(old)
    borders = OxmlElement("w:tblBorders")
    for tag in ("w:top", "w:left", "w:bottom", "w:right", "w:insideH", "w:insideV"):
        borders.append(_border_el(tag, 0, "none"))
    tblPr.append(borders)
    for row in table.rows:
        for cell in row.cells:
            tcPr = cell._tc.get_or_add_tcPr()
            old_tc = tcPr.find(qn("w:tcBorders"))
            if old_tc is not None:
                tcPr.remove(old_tc)
            tcB = OxmlElement("w:tcBorders")
            for tag in ("w:top", "w:left", "w:bottom", "w:right"):
                tcB.append(_border_el(tag, 0, "none"))
            tcPr.append(tcB)


def set_row_cant_split(row, header: bool = False) -> None:
    trPr = row._tr.get_or_add_trPr()
    for tag in ("w:cantSplit", "w:tblHeader"):
        el = trPr.find(qn(tag))
        if el is not None:
            trPr.remove(el)
    trPr.append(OxmlElement("w:cantSplit"))
    if header:
        trPr.append(OxmlElement("w:tblHeader"))


def make_row_splittable(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    el = trPr.find(qn("w:cantSplit"))
    if el is not None:
        trPr.remove(el)


def set_table_fixed(table, widths_twips: list[int]) -> None:
    tbl = table._tbl
    tblPr = tbl.tblPr
    old_layout = tblPr.find(qn("w:tblLayout"))
    if old_layout is not None:
        tblPr.remove(old_layout)
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)

    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tblPr.append(tblW)
    tblW.set(qn("w:type"), "dxa")
    tblW.set(qn("w:w"), str(sum(widths_twips)))

    ind = tblPr.find(qn("w:tblInd"))
    if ind is None:
        ind = OxmlElement("w:tblInd")
        tblPr.append(ind)
    ind.set(qn("w:type"), "dxa")
    ind.set(qn("w:w"), "0")

    grid = tbl.find(qn("w:tblGrid"))
    if grid is not None:
        tbl.remove(grid)
    grid = OxmlElement("w:tblGrid")
    for w in widths_twips:
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(int(w)))
        grid.append(gc)
    tblPr.addnext(grid)

    for row in table.rows:
        for cell, w in zip(row.cells, widths_twips):
            tcPr = cell._tc.get_or_add_tcPr()
            tcW = tcPr.find(qn("w:tcW"))
            if tcW is None:
                tcW = OxmlElement("w:tcW")
                tcPr.insert(0, tcW)
            tcW.set(qn("w:type"), "dxa")
            tcW.set(qn("w:w"), str(int(w)))


def set_cell_margins(table, margin_tw: int) -> None:
    tblPr = table._tbl.tblPr
    old = tblPr.find(qn("w:tblCellMar"))
    if old is not None:
        tblPr.remove(old)
    mar = OxmlElement("w:tblCellMar")
    for side in ("left", "right"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"), str(margin_tw))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tblPr.append(mar)


def set_cell_nowrap(cell) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    if tcPr.find(qn("w:noWrap")) is None:
        tcPr.append(OxmlElement("w:noWrap"))


def merge_first_col(table, col: int = 0) -> int:
    n = 0
    vals = [table.cell(k, col).text.strip() for k in range(len(table.rows))]
    i = 1
    while i < len(vals):
        if not vals[i] or vals[i] != vals[i - 1]:
            i += 1
            continue
        j = i
        while j < len(vals) and vals[j] == vals[i - 1]:
            j += 1
        for k in range(i, j):
            tc = table.cell(k, col)
            for par in tc.paragraphs[1:]:
                par._p.getparent().remove(par._p)
            p0 = tc.paragraphs[0]
            for r in list(p0.runs):
                p0._p.remove(r._r)
        top = table.cell(i - 1, col)
        top.merge(table.cell(j - 1, col))
        n += 1
        i = j
    return n


def keep_table_together(table) -> None:
    for row in table.rows[:-1]:
        for cell in row.cells:
            for par in cell.paragraphs:
                par.paragraph_format.keep_with_next = True


def set_cell_text(cell, text: str, size, center: bool = False) -> None:
    for p in cell.paragraphs[1:]:
        p._p.getparent().remove(p._p)
    p = cell.paragraphs[0]
    for r in list(p.runs):
        r._element.getparent().remove(r._element)
    pf = p.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.LEFT
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1.0
    set_indent(p, first_line_chars=0)
    set_run(p.add_run(text), size=size)


def clear_cell(cell) -> None:
    tc = cell._tc
    for child in list(tc):
        if child.tag in (qn("w:p"), qn("w:tbl")):
            tc.remove(child)


def shrink_paragraph(par):
    disable_grid_snap(par)
    pf = par.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = Pt(2)
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.first_line_indent = Pt(0)
    pf.left_indent = Pt(0)
    pPr = par._p.get_or_add_pPr()
    rPr = pPr.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        pPr.append(rPr)
    for tag in ("w:sz", "w:szCs"):
        el = OxmlElement(tag)
        el.set(qn("w:val"), "2")
        rPr.append(el)
    return par


def add_spacer(cell) -> None:
    p = cell.add_paragraph()
    shrink_paragraph(p)
    set_run(p.add_run(""), size=Pt(1))


def compact_empty_paragraphs(cell) -> int:
    n = 0
    for ch in list(cell._tc):
        if ch.tag != qn("w:p"):
            continue
        if ch.find(qn("w:r")) is not None:
            continue
        shrink_paragraph(Paragraph(ch, cell))
        n += 1
    return n


def ensure_trailing_paragraph(cell) -> None:
    tc = cell._tc
    last = [c for c in list(tc) if c.tag in (qn("w:p"), qn("w:tbl"))]
    if not last or last[-1].tag != qn("w:p"):
        add_spacer(cell)


def table_geometry(doc) -> tuple[int, list[int]]:
    t = doc.tables[0]
    tblPr = t._tbl.tblPr
    tblW = tblPr.find(qn("w:tblW"))
    grid = t._tbl.find(qn("w:tblGrid"))
    cols = (
        [int(gc.get(qn("w:w"))) for gc in grid.findall(qn("w:gridCol"))]
        if grid is not None
        else list(DEFAULT_TABLE_COLS_TW)
    )
    total = int(tblW.get(qn("w:w"))) if tblW is not None and tblW.get(qn("w:w")) else sum(cols)
    return total, cols


def text_width_cm(doc) -> float:
    s = doc.sections[0]
    return (s.page_width - s.left_margin - s.right_margin) / 360000


def font_cleanup(doc) -> int:
    """清理 LibreOffice 转换生成的 `宋体;SimSun` 复合非法字体名。"""
    fixed = 0
    parts = [doc.element]
    for st in doc.styles:
        try:
            parts.append(st.element)
        except Exception:
            pass
    for root in parts:
        for el in root.iter(qn("w:rFonts")):
            for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
                v = el.get(qn(attr))
                if v and ";" in v:
                    el.set(qn(attr), v.split(";")[0].strip())
                    fixed += 1
    if fixed:
        log(f"  · 修正非法字体名 `xxx;yyy` → 单字体：{fixed} 处")
    return fixed


def _fix_line_spacing(cell) -> None:
    """把表内 12pt / 1.5 倍行距统一写死为 24pt（480 twips），跳过含图段落。"""
    for par in cell.paragraphs:
        pel = par._p
        if pel.findall(".//" + qn("w:drawing")) or pel.findall(".//" + qn("w:pict")):
            continue
        pPr = pel.pPr
        if pPr is None:
            continue
        sp = pPr.find(qn("w:spacing"))
        if sp is None:
            continue
        if sp.get(qn("w:line")) == "360" and sp.get(qn("w:lineRule")) == "auto":
            sp.set(qn("w:line"), "480")
            sp.set(qn("w:lineRule"), "exact")
    for t in cell.tables:
        for row in t.rows:
            for c in row.cells:
                _fix_line_spacing(c)


def normalize_for_word(doc) -> None:
    """确保 Word 与 LibreOffice 渲染一致：固定正文行距 + 清理封面尾部空段后显式分页。"""
    tbl = doc.tables[0]
    for row in list(tbl.rows)[2:]:
        for cell in row.cells:
            _fix_line_spacing(cell)

    tbl_el = tbl._tbl
    removed = 0
    prev = tbl_el.getprevious()
    while prev is not None and prev.tag == qn("w:p"):
        has_drawing = bool(prev.findall(".//" + qn("w:drawing")) or prev.findall(".//" + qn("w:pict")))
        txt = "".join(prev.itertext()).strip()
        if not txt and not has_drawing:
            earlier = prev.getprevious()
            prev.getparent().remove(prev)
            removed += 1
            prev = earlier
        else:
            break
    if removed:
        log(f"  · 清理封面尾部空段落 {removed} 个（防止出现空白第 2 页）")

    prev = tbl_el.getprevious()
    if prev is not None and prev.tag == qn("w:p") and prev.findall(".//" + qn("w:br")):
        return
    p = OxmlElement("w:p")
    r = OxmlElement("w:r")
    br = OxmlElement("w:br")
    br.set(qn("w:type"), "page")
    r.append(br)
    p.append(r)
    tbl_el.addprevious(p)
