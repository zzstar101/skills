"""母版加载、独立标准 A4 骨架创建、封面重建与主表头填充。"""

from __future__ import annotations

import re

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.shared import Cm, Pt

from .config import ReportConfig
from .constants import (
    DEFAULT_MARGIN_LR_CM,
    DEFAULT_MARGIN_TB_CM,
    DEFAULT_TABLE_COLS_TW,
    SZ_COVER_PT,
    SZ_H1_PT,
)
from .docx_xml import (
    set_cell_margins,
    set_cell_text,
    set_indent,
    set_run,
    set_table_fixed,
    set_table_outer_grid,
    text_width_cm,
)
from .env import BuildError, convert_doc_to_docx, log
from .table_layout import display_em


def create_standalone_doc(cfg: ReportConfig) -> Document:
    """无母版时创建标准 A4 学术实验报告骨架（封面 + 5×4 主表）。"""
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(DEFAULT_MARGIN_TB_CM)
    sec.bottom_margin = Cm(DEFAULT_MARGIN_TB_CM)
    sec.left_margin = Cm(DEFAULT_MARGIN_LR_CM)
    sec.right_margin = Cm(DEFAULT_MARGIN_LR_CM)

    for _ in range(3):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(12)

    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_p.paragraph_format.space_before = Pt(12)
    title_p.paragraph_format.space_after = Pt(48)
    set_run(title_p.add_run("实 验 报 告"), size=Pt(32), bold=True)

    sz_cover = Pt(SZ_COVER_PT)
    for lbl, _val in cfg.cover_fields:
        p = doc.add_paragraph()
        set_run(p.add_run(lbl), size=sz_cover)

    tbl = doc.add_table(rows=5, cols=4)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_fixed(tbl, DEFAULT_TABLE_COLS_TW)
    set_table_outer_grid(tbl, sz=4)
    set_cell_margins(tbl, 108)

    sz_h1 = Pt(SZ_H1_PT)
    set_cell_text(tbl.rows[0].cells[0], "实验题目", sz_h1, center=True)
    tbl.rows[0].cells[1].merge(tbl.rows[0].cells[3])
    set_cell_text(tbl.rows[1].cells[0], "实验组别", sz_h1, center=True)
    set_cell_text(tbl.rows[1].cells[2], "实验时间", sz_h1, center=True)
    for ri in (2, 3, 4):
        tbl.rows[ri].cells[0].merge(tbl.rows[ri].cells[3])
    return doc


def load_base_document(cfg: ReportConfig) -> Document:
    """加载母版（.docx 直接读取，.doc 通过 soffice 转换）或生成独立骨架。"""
    if cfg.template_mode == "standalone" or cfg.master_doc is None:
        log("  · 使用独立标准版式（standalone 模式）")
        return create_standalone_doc(cfg)

    master = cfg.master_doc
    if master.suffix.lower() == ".docx":
        log(f"  · 直接读取 .docx 母版：{cfg.relp(master)}")
        return Document(str(master))

    build_dir = cfg.build_dir
    build_dir.mkdir(parents=True, exist_ok=True)
    master_docx = build_dir / (master.stem + ".docx")
    if master_docx.exists() and master_docx.stat().st_mtime >= master.stat().st_mtime:
        log(f"  · 复用已转换的母版：{cfg.relp(master_docx)}")
        return Document(str(master_docx))

    if not cfg.soffice:
        raise BuildError(
            f"母版是旧版 .doc 格式（{master.name}），需要 LibreOffice (soffice) 转换，但当前系统未检测到 soffice。\n"
            "  解决方式（二选一）：\n"
            "  1) 安装 LibreOffice（macOS: brew install --cask libreoffice；Windows: winget install TheDocumentFoundation.LibreOffice）\n"
            "  2) 在 Word/WPS 中把母版另存为 .docx 后重跑，或使用 --standalone 模式。"
        )
    log(f"  · soffice 转换母版 → {cfg.relp(master_docx)}")
    converted, out_msg = convert_doc_to_docx(master, build_dir, cfg.soffice)
    if converted is None or not converted.exists():
        raise BuildError("母版转换失败：\n" + out_msg)
    return Document(str(converted))


def rebuild_cover(doc: Document, cfg: ReportConfig) -> None:
    """按配置重写封面字段段落：标签左对齐、值带下划线、下划线右端齐平。"""
    picked: list[tuple] = []
    used_indices: set[int] = set()

    for lbl, val in cfg.cover_fields:
        clean_lbl = re.sub(r"[\s\u3000:：]+", "", lbl)
        for idx, p in enumerate(doc.paragraphs[:30]):
            if idx in used_indices:
                continue
            t = re.sub(r"[\s\u3000:：]+", "", p.text)
            if t.startswith(clean_lbl):
                picked.append((p, lbl, val))
                used_indices.add(idx)
                break

    if not picked:
        log("  ! 未在母版封面匹配到字段段落，跳过封面重写")
        return

    left_cm = 1.15
    gap_em = 0.5
    label_em = max(display_em(lbl) for _, lbl, _ in picked)
    target_em = max(display_em(val) for _, _, val in picked) + 1.5
    em_cm = SZ_COVER_PT * 2.54 / 72
    tab_cm = left_cm + (label_em + gap_em + target_em) * em_cm
    tw_cm = text_width_cm(doc)
    if tab_cm > tw_cm - 0.2:
        tab_cm = tw_cm - 0.2
        log(f"  ! 封面下划线右端受限，制表位收到 {tab_cm:.2f}cm")

    sz_cover = Pt(SZ_COVER_PT)
    for par, lbl, value in picked:
        for r in list(par.runs):
            r._element.getparent().remove(r._element)
        pf = par.paragraph_format
        pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pf.space_before = Pt(6)
        pf.space_after = Pt(0)
        pf.line_spacing = 1.0
        set_indent(par, left_cm=left_cm)
        pf.tab_stops.add_tab_stop(Cm(tab_cm), WD_TAB_ALIGNMENT.LEFT)

        set_run(par.add_run(lbl), size=sz_cover)
        set_run(par.add_run(" " * max(1, int(gap_em / 0.25))), size=sz_cover)
        pad_em = target_em - 1.5 - display_em(value)
        if pad_em < 0:
            log(f"  ! 警告：字段「{lbl}」的值过宽，下划线右端可能超出制表位")
            pad_em = 0
        set_run(par.add_run(value + "\u3000" * int(pad_em) + "\t"), size=sz_cover, underline=True)
    log(f"  · 封面 {len(picked)} 个字段已重写：起始 x={left_cm}cm，下划线右端制表位 {tab_cm:.2f}cm")


def fill_header_rows(tbl, cfg: ReportConfig) -> None:
    """填充主表格前两行（实验题目 / 实验组别 / 实验时间），兼容单元格列数差异。"""
    if len(tbl.rows) < 2:
        return
    sz_h1 = Pt(SZ_H1_PT)
    r0 = tbl.rows[0]
    if len(r0.cells) >= 2:
        set_cell_text(r0.cells[1], cfg.exp_title, sz_h1)
    r1 = tbl.rows[1]
    if len(r1.cells) >= 4:
        set_cell_text(r1.cells[1], cfg.group, sz_h1, center=True)
        set_cell_text(r1.cells[3], cfg.date, sz_h1, center=True)
    elif len(r1.cells) >= 2:
        set_cell_text(r1.cells[1], f"{cfg.group} / {cfg.date}", sz_h1, center=True)
    log(f"  · 表格 r0/r1 已填：{cfg.exp_title} | {cfg.group} | {cfg.date}")
