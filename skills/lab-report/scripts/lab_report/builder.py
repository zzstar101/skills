"""实验报告 Word (.docx) 装配器：将解析后的内容块写入模板并输出构建清单。"""

from __future__ import annotations

import csv
import re
from dataclasses import dataclass, field
from pathlib import Path

from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_LINE_SPACING
from docx.image.image import Image as DocxImage
from docx.shared import Cm, Pt

from .config import ReportConfig
from .constants import (
    BIG_TITLES,
    CODE_SHADE,
    FIG_MAX_H_CM,
    FIG_TARGET_W_CM,
    GROUP_COLS,
    LINE_15,
    SZ_BODY_PT,
    SZ_CAPTION_PT,
    SZ_CODE_PT,
    SZ_H1_PT,
    SZ_H2_PT,
    SZ_H3_PT,
)
from .demo import make_demo_sections
from .docx_xml import (
    add_spacer,
    add_text,
    clear_cell,
    compact_empty_paragraphs,
    disable_grid_snap,
    ensure_trailing_paragraph,
    font_cleanup,
    keep_table_together,
    make_row_splittable,
    merge_first_col,
    normalize_for_word,
    set_cell_margins,
    set_cell_nowrap,
    set_indent,
    set_row_cant_split,
    set_run,
    set_table_borders_none,
    set_table_fixed,
    set_table_three_line,
    shade_paragraph,
    table_geometry,
)
from .env import BuildError, log, norm_key
from .manifest import BuildManifest, TableRecord
from .markdown_dsl import (
    collect_assets,
    lint_blocks,
    parse_md,
    split_section0,
    strip_leading_title,
)
from .table_layout import choose_table_layout, detect_numeric_columns, display_em
from .templates import fill_header_rows, load_base_document, rebuild_cover


@dataclass
class LayoutOverrides:
    """多遍排版修正参数（由自检结果反馈产生）。"""

    forced_breaks: set[str] = field(default_factory=set)
    shrink: dict[str, float] = field(default_factory=dict)
    keep_tables: set[str] = field(default_factory=set)


@dataclass
class BuildResult:
    docx_path: Path
    manifest: BuildManifest
    warnings: list[str]


class ContentBuilder:
    """把解析出的内容块写入目标单元格，不依赖任何模块级全局状态。"""

    def __init__(
        self,
        doc,
        avail_tw: int,
        overrides: LayoutOverrides | None = None,
        rerun: int = 1,
    ) -> None:
        ov = overrides or LayoutOverrides()
        self.doc = doc
        self.avail_tw = avail_tw
        self.n_para = 0
        self.n_fig = 0
        self.n_tab = 0
        self.n_code = 0
        self.warnings: list[str] = []
        self.forced_breaks: set[str] = set(ov.forced_breaks)
        self.shrink: dict[str, float] = dict(ov.shrink)
        self.keep_tables: set[str] = set(ov.keep_tables)
        self.fig_nat: dict[str, tuple[float, float]] = {}
        self.table_records: list[TableRecord] = []
        self.rerun = rerun

    def body_para(self, cell, text: str):
        p = cell.add_paragraph()
        disable_grid_snap(p)
        pf = p.paragraph_format
        pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pf.line_spacing = LINE_15
        pf.space_before = Pt(0)
        pf.space_after = Pt(5)
        set_indent(p, first_line_chars=2)
        self._inline_runs(p, text, size=Pt(SZ_BODY_PT))
        self.n_para += 1
        return p

    def heading(self, cell, text: str, level: int):
        p = cell.add_paragraph()
        disable_grid_snap(p)
        pf = p.paragraph_format
        pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pf.line_spacing = LINE_15
        pf.space_before = Pt(16 if level <= 2 else 10)
        pf.space_after = Pt(6 if level <= 2 else 3)
        pf.keep_with_next = True
        set_indent(p, first_line_chars=0)
        add_text(p, text, size=Pt(SZ_H2_PT if level <= 2 else SZ_H3_PT), bold=True)
        self.n_para += 1
        return p

    def _inline_runs(self, par, text: str, size) -> None:
        tokens = re.split(r"(\*\*[^*]+\*\*|`[^`]+`)", text)
        for tok in tokens:
            if not tok:
                continue
            if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
                add_text(par, tok[2:-2], size=size, bold=True)
            elif tok.startswith("`") and tok.endswith("`") and len(tok) > 2:
                add_text(par, tok[1:-1], size=size, mono=True)
            else:
                add_text(par, tok, size=size)

    def big_title(self, cell, text: str, keep_next: bool = False):
        p = cell.add_paragraph()
        disable_grid_snap(p)
        pf = p.paragraph_format
        pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pf.line_spacing = LINE_15
        pf.space_before = Pt(10)
        pf.space_after = Pt(10)
        pf.keep_with_next = keep_next
        set_indent(p, first_line_chars=0)
        add_text(p, text, size=Pt(SZ_H1_PT), bold=True)
        return p

    def figure(self, cell, paths, caption: str) -> None:
        if isinstance(paths, (str, Path)):
            paths = [Path(paths)]
        key = norm_key(caption)
        force = key in self.forced_breaks
        limit_w_cm = min(FIG_TARGET_W_CM, self.avail_tw / 1440 * 2.54)
        geo: list[list] = []
        for path in paths:
            try:
                im = DocxImage.from_file(str(path))
            except Exception as exc:
                raise BuildError(f"图片无法读取：{path}\n{exc}") from exc
            nat_w, nat_h = im.width, im.height
            w_cm = limit_w_cm
            h_cm = nat_h / nat_w * w_cm
            if h_cm > FIG_MAX_H_CM:
                h_cm = FIG_MAX_H_CM
                w_cm = nat_w / nat_h * h_cm
            geo.append([path, w_cm, h_cm, nat_w, nat_h])
        self.fig_nat[key] = (geo[0][1], geo[0][2] / geo[0][1])

        target_w = self.shrink.get(key)
        if target_w and geo[0][1] > target_w + 0.05:
            f = target_w / geo[0][1]
            for g in geo:
                g[1] *= f
                g[2] *= f
        total_h = sum(g[2] for g in geo)
        if total_h > FIG_MAX_H_CM:
            f = FIG_MAX_H_CM / total_h
            for g in geo:
                g[1] *= f
                g[2] *= f

        for gi, (path, w_cm, h_cm, _nat_w, _nat_h) in enumerate(geo):
            p = cell.add_paragraph()
            disable_grid_snap(p)
            pf = p.paragraph_format
            pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pf.line_spacing = 1.0
            pf.space_before = Pt(12) if gi == 0 else Pt(6)
            pf.space_after = Pt(4)
            pf.keep_with_next = True
            if force and gi == 0:
                pf.page_break_before = True
                br_run = p.add_run()
                br_run.add_break(WD_BREAK.PAGE)
                log(f"    * 第 {self.rerun} 遍：图「{caption[:18]}」强制另起一页")
            set_indent(p, first_line_chars=0)
            p.add_run().add_picture(str(path), width=Cm(w_cm), height=Cm(h_cm))
            log(f"    · 图 {caption[:26]:<28} {w_cm:.2f}×{h_cm:.2f}cm  {path.name}")
            if w_cm < 9.0:
                self.warnings.append(
                    f"图「{caption[:16]}」被 {FIG_MAX_H_CM:g}cm 高度上限压至 {w_cm:.1f}cm 宽"
                    f"，建议拆图或减少截图 cell 数：{path.name}"
                )
        self.caption(cell, caption, after=Pt(12), keep=False)
        self.n_fig += 1

    def caption(self, cell, text: str, before=Pt(10), after=Pt(6), keep: bool = True):
        p = cell.add_paragraph()
        disable_grid_snap(p)
        pf = p.paragraph_format
        pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf.line_spacing = 1.0
        pf.space_before = before
        pf.space_after = after
        pf.keep_with_next = keep
        set_indent(p, first_line_chars=0)
        add_text(p, text, size=Pt(SZ_CAPTION_PT))
        return p

    def table_container(self, cell):
        container = cell.add_table(rows=1, cols=1)
        set_table_fixed(container, [self.avail_tw])
        set_cell_margins(container, 0)
        set_table_borders_none(container)
        set_row_cant_split(container.rows[0])
        return container.cell(0, 0)

    def csv_table(self, cell, path: Path, caption: str):
        with open(path, "r", encoding="utf-8-sig", newline="") as f:
            rows = [[c.strip() for c in row] for row in csv.reader(f) if any(c.strip() for c in row)]
        if not rows:
            raise BuildError(f"CSV 为空：{path}")
        ncol = max(len(r) for r in rows)
        rows = [r + [""] * (ncol - len(r)) for r in rows]
        n_data = len(rows) - 1
        key = norm_key(caption)

        # 短/中表整表放入 cantSplit 容器，防止表题孤悬页底；超长表（>22 行）允许跨页并重复表头
        keep_whole = (len(rows) <= 22) or (key in self.keep_tables)
        if key in self.forced_breaks:
            pb = cell.add_paragraph()
            disable_grid_snap(pb)
            pf = pb.paragraph_format
            pf.page_break_before = True
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)
            pf.line_spacing = 1.0
            set_run(pb.add_run(""), size=Pt(1))
            log(f"    * 第 {self.rerun} 遍：表「{caption[:18]}」另起一页")

        host = self.table_container(cell) if keep_whole else cell
        cap_par = self.caption(host, caption, before=Pt(12), after=Pt(6), keep=True)
        if keep_whole:
            for p0 in list(host.paragraphs):
                if p0._p is cap_par._p:
                    break
                if not p0.text.strip():
                    p0._p.getparent().remove(p0._p)

        size_pt, margin_tw, widths, downgraded = choose_table_layout(rows, self.avail_tw)
        if downgraded:
            self.warnings.append(f"表「{caption[:20]}」{ncol} 列在 9pt 下仍放不下，已降到 8.5pt")

        table = host.add_table(rows=len(rows), cols=ncol)
        table.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_table_fixed(table, widths)
        set_cell_margins(table, margin_tw)
        set_table_three_line(table, header_rows=1)

        numeric_cols = set(detect_numeric_columns(rows))
        for ri, row in enumerate(rows):
            set_row_cant_split(table.rows[ri], header=(ri == 0))
            for ci, val in enumerate(row):
                tc = table.cell(ri, ci)
                tc.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                par = tc.paragraphs[0]
                disable_grid_snap(par)
                pf = par.paragraph_format
                pf.line_spacing = 1.15
                pf.space_before = Pt(3)
                pf.space_after = Pt(3)
                set_indent(par, first_line_chars=0)
                header = ri == 0
                col_max = max(display_em(r[ci]) for r in rows[1:]) if len(rows) > 1 else 0
                pf.alignment = (
                    WD_ALIGN_PARAGRAPH.CENTER if header or col_max <= 8 else WD_ALIGN_PARAGRAPH.LEFT
                )
                add_text(par, val, size=Pt(size_pt), bold=header)
                if ri > 0 and ci in numeric_cols and val.strip():
                    set_cell_nowrap(tc)

        group_head = ncol >= 6 and (rows[0][0].strip() in GROUP_COLS)
        n_merged = merge_first_col(table, 0) if (n_data >= 4 and group_head) else 0
        if keep_whole:
            keep_table_together(table)
            compact_empty_paragraphs(host)

        self.n_tab += 1
        self.table_records.append(
            TableRecord(
                cap=caption,
                key=key,
                ncol=ncol,
                nrows=len(rows),
                size=size_pt,
                width_pt=sum(widths) / 20.0,
                margin_tw=margin_tw,
                rows=rows,
                keep=keep_whole,
            )
        )
        extra = (
            (f"，{size_pt:g}pt" + (f"，合并首列 {n_merged} 处" if n_merged else ""))
            if (size_pt != 10.5 or n_merged)
            else ""
        )
        log(f"    · 表 {caption[:26]:<28} {len(rows)}×{ncol}{extra}  {path.name}")
        return table

    def code_block(self, cell, lines: list[str]) -> None:
        p = cell.add_paragraph()
        disable_grid_snap(p)
        pf = p.paragraph_format
        pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pf.line_spacing = 1.0
        pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
        pf.space_before = Pt(8)
        pf.space_after = Pt(10)
        pf.keep_together = len(lines) <= 10
        set_indent(p, first_line_chars=0, left_cm=0.2, right_cm=0.2)
        shade_paragraph(p, CODE_SHADE)
        sz_code = Pt(SZ_CODE_PT)
        for i, line in enumerate(lines):
            r = p.add_run(line)
            set_run(r, size=sz_code, mono=True)
            if i != len(lines) - 1:
                r.add_break()
        self.n_code += 1
        for line in lines:
            if display_em(line) > 72:
                self.warnings.append(f"围栏块有超长行（{display_em(line):.0f} 字符宽），可能折行：{line[:40]}…")


def load_content(cfg: ReportConfig, demo: bool) -> dict:
    if demo:
        return make_demo_sections(cfg)
    secs = cfg.sections
    needed = [secs.intro, *secs.bodies, secs.summary]
    missing = [cfg.relp(p) for p in needed if not p.exists()]
    if missing:
        raise BuildError("缺少章节文本文件（不会用假内容交付）：\n  - " + "\n  - ".join(missing))

    def _read(p: Path) -> str:
        txt = p.read_text(encoding="utf-8")
        if not txt.strip():
            raise BuildError(f"章节文件为空：{cfg.relp(p)}")
        log(f"  · 读取 {cfg.relp(p)}（{len(txt)} 字符）")
        return txt

    return {
        "intro": (_read(secs.intro), str(secs.intro)),
        "bodies": [(_read(p), str(p)) for p in secs.bodies],
        "summary": (_read(secs.summary), str(secs.summary)),
    }


def build_report(
    cfg: ReportConfig,
    *,
    demo: bool = False,
    overrides: LayoutOverrides | None = None,
    rerun: int = 1,
) -> BuildResult:
    log("=" * 70)
    log(
        f"{cfg.exp_label}《{cfg.exp_title}》报告装配"
        + ("（DEMO 自测模式）" if demo else "")
        + (f"（第 {rerun} 遍排版修正）" if rerun > 1 else "")
    )
    log("=" * 70)

    doc = load_base_document(cfg)
    font_cleanup(doc)

    if not doc.tables:
        raise BuildError("母版中未找到正文表格，请改用 --standalone 模式或检查母版文件。")
    tbl = doc.tables[0]
    if len(tbl.rows) < 5:
        raise BuildError(f"母版主表格只有 {len(tbl.rows)} 行（期望 ≥5 行），请检查母版或改用 --standalone。")

    total_tw, cols = table_geometry(doc)
    cell_mar = 108 + 108
    avail_tw = total_tw - cell_mar - 60
    log(f"  · 正文表格宽 {total_tw} twips（列 {cols}），单元格可用宽 ≈ {avail_tw / 1440 * 2.54:.2f}cm")

    rebuild_cover(doc, cfg)
    fill_header_rows(tbl, cfg)

    raw = load_content(cfg, demo)
    intro_txt, intro_src = raw["intro"]
    purpose_txt, env_txt = split_section0(intro_txt)
    summary_txt, summary_src = raw["summary"]
    section3_txt = strip_leading_title(summary_txt)

    r3_blocks = parse_md(env_txt, intro_src)
    for b_txt, b_src in raw["bodies"]:
        r3_blocks.extend(parse_md(b_txt, b_src))

    blocks_by_row = {
        2: parse_md(purpose_txt, intro_src),
        3: r3_blocks,
        4: parse_md(section3_txt, summary_src),
    }
    all_blocks = [b for bs in blocks_by_row.values() for b in bs]
    collect_assets(all_blocks, cfg.root)
    lint = lint_blocks(
        all_blocks,
        any_cap_re=cfg.any_cap_re,
        inline_ref_re=cfg.inline_ref_re,
        exp_num=cfg.exp_num,
    )
    if lint.fig_caps:
        log("  · 图：" + " / ".join(" ".join(c.split()[:2]) if " " in c else c for c in lint.fig_caps))
    if lint.tab_caps:
        log("  · 表：" + " / ".join(" ".join(c.split()[:2]) if " " in c else c for c in lint.tab_caps))

    builder = ContentBuilder(doc, avail_tw, overrides=overrides, rerun=rerun)
    for ri in (2, 3, 4):
        cell = tbl.rows[ri].cells[0]
        make_row_splittable(tbl.rows[ri])
        clear_cell(cell)
        builder.big_title(cell, BIG_TITLES[ri], keep_next=False)
        log(f"  · 填 r{ri}「{BIG_TITLES[ri]}」：{len(blocks_by_row[ri])} 个内容块")
        prev_was_table = False
        for b in blocks_by_row[ri]:
            t = b.type
            if t == "para":
                builder.body_para(cell, b.text)
                prev_was_table = False
            elif t == "heading":
                builder.heading(cell, b.text, b.level)
                prev_was_table = False
            elif t == "fig":
                builder.figure(cell, b.resolved, b.cap)
                prev_was_table = False
            elif t == "tab":
                if prev_was_table:
                    add_spacer(cell)
                builder.csv_table(cell, b.resolved, b.cap)
                prev_was_table = True
            elif t == "code":
                builder.code_block(cell, b.lines)
                prev_was_table = False
            elif t == "out_legacy":
                builder.warnings.append(f"{{{{OUT:...}}}} 是旧写法，请改用 ```text 围栏块：{b.text[:40]}…")
                builder.body_para(cell, b.text)
                prev_was_table = False
            elif t == "bad_mark":
                raise BuildError(f"未知标记 {{{{{b.name}:...}}}}，出现在 {Path(b.src).name}：\n  {b.text}")
        ensure_trailing_paragraph(cell)
        n_tiny = compact_empty_paragraphs(cell)
        if n_tiny:
            log(f"    · 压扁空段落 {n_tiny} 个")

    all_warnings = lint.warnings + builder.warnings
    log("")
    log(
        f"  统计：正文段 {builder.n_para} ／ 图 {builder.n_fig} ／ "
        f"表 {builder.n_tab} ／ 围栏块 {builder.n_code}"
    )
    for w in all_warnings:
        log("  ! " + w)

    manifest = BuildManifest(
        fig_nat=builder.fig_nat,
        n_fig=builder.n_fig,
        n_tab=builder.n_tab,
        total_tw=total_tw,
        cover_count=len(cfg.cover_fields),
        tables=builder.table_records,
    )
    manifest.save(cfg.manifest_path)

    normalize_for_word(doc)
    out = (cfg.build_dir / "demo_report.docx") if demo else cfg.final_docx
    out.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out))
    log("")
    log(f"已生成：{out}")
    log(f"  大小：{out.stat().st_size / 1024:.0f} KB")
    return BuildResult(docx_path=out, manifest=manifest, warnings=all_warnings)
