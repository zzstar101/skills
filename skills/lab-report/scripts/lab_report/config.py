"""实验报告配置加载、合并与路径解析（纯标准库）。"""

from __future__ import annotations

import datetime as dt
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from .constants import DEFAULT_COVER_ORDER, DEMO_COVER
from .env import BuildError, deep_merge, detect_soffice, find_master_doc, find_profile, read_json_if_exists


@dataclass(frozen=True)
class SectionPaths:
    intro: Path
    bodies: list[Path]
    summary: Path


@dataclass(frozen=True)
class ReportConfig:
    root: Path
    build_dir: Path
    profile_path: Path | None
    config_path: Path | None
    soffice: str | None
    exp_num: int | None
    exp_label: str
    exp_title: str
    date: str
    group: str
    cover_fields: list[tuple[str, str]]
    template_mode: str
    master_doc: Path | None
    final_docx: Path
    sections: SectionPaths
    expect_fig: int | None
    expect_tab: int | None
    fig_num_re: re.Pattern[str]
    tab_num_re: re.Pattern[str]
    any_cap_re: re.Pattern[str]
    inline_ref_re: re.Pattern[str]
    no_pdf: bool

    def relp(self, p: Path) -> str:
        try:
            return str(Path(p).relative_to(self.root))
        except ValueError:
            return str(p)

    @property
    def manifest_path(self) -> Path:
        return self.build_dir / "manifest.json"


def resolve_section_paths(root: Path, cfg: dict[str, Any]) -> SectionPaths:
    src_dir = root / "源码"
    if not src_dir.is_dir():
        src_dir = root

    def _p(name: str) -> Path:
        p = Path(name)
        return p if p.is_absolute() else (src_dir / p)

    intro = _p(cfg.get("intro_section", "section0.md"))
    summary = _p(cfg.get("summary_section", "section3.md"))

    body_list = cfg.get("body_sections")
    if body_list:
        bodies = [_p(x) for x in body_list]
    elif cfg.get("sections"):
        all_secs = [_p(x) for x in cfg["sections"]]
        if len(all_secs) < 2:
            raise BuildError("config.sections 至少需要包含 section0（目的与环境）和 1 个正文/小结文件")
        intro = all_secs[0]
        summary = all_secs[-1]
        bodies = all_secs[1:-1]
    else:
        discovered = sorted(
            p for p in src_dir.glob("section*.md")
            if p.resolve() not in {intro.resolve(), summary.resolve()}
        )
        bodies = discovered if discovered else [_p("section1.md"), _p("section2.md")]

    return SectionPaths(intro=intro, bodies=bodies, summary=summary)


def build_cover_fields(cover_cfg: dict | list) -> list[tuple[str, str]]:
    fields: list[tuple[str, str]] = []
    if isinstance(cover_cfg, list):
        for item in cover_cfg:
            if isinstance(item, (list, tuple)) and len(item) == 2:
                fields.append((str(item[0]), str(item[1])))
            elif isinstance(item, dict) and "label" in item and "value" in item:
                fields.append((str(item["label"]), str(item["value"])))
        return fields
    for key, label in DEFAULT_COVER_ORDER:
        if key in cover_cfg and cover_cfg[key] is not None:
            fields.append((label, str(cover_cfg[key])))
    return fields


class _SafeFormatDict(dict):
    def __missing__(self, key: str) -> str:
        return "{" + key + "}"


def format_output_filename(
    pattern: str,
    cover_cfg: dict | list,
    *,
    exp_label: str,
    exp_title: str,
    exp_num: int | None,
    group: str,
    date: str,
) -> str:
    """按 output_pattern 渲染输出文件名，兼容所有封面字段（含 class/major 等）。"""
    values: dict[str, Any] = {
        "course": "课程",
        "major": "专业",
        "class": "班级",
        "student_id": "学号",
        "name": "姓名",
        "teacher": "教师",
        "group": group,
        "date": date,
        "exp_label": exp_label,
        "exp_title": exp_title,
        "exp_num": exp_num if exp_num is not None else "",
    }
    if isinstance(cover_cfg, dict):
        for k, v in cover_cfg.items():
            if v is not None:
                values[str(k)] = str(v)
    return pattern.format_map(_SafeFormatDict(values))


def load_report_config(args: Any) -> ReportConfig:
    if args.root:
        root = Path(args.root).resolve()
    elif args.config:
        cp = Path(args.config).resolve()
        root = cp.parent.parent if cp.parent.name == "源码" else cp.parent
    else:
        cwd = Path.cwd().resolve()
        root = cwd.parent if cwd.name == "源码" else cwd

    profile_path = find_profile(root, args.profile)

    config_path = Path(args.config).resolve() if args.config else None
    if config_path is None:
        for cand in (root / "源码/report_config.json", root / "report_config.json"):
            if cand.exists():
                config_path = cand
                break

    merged = deep_merge(read_json_if_exists(profile_path), read_json_if_exists(config_path))

    if args.exp_num is not None:
        merged["exp_num"] = args.exp_num
    if args.exp_label:
        merged["exp_label"] = args.exp_label
    if args.exp_title:
        merged["exp_title"] = args.exp_title
    if args.date:
        merged["date"] = args.date
    if args.group:
        merged["group"] = args.group
    if args.master:
        merged["master_doc"] = args.master
    if args.standalone:
        merged["template_mode"] = "standalone"

    today_cn = f"{dt.date.today().year}年{dt.date.today().month}月{dt.date.today().day}日"
    exp_num = merged.get("exp_num")
    exp_label = merged.get("exp_label") or (f"实验{exp_num}" if exp_num is not None else "实验")
    exp_title = merged.get("exp_title") or "实验报告"
    date_str = merged.get("date") or today_cn
    group_str = merged.get("group") or "单人组"

    cover_cfg = merged.get("cover") or {}
    if args.demo and not cover_cfg:
        cover_cfg = dict(DEMO_COVER)
    cover_fields = build_cover_fields(cover_cfg)
    if not cover_fields:
        if args.demo or args.check_only:
            cover_cfg = dict(DEMO_COVER)
            cover_fields = build_cover_fields(cover_cfg)
        else:
            raise BuildError(
                "缺少封面个人信息（cover）。请在 report_config.json 或 profile.json 中填写 "
                "course / major / class / student_id / name / teacher。"
            )

    if not args.demo and not args.check_only:
        bad_vals = [f"{lbl}={val}" for lbl, val in cover_fields if "请填写" in val or not val.strip()]
        if bad_vals:
            raise BuildError("封面字段仍包含未填写的占位符，请先向同学确认后更新配置：\n  - " + "\n  - ".join(bad_vals))

    template_mode = merged.get("template_mode", "auto")
    master_doc = None if template_mode == "standalone" else find_master_doc(root, merged.get("master_doc"))
    if master_doc is None:
        template_mode = "standalone"

    src_dir = root / "源码"
    build_dir = (src_dir / "_build") if src_dir.is_dir() else (root / "_build")

    if args.out:
        final_docx = Path(args.out).resolve()
    elif merged.get("output_docx"):
        out_p = Path(merged["output_docx"])
        final_docx = out_p if out_p.is_absolute() else (root / out_p)
    else:
        pattern = merged.get("output_pattern", "{student_id}-{name}-{exp_label}-《{exp_title}》实验报告.docx")
        fname = format_output_filename(
            pattern,
            cover_cfg,
            exp_label=exp_label,
            exp_title=exp_title,
            exp_num=exp_num,
            group=group_str,
            date=date_str,
        )
        final_docx = root / fname

    num_pat = rf"{re.escape(str(exp_num))}-(\d+)" if exp_num is not None else r"(?:\d+-)?(\d+)"

    return ReportConfig(
        root=root,
        build_dir=build_dir,
        profile_path=profile_path,
        config_path=config_path,
        soffice=detect_soffice(),
        exp_num=exp_num,
        exp_label=exp_label,
        exp_title=exp_title,
        date=date_str,
        group=group_str,
        cover_fields=cover_fields,
        template_mode=template_mode,
        master_doc=master_doc,
        final_docx=final_docx,
        sections=resolve_section_paths(root, merged),
        expect_fig=merged.get("expect_fig"),
        expect_tab=merged.get("expect_tab"),
        fig_num_re=re.compile(rf"^图\s*{num_pat}(?:\s|$)"),
        tab_num_re=re.compile(rf"^表\s*{num_pat}(?:\s|$)"),
        any_cap_re=re.compile(rf"^([图表])\s*{num_pat}"),
        inline_ref_re=re.compile(rf"([图表])\s*{num_pat}"),
        no_pdf=bool(args.no_pdf),
    )
