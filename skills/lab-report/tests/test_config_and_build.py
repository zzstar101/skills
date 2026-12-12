"""配置解析、构建清单、独立模式装配与自检规则单测（无需 LibreOffice）。"""

from __future__ import annotations

import argparse
from pathlib import Path

from docx import Document

from lab_report.builder import build_report
from lab_report.config import format_output_filename, load_report_config
from lab_report.env import deep_merge, is_existing_report_name, is_master_doc_name, norm_key
from lab_report.manifest import BuildManifest, TableRecord
from lab_report.selfcheck import (
    PageLayout,
    PdfLayout,
    TextLine,
    _find_broken_numbers,
    check_blank_pages,
    check_cover_underlines,
    check_fonts,
    check_text_and_captions,
)


def _demo_args(root: Path, profile: Path | None = None) -> argparse.Namespace:
    return argparse.Namespace(
        root=str(root),
        config=None,
        profile=str(profile) if profile else None,
        master=None,
        out=None,
        exp_num=10,
        exp_label="实验十",
        exp_title="重构自测",
        date="2026年12月12日",
        group="单人组",
        standalone=True,
        demo=True,
        check=False,
        check_only=False,
        docx=None,
        no_pdf=False,
    )


def test_format_output_filename_supports_all_cover_fields():
    cover = {
        "course": "机器学习",
        "major": "软件工程",
        "class": "软工2班",
        "student_id": "20250001",
        "name": "张三",
        "teacher": "李老师",
    }
    fname = format_output_filename(
        "{class}-{student_id}-{name}-{exp_label}-《{exp_title}》.docx",
        cover,
        exp_label="实验十",
        exp_title="决策树",
        exp_num=10,
        group="单人组",
        date="2026年12月12日",
    )
    assert fname == "软工2班-20250001-张三-实验十-《决策树》.docx"


def test_env_helpers():
    assert deep_merge({"a": {"x": 1, "y": 2}, "b": 1}, {"a": {"y": 3}, "c": None}) == {
        "a": {"x": 1, "y": 3},
        "b": 1,
    }
    assert is_existing_report_name("2025000001-张三-实验十.docx")
    assert not is_existing_report_name("学号-姓名-实验报告.doc")
    assert is_master_doc_name("学号-姓名-实验报告.doc", ".doc")
    assert is_master_doc_name("实验报告模板.docx", ".docx")
    assert not is_master_doc_name("实验十指导书.docx", ".docx")


def test_manifest_roundtrip(tmp_path: Path):
    m = BuildManifest(
        fig_nat={"图10-1": (14.2, 0.58)},
        n_fig=2,
        n_tab=1,
        total_tw=8522,
        cover_count=6,
        tables=[
            TableRecord(
                cap="表 10-1 指标",
                key=norm_key("表 10-1 指标"),
                ncol=2,
                nrows=2,
                size=10.5,
                width_pt=400.0,
                margin_tw=108,
                rows=[["模型", "R²"], ["SVM", "0.95"]],
                keep=True,
            )
        ],
    )
    p = tmp_path / "manifest.json"
    m.save(p)
    loaded = BuildManifest.load(p)
    assert loaded == m


def test_build_standalone_demo_generates_docx_and_manifest(tmp_path: Path):
    profile = tmp_path / "profile.json"
    profile.write_text(
        '{"cover":{"course":"机器学习","major":"计算机","class":"计科1班","student_id":"20250001","name":"测试","teacher":"王老师"}}',
        encoding="utf-8",
    )
    cfg = load_report_config(_demo_args(tmp_path, profile=profile))
    res = build_report(cfg, demo=True)

    assert res.docx_path.exists()
    assert cfg.manifest_path.exists()
    assert res.manifest.n_fig == 3
    assert res.manifest.n_tab == 1
    assert len(res.manifest.tables) == 1
    assert BuildManifest.load(cfg.manifest_path) == res.manifest

    doc = Document(str(res.docx_path))
    assert len(doc.tables) == 1
    assert len(doc.tables[0].rows) == 5
    # 确认 R² 已被转换为真正的上标 2
    xml = doc.element.xml
    assert "vertAlign" in xml and 'val="superscript"' in xml


def test_selfcheck_pure_rules(tmp_path: Path):
    profile = tmp_path / "profile.json"
    profile.write_text(
        '{"cover":{"course":"C","major":"M","class":"CL","student_id":"123","name":"N","teacher":"T"}}',
        encoding="utf-8",
    )
    cfg = load_report_config(_demo_args(tmp_path, profile=profile))

    # 空白页、封面下划线不齐、字体回退
    pdf = PdfLayout(
        pages=2,
        width=595.3,
        height=841.9,
        sheets=[
            PageLayout(
                number=1,
                texts=[TextLine(100, 200, 100, "封面", 16.0)],
                fonts=["DejaVuSans"],
                hlines=[(194.0, 360.0, 290.0), (194.0, 370.0, 325.0)],
            ),
            PageLayout(number=2),
        ],
    )
    assert len(check_blank_pages(pdf)) == 1
    assert any("右端不齐" in p for p in check_cover_underlines(pdf, expected_ul=2, margin_l=90.0))
    font_probs, font_notes = check_fonts(pdf)
    assert any("DejaVuSans" in p for p in font_probs)
    assert any("SimSun" in n for n in font_notes)

    # 已缩图仍分离时，应回退到 forced_breaks 而不是重复提出相同缩图
    cap_txt = "图 10-1 演示图"
    key = norm_key(cap_txt)
    manifest = BuildManifest(fig_nat={key: (14.2, 840 / 1440)})
    split_pdf = PdfLayout(
        pages=2,
        width=595.3,
        height=841.9,
        sheets=[
            PageLayout(number=1, images=[(120.0, 527.0, 470.0, 730.0)]),
            PageLayout(number=2, texts=[TextLine(200.0, 350.0, 90.0, cap_txt, 10.5)]),
        ],
    )
    probs1, fixes1, shrink1 = check_text_and_captions(
        split_pdf, cfg, manifest, applied_shrink={}, margin_r=90.0, margin_b=72.0
    )
    assert len(probs1) == 1 and key in shrink1 and key not in fixes1

    probs2, fixes2, shrink2 = check_text_and_captions(
        split_pdf, cfg, manifest, applied_shrink=shrink1, margin_r=90.0, margin_b=72.0
    )
    assert len(probs2) == 1 and key not in shrink2 and key in fixes2

    # 数字折断检测
    broken_lines = [
        TextLine(100.0, 120.0, 200.0, "0.87", 10.5),
        TextLine(100.0, 115.0, 210.0, "45", 10.5),
    ]
    assert _find_broken_numbers(broken_lines, [["指标"], ["0.8745"]]) == ["0.87⏎45"]
