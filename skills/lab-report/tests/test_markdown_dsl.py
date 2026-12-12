"""Markdown DSL 解析、分节拆分与静态内容体检单测。"""

from __future__ import annotations

import re
from pathlib import Path

import pytest

from lab_report.env import BuildError
from lab_report.markdown_dsl import (
    collect_assets,
    lint_blocks,
    parse_md,
    resolve_asset,
    split_section0,
    strip_leading_title,
)


def test_parse_md_supported_blocks():
    md = """
<!-- 注释应被忽略 -->
## 题目一 线性回归

正文段落，支持 **加粗** 与 `code`。

{{TAB:tables/tab1_1.csv|表 1-1 指标汇总}}

{{FIG:figs/fig1_1.png|图 1-1 拟合曲线}}

{{FIG:figs/a.png|figs/b.png|图 1-2 双图对比}}

```text
MAE = 0.1234
RMSE = 0.2345
```

{{OUT:旧版输出}}
{{UNKNOWN:foo}}
"""
    blocks = parse_md(md, "section1.md")
    assert [b.type for b in blocks] == [
        "heading",
        "para",
        "tab",
        "fig",
        "fig",
        "code",
        "out_legacy",
        "bad_mark",
    ]
    assert blocks[0].level == 2 and blocks[0].text == "题目一 线性回归"
    assert blocks[2].path == "tables/tab1_1.csv" and blocks[2].cap == "表 1-1 指标汇总"
    assert blocks[3].paths == ["figs/fig1_1.png"]
    assert blocks[4].paths == ["figs/a.png", "figs/b.png"]
    assert blocks[5].lines == ["MAE = 0.1234", "RMSE = 0.2345"] and not blocks[5].unclosed
    assert blocks[7].name == "UNKNOWN"


def test_parse_md_fig_errors():
    with pytest.raises(BuildError, match="缺少图片路径"):
        parse_md("{{FIG:仅图题无路径}}", "s.md")
    with pytest.raises(BuildError, match="最多支持 2 张图"):
        parse_md("{{FIG:a.png|b.png|c.png|图 1-1 三图}}", "s.md")


def test_split_section0_and_strip_summary():
    s0 = "## 实验目的\n\n目的内容。\n\n## 实验环境与数据集\n\n环境内容。\n"
    purpose, env = split_section0(s0)
    assert "目的内容。" in purpose
    assert env.startswith("## 实验环境与数据集")

    with pytest.raises(BuildError, match="实验目的"):
        split_section0("## 实验环境与数据集\n\n内容。")
    with pytest.raises(BuildError, match="实验环境与数据集"):
        split_section0("## 实验目的\n\n内容。")

    stripped = strip_leading_title("\n## 实验小结\n\n总结正文。\n")
    assert stripped.strip() == "总结正文。"
    assert strip_leading_title("无标题正文。").strip() == "无标题正文。"


def test_lint_blocks_warnings_and_cross_references():
    any_cap = re.compile(r"^([图表])\s*1-(\d+)")
    inline_ref = re.compile(r"([图表])\s*1-(\d+)")

    clean_md = """
### 1. 结果分析

由图 1-1 与表 1-1 可见模型表现良好。

{{TAB:t.csv|表 1-1 指标}}
{{FIG:f.png|图 1-1 曲线}}
"""
    clean_report = lint_blocks(
        parse_md(clean_md, "s.md"),
        any_cap_re=any_cap,
        inline_ref_re=inline_ref,
        exp_num=1,
    )
    assert clean_report.warnings == []
    assert len(clean_report.fig_caps) == 1
    assert len(clean_report.tab_caps) == 1

    dirty_md = """
### 这是一个故意写得超级长以触发小标题长度告警的超过四十二个汉字字符的标题内容示例测试补充文字

| a | b |

短词

这里未以标点结尾且引用了不存在的图 1-9

{{FIG:f1.png|图 1-1 重复图一}}
{{FIG:f2.png|图 1-1 重复图二}}

```text
未闭合代码块
"""
    dirty_report = lint_blocks(
        parse_md(dirty_md, "s.md"),
        any_cap_re=any_cap,
        inline_ref_re=inline_ref,
        exp_num=1,
    )
    joined = "\n".join(dirty_report.warnings)
    assert "小标题过长" in joined
    assert "疑似 Markdown 表格行" in joined
    assert "过短段落" in joined
    assert "段落未以标点结尾" in joined
    assert "图表编号重复" in joined
    assert "正文中未引用已插入的「图 1-1」" in joined
    assert "正文引用了不存在的「图 1-9」" in joined
    assert "围栏代码块未闭合" in joined


def test_resolve_and_collect_assets(tmp_path: Path):
    (tmp_path / "figs" / "tables").mkdir(parents=True)
    fig = tmp_path / "figs" / "fig1_1.png"
    tab = tmp_path / "figs" / "tables" / "tab1_1.csv"
    fig.write_bytes(b"png")
    tab.write_text("a,b\n1,2\n", encoding="utf-8")

    assert resolve_asset(tmp_path, "fig1_1.png", "FIG") == fig
    assert resolve_asset(tmp_path, "tab1_1.csv", "TAB") == tab

    blocks = parse_md("{{FIG:fig1_1.png|图 1-1}}\n{{TAB:tab1_1.csv|表 1-1}}", "s.md")
    collect_assets(blocks, tmp_path)
    assert blocks[0].resolved == [fig]
    assert blocks[1].resolved == tab

    missing_blocks = parse_md("{{FIG:missing.png|图 1-2}}", "s.md")
    with pytest.raises(BuildError, match="missing.png"):
        collect_assets(missing_blocks, tmp_path)
