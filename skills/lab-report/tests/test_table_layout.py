"""三线表列宽求解器与字符估算单测。"""

from __future__ import annotations

from docx.shared import Cm

from lab_report.table_layout import (
    choose_table_layout,
    cm_to_twips,
    detect_numeric_columns,
    display_em,
    solve_column_widths,
    unbreakable_units,
)


def test_cm_to_twips_matches_python_docx():
    for v in (0.05, 0.06, 0.8, 1.15, 14.2):
        assert cm_to_twips(v) == int(Cm(v).twips)


def test_display_em_and_unbreakable_units():
    assert display_em("实验") == 2.0
    assert display_em("ABCD") == 2.0
    assert display_em("专\u3000业") == 3.0
    assert unbreakable_units("准确率 0.987654", 10.5) > unbreakable_units("准确率", 10.5)


def test_solve_column_widths_exact_total_and_min_width():
    rows = [
        ["模型", "训练集 R²", "测试集 R²", "RMSE"],
        ["线性回归", "0.8512", "0.8340", "0.3125"],
        ["随机森林", "0.9621", "0.9103", "0.2140"],
    ]
    total_tw = 8246
    widths, need, overflow = solve_column_widths(rows, total_tw, 10.5, 108)
    assert sum(widths) == total_tw
    assert len(widths) == 4 and len(need) == 4
    assert not overflow
    assert all(w >= cm_to_twips(0.8) + 216 for w in widths)


def test_choose_table_layout_wide_and_overflow_downgrade():
    narrow = [["列1", "列2", "列3"], ["A", "0.5", "0.8"]]
    size_pt, margin_tw, widths, downgraded = choose_table_layout(narrow, 8246)
    assert size_pt == 10.5 and margin_tw == 108 and not downgraded and sum(widths) == 8246

    seven_cols = [[f"C{i}" for i in range(7)], [str(i) for i in range(7)]]
    size_pt7, _, widths7, downgraded7 = choose_table_layout(seven_cols, 8246)
    assert size_pt7 == 9.0 and not downgraded7 and sum(widths7) == 8246

    huge_unbreakable = [[f"LongIdentifier_{i}_1234567890" for i in range(9)], ["1234567890.1234"] * 9]
    size_pt_ov, _, widths_ov, downgraded_ov = choose_table_layout(huge_unbreakable, 8246)
    assert size_pt_ov == 8.5 and downgraded_ov and sum(widths_ov) == 8246


def test_detect_numeric_columns():
    rows = [
        ["模型", "样本数", "准确率", "区间", "备注"],
        ["SVM", "120", "95.2%", "10~20", "线性核"],
        ["KNN", "120", "91.0%", "15~25", "k=5"],
    ]
    assert detect_numeric_columns(rows) == [1, 2, 3]
