"""`# %%` cell 切分与执行器单测。"""

from __future__ import annotations

import os
from pathlib import Path

import pytest

from lab_report.cells import execute_cells, split_cells_text


def test_split_cells_merges_preamble_and_skips_empty():
    src = """
import math
X = 10

# %% [1.1] 初始化
y = X + 5
print(y)

# %% [1.2] 空节应跳过

# %% [1.3] 计算平方根
print(int(math.sqrt(y + 1)))
"""
    cells = split_cells_text(src)
    assert len(cells) == 2
    assert cells[0].index == 1
    assert cells[0].title == "1.1 初始化"
    assert "import math" in cells[0].code and "y = X + 5" in cells[0].code
    assert cells[1].index == 2
    assert cells[1].title == "1.3 计算平方根"


def test_execute_cells_shared_namespace_and_figure_capture(tmp_path: Path):
    script = tmp_path / "sample.py"
    fig_out = tmp_path / "plot.png"
    script.write_text(
        f"""
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

# %% [1.1] 定义变量
val = 42
print("val =", val)

# %% [1.2] 绘图保存
fig, ax = plt.subplots(figsize=(3, 2))
ax.plot([0, 1], [0, val])
fig.savefig({str(fig_out)!r})
plt.close(fig)
print("done")
""",
        encoding="utf-8",
    )
    old_cwd = os.getcwd()
    cells = split_cells_text(script.read_text(encoding="utf-8"))
    results = execute_cells(script, cells, capture_figures=True, stop_on_error=True)
    assert os.getcwd() == old_cwd
    assert len(results) == 2
    assert "val = 42" in results[0].stdout
    assert results[0].images == []
    assert "done" in results[1].stdout
    assert len(results[1].images) == 1
    assert results[1].images[0].startswith(b"\x89PNG")
    assert fig_out.exists()


def test_execute_cells_error_modes(tmp_path: Path):
    script = tmp_path / "err.py"
    script.write_text("# %% [1.1] 触发异常\n1 / 0\n", encoding="utf-8")
    cells = split_cells_text(script.read_text(encoding="utf-8"))

    with pytest.raises(RuntimeError, match="ZeroDivisionError"):
        execute_cells(script, cells, stop_on_error=True)

    res = execute_cells(script, cells, stop_on_error=False)
    assert res[0].error is not None
    assert "ZeroDivisionError" in res[0].stdout
