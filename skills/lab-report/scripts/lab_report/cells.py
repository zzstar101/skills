"""`# %%` 分节脚本的共享切分与执行器（供 make_notebooks.py 与 render_notebook.py 共用）。"""

from __future__ import annotations

import io
import os
import re
import sys
import traceback
from contextlib import nullcontext, redirect_stdout
from dataclasses import dataclass, field
from pathlib import Path

CELL_RE = re.compile(r"^#\s*%%\s*(?:\[([^\]]*)\])?\s*(.*)$")


@dataclass(frozen=True)
class CodeCell:
    index: int
    title: str
    code: str


@dataclass
class CellRunResult:
    cell: CodeCell
    stdout: str
    images: list[bytes] = field(default_factory=list)
    error: str | None = None


def split_cells_text(text: str) -> list[CodeCell]:
    """按 `# %% [N.x] 标题` 切分脚本文本，首个 `# %%` 前的前导代码并入第 1 个 cell。"""
    lines = text.splitlines()
    cells: list[CodeCell] = []
    title: str | None = None
    buf: list[str] = []
    preamble: list[str] = []

    for line in lines:
        m = CELL_RE.match(line.strip())
        if m:
            if title is None:
                preamble = buf[:]
            else:
                code = "\n".join(buf).strip("\n")
                if code.strip():
                    cells.append(CodeCell(len(cells) + 1, title or f"cell {len(cells) + 1}", code))
            part_id = m.group(1) or ""
            part_name = m.group(2).strip()
            combined = part_id + (" " + part_name if part_name else "")
            title = combined.strip() or f"cell {len(cells) + 1}"
            buf = []
        else:
            buf.append(line)

    code = "\n".join(buf).strip("\n")
    if code.strip():
        cells.append(CodeCell(len(cells) + 1, title or f"cell {len(cells) + 1}", code))

    if preamble and cells:
        head = "\n".join(preamble).strip("\n")
        if head.strip():
            first = cells[0]
            cells[0] = CodeCell(first.index, first.title, head + "\n\n" + first.code)
    return cells


def split_cells(path: str | Path) -> list[CodeCell]:
    """从文件读取并切分 `# %%` 分节 cell。"""
    return split_cells_text(Path(path).read_text(encoding="utf-8"))


class FigureCapture:
    """临时挂钩 Figure.savefig：脚本存图时同步捕获一份 PNG 供 Notebook 嵌入。"""

    def __init__(self) -> None:
        from matplotlib.figure import Figure

        self._figure_cls = Figure
        self._orig = Figure.savefig
        self.pending: list[bytes] = []

    def __enter__(self) -> FigureCapture:
        orig = self._orig

        def hooked(self_fig, *args, **kwargs):
            result = orig(self_fig, *args, **kwargs)
            try:
                buf = io.BytesIO()
                orig(self_fig, buf, format="png", dpi=150, bbox_inches="tight")
                self.pending.append(buf.getvalue())
            except Exception as exc:
                print(f"[notebook 截图跳过] {type(exc).__name__}: {exc}")
            return result

        self._figure_cls.savefig = hooked
        return self

    def take(self) -> list[bytes]:
        out, self.pending = self.pending, []
        return out

    def __exit__(self, *exc) -> bool:
        self._figure_cls.savefig = self._orig
        return False


def execute_cells(
    path: str | Path,
    cells: list[CodeCell],
    *,
    capture_figures: bool = False,
    stop_on_error: bool = True,
) -> list[CellRunResult]:
    """在共享 namespace 中顺序执行全部 cell，捕获 stdout（及可选 matplotlib PNG）。"""
    script_path = Path(path).resolve()
    ns = {"__name__": "__main__", "__file__": str(script_path), "__builtins__": __builtins__}
    old_argv, old_cwd = sys.argv, os.getcwd()
    sys.argv = [str(script_path)]
    os.chdir(script_path.parent)

    results: list[CellRunResult] = []
    ctx = FigureCapture() if capture_figures else nullcontext()
    try:
        with ctx as cap:
            for cell in cells:
                if cap is not None:
                    cap.take()
                buf = io.StringIO()
                err_tb: str | None = None
                with redirect_stdout(buf):
                    try:
                        exec(compile(cell.code, f"<cell {cell.index}>", "exec"), ns)
                    except Exception as exc:
                        if stop_on_error:
                            raise RuntimeError(
                                f"{script_path.name} 第 {cell.index} 节「{cell.title}」执行失败："
                                f"{type(exc).__name__}: {exc}"
                            ) from exc
                        err_tb = traceback.format_exc()
                if err_tb:
                    buf.write(err_tb)
                images = cap.take() if cap is not None else []
                results.append(CellRunResult(cell=cell, stdout=buf.getvalue(), images=images, error=err_tb))
        try:
            import matplotlib.pyplot as plt

            plt.close("all")
        except Exception:
            pass
    finally:
        sys.argv = old_argv
        os.chdir(old_cwd)
    return results
