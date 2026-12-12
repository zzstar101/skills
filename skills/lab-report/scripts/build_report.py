#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# /// script
# requires-python = ">=3.10"
# dependencies = [
#   "python-docx>=1.1",
#   "PyMuPDF>=1.24",
#   "Pillow>=10.0",
# ]
# ///
"""通用实验报告 Word / PDF 排版装配与多遍自检脚本（CLI 入口）。

用法::
    # 1) 正式构建 + 多遍排版自检 + 导出同名 PDF
    python3 build_report.py --root 实验十 --check

    # 2) 指定配置文件与个人档案
    python3 build_report.py --root 实验十 --config 实验十/源码/report_config.json --profile profile.json --check

    # 3) 自测流水线（无需真实 section*.md，生成 demo_report.docx）
    python3 build_report.py --root 实验十 --demo --check
    python3 build_report.py --standalone --demo --check

    # 4) 仅对已有 docx 做几何与视觉自检
    python3 build_report.py --root 实验十 --check-only --docx path/to/report.docx
"""

from __future__ import annotations

import argparse
import shutil
import sys
from pathlib import Path

_SCRIPTS_DIR = str(Path(__file__).resolve().parent)
if _SCRIPTS_DIR not in sys.path:
    sys.path.insert(0, _SCRIPTS_DIR)

from lab_report.builder import LayoutOverrides, build_report
from lab_report.config import load_report_config
from lab_report.env import BuildError, die, log
from lab_report.selfcheck import run_selfcheck


def build_arg_parser() -> argparse.ArgumentParser:
    ap = argparse.ArgumentParser(description="通用实验报告 Word / PDF 排版装配与自检脚本")
    ap.add_argument("--root", default=None, help="实验根目录（含 figs/、源码/、母版）")
    ap.add_argument("--config", default=None, help="实验报告配置文件 report_config.json")
    ap.add_argument("--profile", default=None, help="个人封面配置文件 profile.json")
    ap.add_argument("--master", default=None, help="手动指定母版 .doc/.docx 路径")
    ap.add_argument("--out", default=None, help="输出 docx 路径")
    ap.add_argument("--exp-num", type=int, default=None, help="实验编号（整数，用于图表号检查）")
    ap.add_argument("--exp-label", default=None, help="实验标签（如 实验十）")
    ap.add_argument("--exp-title", default=None, help="实验题目（如 决策树）")
    ap.add_argument("--date", default=None, help="实验日期（如 2026年11月30日）")
    ap.add_argument("--group", default=None, help="实验组别（默认 单人组）")
    ap.add_argument("--standalone", action="store_true", help="忽略母版，使用内置标准 A4 版式")
    ap.add_argument("--demo", action="store_true", help="用内置演示内容自测流水线")
    ap.add_argument("--check", action="store_true", help="构建后转 PDF/PNG 并多遍自检")
    ap.add_argument("--check-only", action="store_true", help="只对已有 docx 做自检")
    ap.add_argument("--docx", default=None, help="配合 --check-only 指定待检查 docx")
    ap.add_argument("--no-pdf", action="store_true", help="自检通过后不把 PDF 复制到输出目录")
    return ap


def _run(args: argparse.Namespace) -> int:
    cfg = load_report_config(args)

    if args.check_only:
        target = Path(args.docx).resolve() if args.docx else cfg.final_docx
        if not target.exists():
            raise BuildError(f"找不到待检查的 docx：{target}")
        check = run_selfcheck(cfg, target, expect_fig=cfg.expect_fig, expect_tab=cfg.expect_tab)
        return 0 if not check.problems else 1

    overrides = LayoutOverrides()
    problems: list[str] = []
    out: Path | None = None
    for it in range(1, 6):
        built = build_report(cfg, demo=args.demo, overrides=overrides, rerun=it)
        out = built.docx_path
        if not args.check:
            return 0
        ef = None if args.demo else cfg.expect_fig
        et = None if args.demo else cfg.expect_tab
        check = run_selfcheck(
            cfg,
            out,
            manifest=built.manifest,
            expect_fig=ef,
            expect_tab=et,
            applied_shrink=overrides.shrink,
        )
        problems = check.problems
        new_forced = {f for f in check.forced_breaks if f not in overrides.forced_breaks}
        new_shrink = {
            k: v
            for k, v in check.shrink.items()
            if v < overrides.shrink.get(k, 1e9) - 0.05
        }
        if not new_forced and not new_shrink:
            break
        log("")
        log(f"  ▶ 第 {it} 遍自检给出 {len(new_forced)} 处分页修正、{len(new_shrink)} 处缩图修正，重排")
        overrides.forced_breaks |= new_forced
        overrides.shrink.update(new_shrink)

    if args.check and not args.demo and not cfg.no_pdf and out is not None:
        src = cfg.build_dir / "pdf" / (out.stem + ".pdf")
        dst = out.parent / (out.stem + ".pdf")
        if src.exists() and src.resolve() != dst.resolve():
            shutil.copyfile(src, dst)
            log("")
            log(f"已导出 PDF：{dst}")
            log(f"  大小：{dst.stat().st_size / 1024:.0f} KB")
    return 0 if not problems else 1


def main(argv=None) -> int:
    args = build_arg_parser().parse_args(argv)
    try:
        return _run(args)
    except BuildError as exc:
        die(str(exc))


if __name__ == "__main__":
    sys.exit(main())
