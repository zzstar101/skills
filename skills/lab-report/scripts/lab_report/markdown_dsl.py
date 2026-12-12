"""章节 Markdown DSL 解析、素材路径解析与静态内容体检（纯标准库）。"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from .env import BuildError

FIG_RE = re.compile(r"^\{\{FIG:(?P<body>.+?)\}\}\s*$")
TAB_RE = re.compile(r"^\{\{TAB:(?P<path>[^|]+)\|(?P<cap>.*)\}\}\s*$")
OUT_RE = re.compile(r"^\{\{OUT:(?P<txt>.*)\}\}\s*$")
HEAD_RE = re.compile(r"^(?P<hashes>#{1,6})\s+(?P<text>.+?)\s*#*\s*$")
OTHER_MARK_RE = re.compile(r"^\{\{(?!FIG:|TAB:|OUT:)(?P<name>[A-Za-z_]+):")
SENT_END = "。！？：；…」』）\"”'’.!?:;)]}"


@dataclass
class Block:
    type: str
    src: str
    text: str = ""
    level: int = 0
    paths: list[str] = field(default_factory=list)
    path: str = ""
    cap: str = ""
    lines: list[str] = field(default_factory=list)
    name: str = ""
    unclosed: bool = False
    resolved: Any = None


@dataclass(frozen=True)
class LintReport:
    warnings: list[str]
    fig_caps: list[str]
    tab_caps: list[str]


def resolve_asset(root: Path, rel: str, kind: str) -> Path | None:
    rel = rel.strip().strip("`").strip()
    p_rel = Path(rel)
    if p_rel.is_absolute() and p_rel.exists():
        return p_rel
    cands = [root / rel, root / "figs" / rel, root / "源码" / rel]
    if kind == "TAB":
        cands.append(root / "figs" / "tables" / p_rel.name)
    for c in cands:
        if c.exists():
            return c
    return None


def parse_md(text: str, src: str) -> list[Block]:
    blocks: list[Block] = []
    lines = text.replace("\r\n", "\n").split("\n")
    i = 0
    in_fence = False
    fence_lines: list[str] = []

    while i < len(lines):
        raw = lines[i]
        line = raw.rstrip()
        stripped = line.strip()

        if in_fence:
            if stripped.startswith("```"):
                blocks.append(Block(type="code", lines=fence_lines, src=src))
                fence_lines = []
                in_fence = False
            else:
                fence_lines.append(raw)
            i += 1
            continue

        if stripped.startswith("```"):
            in_fence = True
            fence_lines = []
            i += 1
            continue

        if not stripped or stripped.startswith("<!--"):
            i += 1
            continue

        m = HEAD_RE.match(stripped)
        if m:
            blocks.append(Block(type="heading", level=len(m.group("hashes")), text=m.group("text").strip(), src=src))
            i += 1
            continue

        m = FIG_RE.match(stripped)
        if m:
            parts = [x.strip() for x in m.group("body").split("|")]
            paths = [x for x in parts[:-1] if x]
            if not paths:
                raise BuildError(f"{{{{FIG:}}}} 缺少图片路径，出现在 {Path(src).name}：{stripped}")
            if len(paths) > 2:
                raise BuildError(f"{{{{FIG:}}}} 最多支持 2 张图共用一个图题：{stripped}")
            blocks.append(Block(type="fig", paths=paths, cap=parts[-1] if len(parts) > 1 else "", src=src))
            i += 1
            continue

        m = TAB_RE.match(stripped)
        if m:
            blocks.append(Block(type="tab", path=m.group("path").strip(), cap=m.group("cap").strip(), src=src))
            i += 1
            continue

        m = OTHER_MARK_RE.match(stripped)
        if m:
            blocks.append(Block(type="bad_mark", text=stripped, name=m.group("name"), src=src))
            i += 1
            continue

        m = OUT_RE.match(stripped)
        if m:
            blocks.append(Block(type="out_legacy", text=m.group("txt").strip(), src=src))
            i += 1
            continue

        blocks.append(Block(type="para", text=stripped, src=src))
        i += 1

    if in_fence:
        blocks.append(Block(type="code", lines=fence_lines, src=src, unclosed=True))
    return blocks


def split_section0(text: str) -> tuple[str, str]:
    lines = text.replace("\r\n", "\n").split("\n")
    idx_purpose = idx_env = None
    for i, ln in enumerate(lines):
        m = re.match(r"^(#{1,6})\s*(.+?)\s*$", ln.strip())
        if not m:
            continue
        title = m.group(2)
        if idx_purpose is None and "实验目的" in title:
            idx_purpose = i
        elif idx_env is None and ("环境" in title or "数据集" in title):
            idx_env = i
    if idx_purpose is None:
        raise BuildError("section0.md 中找不到「## 实验目的」标题，无法填充「一、实验目的」")
    if idx_env is None:
        raise BuildError("section0.md 中找不到「## 实验环境与数据集」标题，无法填充「二、实验过程」")
    return "\n".join(lines[idx_purpose + 1 : idx_env]), "\n".join(lines[idx_env:])


def strip_leading_title(text: str, keywords: tuple[str, ...] = ("实验小结", "实验总结", "总结")) -> str:
    lines = text.replace("\r\n", "\n").split("\n")
    for i, ln in enumerate(lines):
        if not ln.strip():
            continue
        m = re.match(r"^(#{1,6})\s*(.+?)\s*$", ln.strip())
        if m and any(k in m.group(2) for k in keywords):
            return "\n".join(lines[i + 1 :])
        return text
    return text


def collect_assets(blocks: list[Block], root: Path) -> None:
    missing: list[str] = []
    for b in blocks:
        if b.type == "fig":
            got: list[Path | None] = []
            for rel in b.paths:
                p = resolve_asset(root, rel, "FIG")
                if p is None:
                    missing.append(f"FIG {rel}（出现在 {Path(b.src).name}）")
                got.append(p)
            if all(got):
                b.resolved = [p for p in got if p is not None]
        elif b.type == "tab":
            p = resolve_asset(root, b.path, "TAB")
            if p is None:
                missing.append(f"TAB {b.path}（出现在 {Path(b.src).name}）")
            else:
                b.resolved = p
    if missing:
        raise BuildError("以下图片/表格文件不存在：\n  - " + "\n  - ".join(missing))


def lint_blocks(
    blocks: list[Block],
    *,
    any_cap_re: re.Pattern[str],
    inline_ref_re: re.Pattern[str],
    exp_num: int | None = None,
) -> LintReport:
    """内容侧静态体检：格式异常、编号重复、正文引用与图表清单一致性。"""
    warnings: list[str] = []
    fig_caps: list[str] = []
    tab_caps: list[str] = []
    cited: set[tuple[str, int]] = set()
    defined: set[tuple[str, int]] = set()

    for b in blocks:
        if b.type == "fig":
            fig_caps.append(b.cap)
        elif b.type == "tab":
            tab_caps.append(b.cap)
        elif b.type == "code" and b.unclosed:
            warnings.append(f"围栏代码块未闭合（出现在 {Path(b.src).name}）")
        elif b.type == "para":
            txt = b.text
            for m in inline_ref_re.finditer(txt):
                cited.add((m.group(1), int(m.group(2))))
            if txt.startswith("|"):
                warnings.append(f"疑似 Markdown 表格行（请改用 CSV + {{{{TAB:...}}}}）：{txt[:40]}…")
            if (
                len(txt) > 2
                and txt[-1] not in SENT_END
                and not txt.startswith(("1", "2", "3", "4", "5", "6", "7", "8", "9"))
                and "：" not in txt[-3:]
            ):
                warnings.append(f"段落未以标点结尾（可能是被硬换行的半句）：{txt[-24:]}")
            if len(txt) < 6 and not txt.startswith(("1", "2", "3", "4", "5")):
                warnings.append(f"过短段落（可能是残留碎片）：{txt!r}")
        elif b.type == "heading":
            if len(b.text) > 42:
                warnings.append(f"小标题过长：{b.text[:30]}…")

    seen: list[tuple[str, int]] = []
    for c in fig_caps + tab_caps:
        num = any_cap_re.match(c)
        if num:
            key = (num.group(1), int(num.group(2)))
            defined.add(key)
            if key in seen:
                warnings.append(f"图表编号重复：{c[:24]}")
            seen.append(key)

    prefix = f"{exp_num}-" if exp_num is not None else ""
    for kind, n in sorted(defined - cited):
        warnings.append(f"正文中未引用已插入的「{kind} {prefix}{n}」")
    for kind, n in sorted(cited - defined):
        warnings.append(f"正文引用了不存在的「{kind} {prefix}{n}」")

    return LintReport(warnings=warnings, fig_caps=fig_caps, tab_caps=tab_caps)
