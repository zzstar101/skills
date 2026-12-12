"""跨平台工具链探测、文件发现与基础 I/O 工具（纯标准库）。"""

from __future__ import annotations

import json
import os
import platform
import re
import shutil
import subprocess
import sys
from pathlib import Path
from typing import NoReturn


class BuildError(RuntimeError):
    """报告构建或自检过程中可预期的用户侧/数据侧错误。"""


def log(msg: str = "") -> None:
    print(msg, flush=True)


def die(msg: str, code: int = 1) -> NoReturn:
    log("")
    log("!" * 70)
    log("构建失败：" + msg)
    log("!" * 70)
    sys.exit(code)


def norm_key(text: str) -> str:
    return re.sub(r"\s+", "", text or "")


def detect_soffice() -> str | None:
    """跨平台定位 LibreOffice soffice 可执行文件。"""
    for name in ("soffice", "libreoffice"):
        hit = shutil.which(name)
        if hit:
            return hit
    candidates = (
        # macOS
        "/opt/homebrew/bin/soffice",
        "/usr/local/bin/soffice",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        # Windows
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        # Linux
        "/usr/bin/soffice",
        "/usr/bin/libreoffice",
    )
    for c in candidates:
        if Path(c).exists():
            return c
    return None


def detect_simsun() -> bool:
    """跨平台检查系统或 LibreOffice 用户字体目录是否已有宋体（SimSun / SimSong）。"""
    sys_name = platform.system()
    if sys_name == "Darwin":
        dirs = [
            Path.home() / "Library/Application Support/LibreOffice/4/user/fonts",
            Path.home() / "Library/Fonts",
            Path("/Library/Fonts"),
            Path("/System/Library/Fonts"),
        ]
    elif sys_name == "Windows":
        win = Path(os.environ.get("WINDIR", r"C:\Windows"))
        dirs = [win / "Fonts", Path.home() / "AppData/Local/Microsoft/Windows/Fonts"]
    else:
        dirs = [
            Path.home() / ".config/libreoffice/4/user/fonts",
            Path.home() / ".local/share/fonts",
            Path("/usr/share/fonts"),
        ]
    for d in dirs:
        if not d.exists():
            continue
        for p in d.rglob("*"):
            if p.is_file() and re.search(r"simsun|simsong|songti|noto.*serif.*cjk", p.name, re.I):
                return True
    return False


def _run_soffice_convert(src_path: Path, out_dir: Path, fmt: str, soffice: str | None) -> tuple[Path | None, str]:
    if not soffice:
        return None, "未找到 LibreOffice (soffice)"
    out_dir.mkdir(parents=True, exist_ok=True)
    res = subprocess.run(
        [soffice, "--headless", "--convert-to", fmt, "--outdir", str(out_dir), str(src_path)],
        capture_output=True,
        text=True,
    )
    target = out_dir / f"{src_path.stem}.{fmt}"
    output = (res.stdout or "") + (res.stderr or "")
    if target.exists() and res.returncode == 0:
        return target, output
    return (target if target.exists() else None), output


def convert_doc_to_docx(doc_path: Path, out_dir: Path, soffice: str | None) -> tuple[Path | None, str]:
    """用 LibreOffice 将旧版 .doc 转为 .docx。"""
    return _run_soffice_convert(doc_path, out_dir, "docx", soffice)


def convert_docx_to_pdf(docx_path: Path, out_dir: Path, soffice: str | None) -> tuple[Path | None, str]:
    """用 LibreOffice 将 .docx 转为 .pdf。"""
    return _run_soffice_convert(docx_path, out_dir, "pdf", soffice)


def is_existing_report_name(name: str) -> bool:
    """判断文件名是否为已生成的「学号-…」成品报告。"""
    return bool(re.match(r"^\d{6,}-", name))


def is_master_doc_name(name: str, suffix: str) -> bool:
    """判断 .doc/.docx 文件名是否为学校下发的实验报告母版。"""
    suf = suffix.lower()
    if suf not in (".doc", ".docx") or is_existing_report_name(name):
        return False
    return any(k in name for k in ("学号", "模板", "母版")) or (
        "实验报告" in name and ("姓名" in name or suf == ".doc")
    )


def find_master_doc(root: Path, configured: str | None = None) -> Path | None:
    """定位实验报告母版：优先使用显式配置，否则在目录中按规则匹配（.docx 优先于 .doc）。"""
    if configured:
        p = Path(configured)
        if not p.is_absolute():
            p = root / p
        if not p.exists():
            raise BuildError(f"配置指定的母版文件不存在：{p}")
        return p
    if not root.exists():
        return None
    candidates: list[Path] = []
    for p in sorted(root.iterdir()):
        if not p.is_file() or p.name.startswith((".", "~$")):
            continue
        if is_master_doc_name(p.name, p.suffix):
            candidates.append(p)
    candidates.sort(key=lambda x: (0 if x.suffix.lower() == ".docx" else 1, x.name))
    return candidates[0] if candidates else None


def find_profile(root: Path, override: str | Path | None = None) -> Path | None:
    """按优先级查找个人封面档案 profile.json。"""
    if override:
        return Path(override).resolve()
    for cand in (
        root / "profile.json",
        root.parent / "profile.json",
        Path.home() / ".config/lab-report/profile.json",
    ):
        if cand.exists():
            return cand
    return None


def read_json_if_exists(path: Path | None) -> dict:
    if path is None or not path.exists():
        return {}
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception as exc:
        raise BuildError(f"无法解析 JSON 配置文件 {path}：{exc}") from exc


def deep_merge(base: dict, override: dict) -> dict:
    out = dict(base)
    for k, v in override.items():
        if v is None:
            continue
        if isinstance(v, dict) and isinstance(out.get(k), dict):
            out[k] = deep_merge(out[k], v)
        else:
            out[k] = v
    return out
