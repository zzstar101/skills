"""构建清单模型：用于在 build 与 selfcheck（含 --check-only）之间传递元数据。"""

from __future__ import annotations

import json
from dataclasses import asdict, dataclass, field
from pathlib import Path

from .constants import DEFAULT_TABLE_TOTAL_TW


@dataclass
class TableRecord:
    cap: str
    key: str
    ncol: int
    nrows: int
    size: float
    width_pt: float
    margin_tw: int
    rows: list[list[str]]
    keep: bool


@dataclass
class BuildManifest:
    fig_nat: dict[str, tuple[float, float]] = field(default_factory=dict)
    n_fig: int = 0
    n_tab: int = 0
    total_tw: int = DEFAULT_TABLE_TOTAL_TW
    cover_count: int = 0
    tables: list[TableRecord] = field(default_factory=list)

    def to_dict(self) -> dict:
        return {
            "fig_nat": {k: [v[0], v[1]] for k, v in self.fig_nat.items()},
            "n_fig": self.n_fig,
            "n_tab": self.n_tab,
            "total_tw": self.total_tw,
            "cover_count": self.cover_count,
            "tables": [asdict(t) for t in self.tables],
        }

    @classmethod
    def from_dict(cls, raw: dict) -> BuildManifest:
        fig_nat = {
            str(k): (float(v[0]), float(v[1]))
            for k, v in (raw.get("fig_nat") or {}).items()
            if isinstance(v, (list, tuple)) and len(v) == 2
        }
        tables = [
            TableRecord(
                cap=str(t["cap"]),
                key=str(t["key"]),
                ncol=int(t["ncol"]),
                nrows=int(t["nrows"]),
                size=float(t["size"]),
                width_pt=float(t["width_pt"]),
                margin_tw=int(t["margin_tw"]),
                rows=[[str(c) for c in row] for row in t["rows"]],
                keep=bool(t["keep"]),
            )
            for t in (raw.get("tables") or [])
        ]
        return cls(
            fig_nat=fig_nat,
            n_fig=int(raw.get("n_fig", 0)),
            n_tab=int(raw.get("n_tab", 0)),
            total_tw=int(raw.get("total_tw", DEFAULT_TABLE_TOTAL_TW)),
            cover_count=int(raw.get("cover_count", 0)),
            tables=tables,
        )

    def save(self, path: Path) -> None:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(json.dumps(self.to_dict(), ensure_ascii=False, indent=2), encoding="utf-8")

    @classmethod
    def load(cls, path: Path) -> BuildManifest | None:
        if not path.exists():
            return None
        try:
            return cls.from_dict(json.loads(path.read_text(encoding="utf-8")))
        except Exception:
            return None
