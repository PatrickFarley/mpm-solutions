"""Load sellthrough.toml into a Config object with absolute paths."""
from __future__ import annotations

import datetime as dt
import tomllib
from dataclasses import dataclass, field
from pathlib import Path


@dataclass
class Policy:
    zero_negative_on_hand: bool = True
    drop_zero_rows: bool = True
    extra: dict = field(default_factory=dict)  # retailer-specific switches (e.g. CGX source)


@dataclass
class Config:
    path: Path
    week_end: dt.date
    fiscal_year_start: dt.date
    paths: dict[str, Path]
    dates: dict[str, dt.date]
    policy: dict[str, Policy]
    report: dict = field(default_factory=dict)  # [report]: layout settings for the generated workbook

    @property
    def week(self) -> str:
        """MMDD of the week end, as used in the report file names."""
        return self.week_end.strftime("%m%d")

    def out_dir(self) -> Path:
        d = Path(str(self.paths["out_dir"]).replace("{week}", self.week))
        d.mkdir(parents=True, exist_ok=True)
        return d


def load(path: str | Path = "sellthrough.toml") -> Config:
    path = Path(path).resolve()
    raw = tomllib.loads(path.read_text(encoding="utf-8"))
    base = path.parent
    paths: dict[str, Path] = {}
    dates: dict[str, dt.date] = {}
    for k, v in raw.get("paths", {}).items():
        if isinstance(v, dt.date):
            dates[k] = v  # e.g. navy_week_end
        else:
            paths[k] = (base / v).resolve() if "{week}" not in v else base / v
    policy = {}
    for branch, p in raw.get("policy", {}).items():
        p = dict(p)
        policy[branch] = Policy(
            zero_negative_on_hand=p.pop("zero_negative_on_hand", True),
            drop_zero_rows=p.pop("drop_zero_rows", True),
            extra=p,
        )
    return Config(path=path, week_end=raw["week_end"], fiscal_year_start=raw["fiscal_year_start"],
                  paths=paths, dates=dates, policy=policy, report=raw.get("report", {}))
