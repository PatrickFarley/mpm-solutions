"""Load sellthrough.toml into a Config object with absolute paths.

`week_end` is a date, or "auto" for the last finished Saturday; `load(..., week=...)` overrides
it (the `--week` option). Paths may use the placeholders described in `inputs.py` ({date},
{month_dir}, {latest}, ...), so one config serves every week.
"""
from __future__ import annotations

import datetime as dt
import tomllib
from dataclasses import dataclass, field
from pathlib import Path

from . import inputs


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
    templates: dict[str, str] = field(default_factory=dict)  # [paths] as written, before filling in
    notes: dict[str, str] = field(default_factory=dict)  # why a {latest}/{previous} matched nothing
    week_source: str = "config"  # "config", "auto" or "--week"

    @property
    def week(self) -> str:
        """MMDD of the week end, as used in the report file names."""
        return self.week_end.strftime("%m%d")

    @property
    def fiscal_week(self) -> int:
        from .sources.cgx import week_number
        return week_number(self.week_end, self.fiscal_year_start)

    def out_dir(self) -> Path:
        d = self.paths["out_dir"]
        d.mkdir(parents=True, exist_ok=True)
        return d

    def path_for_week(self, key: str, week_end: dt.date) -> Path | None:
        """The [paths] entry `key` filled in for another week (e.g. last week's MCX folder)."""
        t = self.templates.get(key)
        return inputs.expand(t, self.path.parent, week_end).path.resolve() if t else None


def load(path: str | Path = "sellthrough.toml", week: str | None = None) -> Config:
    path = Path(path).resolve()
    raw = tomllib.loads(path.read_text(encoding="utf-8"))
    base = path.parent
    fys = raw["fiscal_year_start"]
    if week:
        week_end, source = inputs.parse_week(week, fys), "--week"
    elif str(raw["week_end"]).strip().lower() == "auto":
        week_end, source = inputs.last_saturday(), "auto"
    else:
        week_end, source = raw["week_end"], "config"
        if not isinstance(week_end, dt.date) or week_end.weekday() != 5:
            raise ValueError(f"week_end in {path.name} must be a Saturday date or \"auto\"")

    paths: dict[str, Path] = {}
    dates: dict[str, dt.date] = {}
    templates: dict[str, str] = {}
    notes: dict[str, str] = {}
    for k, v in raw.get("paths", {}).items():
        if isinstance(v, dt.date):
            dates[k] = v  # e.g. navy_week_end
            continue
        templates[k] = v
        r = inputs.expand(v, base, week_end)
        paths[k] = r.path.resolve()
        if r.found_date:
            dates[k] = r.found_date
        if r.note:
            notes[k] = r.note
    # A NEX file found by {latest} states its week in its name; a navy_week_end typed in the
    # config still wins.
    if "navy_week_end" not in dates and "navy" in dates:
        dates["navy_week_end"] = dates["navy"]

    policy = {}
    for branch, p in raw.get("policy", {}).items():
        p = dict(p)
        policy[branch] = Policy(
            zero_negative_on_hand=p.pop("zero_negative_on_hand", True),
            drop_zero_rows=p.pop("drop_zero_rows", True),
            extra=p,
        )
    return Config(path=path, week_end=week_end, fiscal_year_start=fys, paths=paths, dates=dates,
                  policy=policy, report=raw.get("report", {}), templates=templates, notes=notes,
                  week_source=source)
