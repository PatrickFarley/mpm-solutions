"""Find the week's input files from the week date, and say which ones are missing.

Paths in sellthrough.toml may carry these placeholders, filled in from the week end date:

  {date}       2026-1107 (year-MMDD, as in `AAFES 2026-1107.xlsx`)
  {year}       2026
  {MMDD}       1107  ({week} is the same, kept for out_dir)
  {month_dir}  11-November (the MCX on-hand month folders)
  {latest}     the newest YYYY-MMDD in a matching file name, on or before the week end
               (NEX files run 1-2 weeks behind, so their date can't be computed)
  {previous}   the newest YYYY-MMDD in a matching file name, before the week end
               (last week's report; weeks are sometimes skipped, e.g. 10/10 -> 10/31)

`{latest}` and `{previous}` may appear only in the file name, not in a folder name.

`preflight()` lists every input a command needs, found or missing, before anything is read.
"""
from __future__ import annotations

import datetime as dt
import difflib
import re
from dataclasses import dataclass
from pathlib import Path

_DATE_IN_NAME = re.compile(r"(\d{4})-(\d{2})(\d{2})")


def last_saturday(today: dt.date | None = None) -> dt.date:
    """The most recent Saturday before today (on a Saturday, the week before: it isn't over)."""
    today = today or dt.date.today()
    return today - dt.timedelta(days=(today.weekday() - 5) % 7 or 7)


def parse_week(text: str, fiscal_year_start: dt.date) -> dt.date:
    """'2026-11-07', '2026-1107' or '1107' (MMDD in the fiscal year) -> a Saturday."""
    t = text.strip()
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}", t):
        d = dt.date.fromisoformat(t)
    elif re.fullmatch(r"\d{4}-\d{4}", t):
        d = dt.date(int(t[:4]), int(t[5:7]), int(t[7:]))
    elif re.fullmatch(r"\d{4}", t):
        y = fiscal_year_start.year
        d = dt.date(y, int(t[:2]), int(t[2:]))
        if d < fiscal_year_start:  # January after the fiscal year start belongs to the next year
            d = dt.date(y + 1, d.month, d.day)
    else:
        raise ValueError(f"week '{text}': use 2026-11-07, 2026-1107 or 1107")
    if d.weekday() != 5:
        raise ValueError(f"week {d} is a {d:%A}; weeks end on a Saturday")
    return d


def _fill(text: str, week_end: dt.date) -> str:
    return (text.replace("{date}", f"{week_end:%Y-%m%d}")
                .replace("{year}", f"{week_end:%Y}")
                .replace("{MMDD}", f"{week_end:%m%d}")
                .replace("{week}", f"{week_end:%m%d}")
                .replace("{month_dir}", f"{week_end:%m-%B}"))


def date_in_name(name: str) -> dt.date | None:
    m = _DATE_IN_NAME.search(name)
    if not m:
        return None
    try:
        return dt.date(int(m[1]), int(m[2]), int(m[3]))
    except ValueError:
        return None


@dataclass
class Resolved:
    path: Path            # the file (or, when nothing matched a {latest}/{previous}, the pattern)
    found_date: dt.date | None = None  # the date {latest}/{previous} picked
    note: str = ""        # why nothing matched


def expand(template: str, base: Path, week_end: dt.date) -> Resolved:
    """Fill in the placeholders; resolve {latest}/{previous} against the files in the folder."""
    text = _fill(template, week_end)
    path = base / text
    token = next((t for t in ("{latest}", "{previous}") if t in path.name), None)
    if token is None:
        return Resolved(path)
    if "{latest}" in str(path.parent) or "{previous}" in str(path.parent):
        raise ValueError(f"{template}: {{latest}}/{{previous}} only work in the file name")
    head, tail = path.name.split(token, 1)
    rx = re.compile(re.escape(head) + r"(\d{4}-\d{4})" + re.escape(tail) + "$", re.IGNORECASE)
    best: tuple[dt.date, Path] | None = None
    if path.parent.is_dir():
        for p in path.parent.iterdir():
            m = rx.match(p.name)
            d = date_in_name(m[1]) if m else None
            if d is None or p.name.startswith("~$"):
                continue
            if (d <= week_end if token == "{latest}" else d < week_end) and (best is None or d > best[0]):
                best = (d, p)
    if best:
        return Resolved(best[1], best[0])
    when = "on or before" if token == "{latest}" else "before"
    return Resolved(path, None, f"no file named '{head}YYYY-MMDD{tail}' dated {when} "
                                f"{week_end:%m/%d} in {path.parent}")


# ----------------------------------------------------------------------------- MCX vendor files

def mcx_week_files(folder: Path, week_end: dt.date) -> list[Path]:
    """The MCX vendor on-hand files for the week.

    Kathy files them in a week subfolder (`10-October\\1031\\`) or, as for 11/07, straight into
    the month folder. The subfolder wins if it exists; otherwise the files in the folder whose
    name carries this week's date (`Parlux 2026-1107.xlsx`).
    """
    sub = folder / f"{week_end:%m%d}"
    if sub.is_dir():
        return sorted(p for p in sub.glob("*.xlsx") if not p.name.startswith("~$"))
    if not folder.is_dir():
        return []
    return sorted(p for p in folder.glob("*.xlsx")
                  if not p.name.startswith("~$") and date_in_name(p.name) == week_end)


def vendor_name(p: Path) -> str:
    """'ELC Clinique 2026-1031.xlsx' -> 'ELC Clinique'."""
    return re.sub(r"\s*\d{4}-\d{4}\s*$", "", p.stem).strip()


def missing_vendors(this_week: list[Path], last_week: list[Path]) -> list[str]:
    """Vendors with a file last week and none this week. Close spellings count as the same
    vendor (`ELC Clinque` this week = `ELC Clinique` last week)."""
    now = [vendor_name(p).casefold() for p in this_week]
    out = []
    for p in last_week:
        v = vendor_name(p)
        if not difflib.get_close_matches(v.casefold(), now, n=1, cutoff=0.85):
            out.append(v)
    return out


# ----------------------------------------------------------------------------- preflight

@dataclass
class Input:
    what: str              # e.g. "AAFES download"
    path: Path | None
    ok: bool               # found
    required: bool = True  # False: the run can go ahead without it (a warning only)
    note: str = ""
    warn: bool = False     # found, but something about it looks off

    @property
    def status(self) -> str:
        if not self.ok:
            return "MISSING" if self.required else "not found"
        return "check" if self.warn else "ok"


def _mtime(p: Path) -> dt.datetime:
    return dt.datetime.fromtimestamp(p.stat().st_mtime)


def _file(what: str, cfg, key: str, required: bool = True) -> Input:
    p = cfg.paths.get(key)
    if p is None:
        return Input(what, None, False, required, f"no `{key}` in [paths] of {cfg.path.name}")
    if p.is_file():
        return Input(what, p, True, required)
    return Input(what, p, False, required,
                 cfg.notes.get(key) or f"'{p.name}' is not in {p.parent}")


def preflight(cfg, command: str, only: list[str] | None = None) -> list[Input]:
    """Every input `command` needs for cfg.week_end, found or missing. Reads no file contents."""
    from .sources.cgx import VARIANTS, _DO_NOT_USE, match_name, unrecognized_names, week_number

    want = set(only) if only else {"AAFES", "NAVY", "MCX", "CGX"}
    out: list[Input] = []
    if command in ("build", "check"):
        out.append(_file("Promo item list", cfg, "items"))
        out.append(_file("Store list", cfg, "stores"))
        if "AAFES" in want:
            out.append(_file("AAFES download", cfg, "aafes"))
        if "NAVY" in want:
            i = _file("NEX download", cfg, "navy")
            nwe = cfg.dates.get("navy_week_end")
            if i.ok and nwe:
                lag = (cfg.week_end - nwe).days // 7
                i.note = f"covers the week ending {nwe:%m/%d}"
                if lag > 1:
                    i.warn = True
                    i.note += f", {lag} weeks behind; is a newer NEX file due?"
            out.append(i)
        if "MCX" in want:
            out += _mcx_inputs(cfg)
        if "CGX" in want:
            out += _cgx_inputs(cfg, VARIANTS, _DO_NOT_USE, match_name, unrecognized_names,
                               week_number)
    if command == "check":
        out.append(_file("Report to check", cfg, "report"))
    if command in ("check", "report"):
        i = _file("Last week's report (LAST REPORT)", cfg, "previous_report", required=False)
        if i.ok and cfg.dates.get("previous_report"):
            i.note = f"dated {cfg.dates['previous_report']:%m/%d}"
        out.append(i)
    return out


def _mcx_inputs(cfg) -> list[Input]:
    out = []
    acc = _file("MCX Access database", cfg, "mcx_access")
    if acc.ok:
        m = _mtime(acc.path)
        acc.note = f"last changed {m:%m/%d %H:%M}"
        if m.date() <= cfg.week_end:
            acc.warn = True
            acc.note += f"; not changed since the week ended, so the {cfg.week_end:%m/%d} week may not be loaded"
    out.append(acc)

    folder = cfg.paths.get("mcx_oh_dir")
    files = mcx_week_files(folder, cfg.week_end) if folder else []
    prev_folder = cfg.path_for_week("mcx_oh_dir", cfg.week_end - dt.timedelta(days=7))
    prev = mcx_week_files(prev_folder, cfg.week_end - dt.timedelta(days=7)) if prev_folder else []
    if not files:
        out.append(Input("MCX vendor on-hand files", folder, False,
                         note=f"no {cfg.week_end:%m%d}\\ subfolder and no files dated "
                              f"{cfg.week_end:%Y-%m%d} in it"))
        return out
    note = f"{len(files)} files"
    if prev:
        gone = missing_vendors(files, prev)
        note += f" ({len(prev)} last week)"
        for v in gone:
            out.append(Input(f"MCX vendor file: {v}", folder, False,
                             note=f"had a file for {cfg.week_end - dt.timedelta(days=7):%m/%d}, none this week"))
    else:
        note += "; last week's files not found, so the vendor list can't be compared"
    out.insert(1, Input("MCX vendor on-hand files", files[0].parent, True, note=note))
    return out


def _cgx_inputs(cfg, variants, do_not_use, match_name, unrecognized_names,
                week_number) -> list[Input]:
    out = []
    folder = cfg.paths.get("cgx_weekly_dir")
    wk = week_number(cfg.week_end, cfg.fiscal_year_start)
    found: dict[str, Path] = {}
    newest: Path | None = None
    unread: list[str] = []
    if folder and folder.is_dir():
        names = [p.name for p in folder.iterdir()]
        unread = unrecognized_names(names)
        for p in folder.iterdir():
            m = match_name(p.name)
            if not m or do_not_use.search(p.name):
                continue
            if m["year"] and int(m["year"]) != cfg.fiscal_year_start.year:
                continue
            if newest is None or p.stat().st_mtime > newest.stat().st_mtime:
                newest = p
            if int(m["a"]) == wk and m["b"] is None:
                found[m["variant"].upper()] = p
    for v in variants:
        if v in found:
            out.append(Input(f"CGX week {wk} file ({v})", found[v], True))
        else:
            out.append(Input(f"CGX week {wk} file ({v})", folder, False,
                             note=f"no week-{wk} {v} file (e.g. 'Wk#{wk} Sales Reports "
                                  f"{cfg.week_end:%Y}_ {v}.xlsx') in the folder"))
    if unread:
        out.append(Input("CGX files with unreadable names", folder, True, warn=True,
                         note="named like sales files but no single week and variant: "
                              + "; ".join(f"'{n}'" for n in unread)))
    pol = cfg.policy.get("CGX")
    if (pol.extra.get("source", "working") if pol else "working") == "working":
        i = _file("CGX working file", cfg, "cgx_working")
        if i.ok:
            m = _mtime(i.path)
            i.note = f"last changed {m:%m/%d %H:%M}"
            if newest and newest.stat().st_mtime > i.path.stat().st_mtime:
                i.warn = True
                i.note += f"; older than '{newest.name}', so it may not include week {wk} yet"
        out.append(i)
    return out


def print_preflight(cfg, inputs: list[Input]) -> list[Input]:
    """Print the input list; return the required inputs that are missing."""
    print(f"Inputs for the week ending {cfg.week_end:%m/%d/%Y} (fiscal week "
          f"{cfg.fiscal_week}):")
    w = max(len(i.what) for i in inputs) if inputs else 0
    for i in inputs:
        name = i.path.name if (i.ok and i.path) else ""
        extra = "; ".join(x for x in (name, i.note) if x)
        print(f"  {i.status:9} {i.what:{w}}  {extra}")
    return [i for i in inputs if not i.ok and i.required]
