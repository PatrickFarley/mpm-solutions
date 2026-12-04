"""CGX (Coast Guard Exchange) extractor.

CGX sends three files a week, one per "variant" (MPM, EL-1, EL-2), each holding ONE week of
sales plus closing stock (on hand) at the week end, and at month end a `Wk#NN-MM` file per
variant holding the whole fiscal month's sales. Today Jennifer pastes every weekly file into
`CGX YTD 2026 Working.xlsx` (Data tab, week number typed by hand) and pivots that.

Two ways to get YTD sales, chosen by `policy.CGX.source` in sellthrough.toml:
  "working": read the Working file's Data tab (what the 10/31 report used).
  "weekly":  rebuild YTD from every weekly file in the folder (names: see match_name).
Either way: YTD sold = sum of units for weeks 1..current, on hand = closing stock of the current
week only (on hand is stored for every week, so summing it would overstate stock).

File checks run in both modes on the weekly and month-end files in `cgx_weekly_dir`:
Total-row checksum, "weekly file is really a month-end file" (finding E3), the LY-units ratio,
and sum-of-weeks = month-end per variant. An optional correction (`fix_eom_as_weekly`) replaces a
month-end-as-weekly week with (month-end units - the month's other weeks).

Layout and evidence: notes/1031-files/raw-inputs.md sections 4 and 5.
"""
from __future__ import annotations

import datetime as dt
import os
import re
from collections import defaultdict
from dataclasses import dataclass, field
from pathlib import Path

from .. import xl
from ..keys import item_key, norm_header, number, store_key
from ..model import Extract, Finding, SourceRow

BRANCH = "CGX"
VARIANTS = ("MPM", "EL-1", "EL-2")

# File names, weekly or month end (a range of weeks). The naming keeps changing (Q46):
#   weeks 1-23:  `Wk1 MPM Sales by Store 2026.xlsx`, `Wk1-4 EL-2 Sales by Store 2026.xlsx`
#   week 21:     `Wk21 Sales Reports 2026_ EL-2.xlsx`
#   week 24:     `Wk#24 Sales by Store by SKU 2026_ MPM.xlsx`
#   weeks 25-39: `Wk#39 Sales Reports 2026_ EL-2.xlsx`, `Wk#36-39 Sales Reports 2026_ EL-2.xlsx`
#   Sep EOM:     `MPM Sales Report Wk31-Wk35 2026 .xlsx`
#   week 40:     `Wk#40 Sales Reports 2026~ EL-1 (ESTEE LAUDER).xlsx`
#   week 41:     `WK# 41 SALES REPORT 2026- MPM.xlsx`, `WK# 41 SALES REPORT- EL 1 (ESTEE LAUDER).xlsx`
# So instead of fixed templates, a name is read as tokens in any order: it must say "Sales" and
# hold exactly one week token (`Wk 41`, `WK# 41`, `Wk#36-39`, `Wk31-Wk35`) and exactly one
# variant (MPM, EL-1 / EL 1 / EL1, EL-2 ...). The year is optional (absent: the folder's fiscal
# year). Anything else in the name is ignored. A name with "Sales" in it that doesn't read this
# way is reported (`cgx.unrecognized_name`) rather than silently skipped, so the next renaming
# shows up. Two files for the same variant and weeks (a re-sent copy) are an ERROR (scan_folder).
_WEEK_TOKEN = re.compile(r"(?<![a-z])Wk\s*#?\s*(?P<a>\d+)(?:\s*-\s*(?:Wk\s*#?\s*)?(?P<b>\d+))?",
                         re.IGNORECASE)
_VARIANT_TOKEN = re.compile(r"(?<![a-z0-9])(?:(?P<mpm>MPM)|EL[\s_-]*(?P<el>[12]))(?![a-z0-9])",
                            re.IGNORECASE)
_YEAR_TOKEN = re.compile(r"(?<!\d)(?P<year>20\d\d)(?!\d)")
_SALES_WORD = re.compile(r"sales", re.IGNORECASE)
# A file someone marked as not to be used (`Wk#30 Sales Reports 2026_ EL-1 do not use.xlsx`
# holds ~30x a normal week's units) is skipped, with an INFO line.
_DO_NOT_USE = re.compile(r"do\s*not\s*use", re.IGNORECASE)


def match_name(name: str) -> dict | None:
    """Read a CGX weekly or month-end file name: {"a", "b", "variant", "year"}, else None.

    `a`/`b` are the first/last week as text (`b` None for a weekly file), `variant` is MPM, EL-1
    or EL-2, `year` is the 4-digit year as text or None when the name has none.
    """
    if not name.lower().endswith(".xlsx") or name.startswith("~$"):
        return None
    stem = name[:-5]
    if not _SALES_WORD.search(stem):
        return None
    weeks = list(_WEEK_TOKEN.finditer(stem))
    if len(weeks) != 1:
        return None
    w = weeks[0]
    rest = stem[:w.start()] + " " + stem[w.end():]   # the week digits can't be read as a year
    variants = {"MPM" if v["mpm"] else f"EL-{v['el']}" for v in _VARIANT_TOKEN.finditer(rest)}
    if len(variants) != 1:
        return None
    years = {y["year"] for y in _YEAR_TOKEN.finditer(rest)}
    if len(years) > 1:
        return None
    return {"a": w["a"], "b": w["b"], "variant": variants.pop(),
            "year": years.pop() if years else None}


def unrecognized_names(names) -> list[str]:
    """Names in the CGX folder that look like sales files but can't be read (see above)."""
    return sorted(n for n in names
                  if n.lower().endswith(".xlsx") and not n.startswith("~$")
                  and _SALES_WORD.search(n) and match_name(n) is None)

# Columns read by header name (the raw files and the Working Data tab share these headers).
COLS = {
    "store": "6 - Store",
    "vendor": "Vendor",
    "sku": "SKU",
    "upc": "UPC",
    "units": "DB Local Net Total Sales Units",
    "units_ly": "DB Local Net Total Sales Units LY",
    "sales": "DB Local Net Total Sales Retail",
    "oh": "DB Local Closing Stock Units",
}
WORKING_COLS = {k: COLS[k] for k in ("store", "vendor", "sku", "upc", "units", "oh")}
WORKING_COLS["week"] = "Wk (if applicable)"

# Vendor code -> variant, as seen in the 10/31 files. Used only as a fallback for vendor codes
# that are not in any file currently in the folder (see vendor_variants()).
KNOWN_VENDORS = {
    "E737": "EL-1",  # Estee Lauder
    # EL-2: the other ELC brands plus 3B
    "C518": "EL-2", "T520": "EL-2", "E736": "EL-2", "B376": "EL-2", "J474": "EL-2",
    "O495": "EL-2", "A996": "EL-2", "B984": "EL-2", "T315": "EL-2",
    # Smashbox is an ELC brand that appears in the Working Data tab but in none of the 10/31
    # files. Guess: it came in the EL-2 file while CGX carried it (open question).
    "S540": "EL-2",
}
DEFAULT_VARIANT = "MPM"  # everything else (HFC, Dior, Kylie, Philosophy, ...) is in the MPM file


@dataclass
class RawFile:
    """One parsed weekly or month-end file."""
    path: Path
    variant: str
    year: int
    first_week: int
    last_week: int
    rows: list[dict] = field(default_factory=list)   # data rows (below the Total row)
    total: dict[str, float] | None = None             # row 4 (`Total`), all numeric columns
    sums: dict[str, float] = field(default_factory=dict)  # column sums of the data rows

    @property
    def is_month_end(self) -> bool:
        return self.last_week != self.first_week

    @property
    def name(self) -> str:
        return self.path.name


@dataclass
class Line:
    """One store x SKU x week of sales, the common grain of both sources."""
    variant: str
    week: int
    store: str      # raw store code as text ('101')
    sku: str
    upc: object     # raw UPC cell (text, may be 'NO UPC')
    units: float
    oh: float
    source: str


# ----------------------------------------------------------------------------- calendar

def week1_end(fiscal_year_start: dt.date) -> dt.date:
    """First Saturday on or after the fiscal year start (2026-02-01 -> 2026-02-07)."""
    return fiscal_year_start + dt.timedelta(days=(5 - fiscal_year_start.weekday()) % 7)


def week_number(week_end: dt.date, fiscal_year_start: dt.date) -> int:
    """Fiscal week N ends week1_end + 7*(N-1); week_end must be one of those Saturdays."""
    days = (week_end - week1_end(fiscal_year_start)).days
    if days < 0 or days % 7:
        raise ValueError(f"week_end {week_end} is not a fiscal week end "
                         f"(week 1 ends {week1_end(fiscal_year_start)})")
    return days // 7 + 1


# ----------------------------------------------------------------------------- raw files

def _text(v) -> str:
    """Cell as stripped text; whole floats lose their '.0' (codes are text in CGX files)."""
    if v is None:
        return ""
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v).strip()


def parse_file(path: Path, m: dict, default_year: int) -> RawFile:
    """Parse one weekly / month-end file: header row 3, Total row 4, data from row 5."""
    a = int(m["a"])
    b = int(m["b"]) if m["b"] else a
    year = int(m["year"]) if m["year"] else default_year
    f = RawFile(path=path, variant=m["variant"].upper(), year=year, first_week=a, last_week=b)
    rows = xl.read_rows(path, 0)
    hi = xl.find_header_row(rows, [COLS["store"], COLS["units"], COLS["oh"]])
    header = rows[hi]
    cols = xl.column_map(header, COLS)
    # Every column from the first measure on is numeric (K..T): check them all against the total.
    # Weeks 1-5 also have "... Var% to LY" columns holding formulas; those are not measures.
    first_measure = cols["sales"]
    measure_idx = {norm_header(header[i]) or f"col{i}": i for i in range(first_measure, len(header))
                   if "var%" not in str(header[i] or "").casefold().replace(" ", "")}

    body = rows[hi + 1:]
    if body and _text(body[0][0]).casefold() == "total":
        tot = body[0]
        f.total = {k: number(tot[i]) for k, i in measure_idx.items() if i < len(tot)}
        body = body[1:]
    sums = defaultdict(float)
    for r in body:
        if all(c is None or c == "" for c in r):
            continue
        rec = {k: (r[i] if i < len(r) else None) for k, i in cols.items()}
        for k, i in measure_idx.items():
            sums[k] += number(r[i]) if i < len(r) else 0.0
        f.rows.append(rec)
    f.sums = dict(sums)
    return f


def scan_folder(folder: Path, fiscal_year: int, findings: list[Finding]) -> list[RawFile]:
    """Parse every CGX weekly / month-end file of the fiscal year in the folder.

    If two files claim the same variant and weeks (a re-sent copy), the newest one is used and
    an ERROR says which; loading both would double-count the week.
    """
    picked: dict[tuple, Path] = {}
    names = sorted(os.listdir(folder))
    for name in unrecognized_names(names):
        findings.append(Finding(
            "WARN", "cgx.unrecognized_name",
            f"'{name}' looks like a CGX sales file, but its name doesn't say one week (Wk#NN or "
            f"Wk#NN-MM) and one variant (MPM, EL-1, EL-2), so it was not read.", where=str(folder)))
    for name in names:
        if name.startswith("~$"):
            continue  # Excel lock file
        m = match_name(name)
        if not m:
            continue
        if m["year"] and int(m["year"]) != fiscal_year:
            continue  # another fiscal year's file left in the folder
        if _DO_NOT_USE.search(name):
            findings.append(Finding("INFO", "cgx.do_not_use",
                                    f"Skipped '{name}': its name says not to use it.",
                                    where=str(folder)))
            continue
        key = (m["variant"].upper(), int(m["a"]), int(m["b"] or m["a"]))
        path = folder / name
        if key in picked:
            older, newer = sorted([picked[key], path], key=lambda p: p.stat().st_mtime)
            findings.append(Finding(
                "ERROR", "cgx.duplicate_file",
                f"Two CGX files for {key[0]} week(s) {key[1]}-{key[2]}; using the newer "
                f"'{newer.name}' and ignoring '{older.name}'.", where=str(folder)))
            picked[key] = newer
        else:
            picked[key] = path
    out = []
    for path in picked.values():
        out.append(parse_file(path, match_name(path.name), fiscal_year))
    out.sort(key=lambda f: (f.variant, f.first_week, f.last_week))
    return out


def _close(a: float, b: float) -> bool:
    return abs(a - b) <= max(0.01, 1e-9 * abs(b))


def check_total_row(f: RawFile, findings: list[Finding]) -> None:
    """Row 4 (`Total`) should equal the column sums of the data rows in every measure column."""
    if f.total is None:
        findings.append(Finding("WARN", "cgx.total_row",
                                f"{f.name} has no 'Total' row under the header, so it can't be "
                                "checked against its own totals.", where=f.name))
        return
    bad = [f"{k}: Total {f.total[k]:,.2f} vs rows {f.sums.get(k, 0):,.2f}"
           for k in f.total if not _close(f.sums.get(k, 0.0), f.total[k])]
    if bad:
        findings.append(Finding("ERROR", "cgx.total_row",
                                f"{f.name}: the Total row does not match the data rows "
                                f"({'; '.join(bad)}). The file may be cut off or edited.",
                                where=f"{f.name} row 4", count=len(bad)))


def _signature(f: RawFile) -> dict[tuple, tuple]:
    """store x SKU -> (units, units LY, sales $, on hand): what a copy would reproduce exactly."""
    return {(_text(r["store"]), _text(r["sku"])):
            (round(number(r["units"]), 4), round(number(r["units_ly"]), 4),
             round(number(r["sales"]), 2), round(number(r["oh"]), 4))
            for r in f.rows}


def find_eom_copies(files: list[RawFile], findings: list[Finding]) -> dict[tuple, RawFile]:
    """Weekly files whose data equals a month-end file of the same variant (finding E3).

    Returns {(variant, week): month-end file} for each weekly file that is really a month-end
    file. Also runs the LY-units ratio check: a one-week file's LY units should be roughly
    1/n of an n-week month-end file's LY units (the other variants show ~1/4 for wk 36-39).
    """
    copies = {}
    eoms = [f for f in files if f.is_month_end]
    for w in (f for f in files if not f.is_month_end):
        same = [e for e in eoms if e.variant == w.variant]
        # The month-end file covering this week, else the latest one before it.
        cover = [e for e in same if e.first_week <= w.first_week <= e.last_week]
        prior = [e for e in same if e.last_week < w.first_week]
        ref = cover[0] if cover else (max(prior, key=lambda e: e.last_week) if prior else None)
        if ref is None:
            continue
        sw, se = _signature(w), _signature(ref)
        matching = sum(1 for k, v in sw.items() if se.get(k) == v)
        if sw and matching == len(sw):
            copies[(w.variant, w.first_week)] = ref
            findings.append(Finding(
                "ERROR", "cgx.eom_copy",
                f"{w.name} is a copy of the month-end file {ref.name}: all {len(sw):,} rows have "
                f"the same units, LY units, sales $ and on hand ({w.sums.get(norm_header(COLS['units']), 0):,.0f} "
                f"units). It holds weeks {ref.first_week}-{ref.last_week}, not week {w.first_week}; "
                "ask CGX for the real weekly file.", where=w.name, count=len(sw)))
        # LY ratio heuristic (catches a multi-week export even when no month-end file is here).
        ly_key = norm_header(COLS["units_ly"])
        n = ref.last_week - ref.first_week + 1
        w_ly, e_ly = w.sums.get(ly_key, 0.0), ref.sums.get(ly_key, 0.0)
        if e_ly > 0:
            ratio = w_ly / e_ly
            if ratio > 1.75 / n:  # expected ~1/n; 1.75/n allows normal week-to-week swings
                findings.append(Finding(
                    "ERROR" if ratio > 0.75 else "WARN", "cgx.ly_ratio",
                    f"{w.name}: LY units {w_ly:,.0f} are {ratio:.0%} of the {n}-week month-end "
                    f"file {ref.name} ({e_ly:,.0f}); one week should be about {1 / n:.0%}. "
                    "The file probably covers more than one week.", where=w.name))
    return copies


# ----------------------------------------------------------------------------- variants

def vendor_variants(files: list[RawFile]) -> dict[str, str]:
    """Vendor code -> variant, for assigning Working Data rows to MPM / EL-1 / EL-2.

    The Data tab doesn't record which file a row came from, but CGX splits its three files by
    vendor (EL-1 = Estee Lauder E737; EL-2 = Clinique, Too Faced, Tom Ford, Bumble, Jo Malone,
    Origins, Aveda, Kilian, 3B; MPM = the rest), and no vendor code appears in two variants'
    files. So: take the vendor codes seen in each variant's files in the folder (they win, so a
    vendor CGX moves between files is followed), fall back to KNOWN_VENDORS for codes not in
    any current file (vendors CGX no longer reports, e.g. Smashbox), and treat the rest as MPM.
    """
    m = dict(KNOWN_VENDORS)
    for f in files:
        for r in f.rows:
            code = _text(r["vendor"]).upper()
            if code:
                m[code] = f.variant
    return m


# ----------------------------------------------------------------------------- sources

def lines_from_working(path: Path, vmap: dict[str, str], findings: list[Finding]) -> list[Line]:
    """Every row of the Working file's Data tab as a Line (week from column `Wk (if applicable)`)."""
    rows = xl.read_rows(path, "Data")
    hi = xl.find_header_row(rows, WORKING_COLS.values(), max_scan=5)
    recs = xl.records(rows, hi, WORKING_COLS)
    del rows
    out, bad_week, unmapped = [], 0, defaultdict(int)
    for r in recs:
        wk = r["week"]
        if not isinstance(wk, (int, float)) or wk != int(wk) or wk < 1:
            bad_week += 1
            continue
        code = _text(r["vendor"]).upper()
        if code not in vmap:
            unmapped[code] += 1
        out.append(Line(vmap.get(code, DEFAULT_VARIANT), int(wk), _text(r["store"]),
                        _text(r["sku"]), r["upc"], number(r["units"]), number(r["oh"]),
                        f"{path.name} Data wk{int(wk)}"))
    if bad_week:
        findings.append(Finding("WARN", "cgx.bad_week",
                                f"{bad_week:,} Data rows have no usable week number in "
                                "'Wk (if applicable)' and were skipped.",
                                where=f"{path.name} Data", count=bad_week))
    if unmapped:
        findings.append(Finding("INFO", "cgx.vendor_unmapped",
                                "Vendor codes not seen in any CGX file, counted as MPM for the "
                                f"variant checks: {dict(unmapped)}.", where=f"{path.name} Data",
                                count=sum(unmapped.values())))
    return out


def lines_from_weekly(files: list[RawFile]) -> list[Line]:
    """Every row of every weekly (not month-end) file as a Line, week from the file name."""
    out = []
    for f in files:
        if f.is_month_end:
            continue
        for r in f.rows:
            out.append(Line(f.variant, f.first_week, _text(r["store"]), _text(r["sku"]),
                            r["upc"], number(r["units"]), number(r["oh"]), f.name))
    return out


# ----------------------------------------------------------------------------- checks on lines

def check_weeks(lines: list[Line], current: int, source: str, findings: list[Finding]) -> None:
    """Weeks 1..current missing per variant, and rows dated after the current week."""
    seen = defaultdict(set)
    future = defaultdict(int)
    for ln in lines:
        seen[ln.variant].add(ln.week)
        if ln.week > current:
            future[ln.week] += 1
    for v in VARIANTS:
        missing = [w for w in range(1, current + 1) if w not in seen[v]]
        if missing:
            findings.append(Finding(
                "WARN" if current not in missing else "ERROR", "cgx.weeks_missing",
                f"CGX {v}: no data for week(s) {_ranges(missing)} in the {source}. YTD sales "
                f"leave those weeks out" + (" and there is no current-week on hand." if current in missing else "."),
                where=source, count=len(missing)))
    if future:
        n = sum(future.values())
        findings.append(Finding(
            "WARN", "cgx.future_week",
            f"{n:,} rows are for weeks after the current week {current} "
            f"({dict(sorted(future.items()))}); left out of YTD. Is week_end set right?",
            where=source, count=n))


def _ranges(weeks: list[int]) -> str:
    """[1,2,3,7] -> '1-3, 7'."""
    out, start, prev = [], None, None
    for w in weeks:
        if start is None:
            start = prev = w
        elif w == prev + 1:
            prev = w
        else:
            out.append(f"{start}-{prev}" if prev != start else f"{start}")
            start = prev = w
    if start is not None:
        out.append(f"{start}-{prev}" if prev != start else f"{start}")
    return ", ".join(out)


def reconcile_eom(files: list[RawFile], lines: list[Line], current: int, source: str,
                  findings: list[Finding]) -> dict[str, dict]:
    """Per variant: sum of the weeks a month-end file covers (from `lines`) = month-end units.

    Also compares the month-end on hand with the last week's on hand. Returns, per variant with
    a month-end file, {'eom': file, 'weeks': units by week, 'ok': bool}.
    """
    units_key = norm_header(COLS["units"])
    oh_key = norm_header(COLS["oh"])
    by_vw = defaultdict(lambda: [0.0, 0.0])  # (variant, week) -> [units, oh]
    for ln in lines:
        t = by_vw[(ln.variant, ln.week)]
        t[0] += ln.units
        t[1] += ln.oh
    out = {}
    for e in (f for f in files if f.is_month_end):
        if e.last_week > current:
            continue  # a later month's file; nothing to reconcile yet
        weeks = range(e.first_week, e.last_week + 1)
        missing = [w for w in weeks if (e.variant, w) not in by_vw]
        per_week = {w: by_vw[(e.variant, w)][0] for w in weeks if (e.variant, w) in by_vw}
        eom_units, eom_oh = e.sums.get(units_key, 0.0), e.sums.get(oh_key, 0.0)
        if missing:
            findings.append(Finding(
                "WARN", "cgx.eom_reconcile",
                f"CGX {e.variant}: can't check {e.name} against the weekly data; week(s) "
                f"{_ranges(missing)} are missing from the {source}.", where=e.name))
            continue
        total = sum(per_week.values())
        last_oh = by_vw[(e.variant, e.last_week)][1]
        ok = _close(total, eom_units)
        detail = ", ".join(f"wk{w} {u:,.0f}" for w, u in per_week.items())
        if ok:
            findings.append(Finding(
                "INFO", "cgx.eom_reconcile",
                f"CGX {e.variant}: weeks {e.first_week}-{e.last_week} in the {source} add up to "
                f"the month-end file ({eom_units:,.0f} units).", where=e.name))
        else:
            findings.append(Finding(
                "ERROR", "cgx.eom_reconcile",
                f"CGX {e.variant}: weeks {e.first_week}-{e.last_week} in the {source} add up to "
                f"{total:,.0f} units ({detail}) but the month-end file {e.name} has "
                f"{eom_units:,.0f}; difference {total - eom_units:+,.0f}.", where=e.name))
        if not _close(last_oh, eom_oh):
            findings.append(Finding(
                "WARN", "cgx.eom_on_hand",
                f"CGX {e.variant}: week {e.last_week} on hand in the {source} is {last_oh:,.0f} "
                f"but the month-end file {e.name} has {eom_oh:,.0f}.", where=e.name))
        out[e.variant] = {"eom": e, "weeks": per_week, "ok": ok}
    return out


# ----------------------------------------------------------------------------- correction

def fix_eom_as_weekly(lines: list[Line], copies: dict, recon: dict, findings: list[Finding]) -> list[Line]:
    """Replace a month-end-as-weekly week with (month-end units - the month's other weeks).

    Done per store x SKU (unique in CGX files; several SKUs can share a UPC). Keys in the
    month-end file but not in the earlier weeks get the month-end units; keys in earlier weeks
    but not in the month-end file get minus their earlier units, so each key's month total equals
    the month-end file, as it does for MPM and EL-1. On hand comes from the month-end file, which
    equals the last week's closing stock.

    Only applied when the variant's weeks do NOT reconcile with the month-end file (if someone
    already reloaded the right weekly data, there is nothing to fix).
    """
    for (variant, week), eom in copies.items():
        r = recon.get(variant)
        if r is None or r["ok"]:
            continue
        if week != eom.last_week:
            findings.append(Finding(
                "WARN", "cgx.eom_fix",
                f"CGX {variant} week {week} looks like {eom.name} but is not its last week; "
                "not corrected automatically.", where=eom.name))
            continue
        month = set(range(eom.first_week, eom.last_week))  # the other weeks of the month
        prior = defaultdict(float)
        bad_units = sum(ln.units for ln in lines if ln.variant == variant and ln.week == week)
        for ln in lines:
            if ln.variant == variant and ln.week in month:
                prior[(ln.store, ln.sku)] += ln.units
        eom_rows = {(_text(x["store"]), _text(x["sku"])): x for x in eom.rows}
        keep = [ln for ln in lines if not (ln.variant == variant and ln.week == week)]
        upc_of = {(ln.store, ln.sku): ln.upc for ln in lines if ln.variant == variant}
        new, negative = [], 0
        for k in set(eom_rows) | set(prior):
            x = eom_rows.get(k)
            units = (number(x["units"]) if x else 0.0) - prior.get(k, 0.0)
            oh = number(x["oh"]) if x else 0.0
            if units < 0:
                negative += 1
            upc = x["upc"] if x else upc_of.get(k)
            new.append(Line(variant, week, k[0], k[1], upc, units, oh,
                            f"{eom.name} minus wk{eom.first_week}-{week - 1} (corrected wk{week})"))
        fixed = sum(ln.units for ln in new)
        findings.append(Finding(
            "INFO", "cgx.eom_fix",
            f"CGX {variant} week {week} corrected: {bad_units:,.0f} units (the month-end file) "
            f"replaced with {fixed:,.0f} units = {eom.name} minus weeks "
            f"{eom.first_week}-{week - 1}, per store x SKU ({len(new):,} keys, {negative:,} "
            "with negative week units).", where=eom.name, count=len(new)))
        lines = keep + new
    return lines


# ----------------------------------------------------------------------------- output

def to_rows(lines: list[Line], current: int, findings: list[Finding], where: str) -> list[SourceRow]:
    """Aggregate to store x SKU x UPC: YTD units for weeks <= current, on hand of the current week.

    Store x SKU is the grain of Jennifer's pivot (rows = store, SKU, VSN, description, UPC), so the
    builder's zero-negative-on-hand rule applies at about the same grain as hers. The builder then
    sums to store x UPC. Rows whose UPC is 'NO UPC' (or blank) have no item key and can't match a
    promo item; they are counted in an INFO finding and not emitted.
    """
    agg: dict[tuple, list] = {}
    no_upc_rows, no_upc_units = 0, 0.0
    for ln in lines:
        if ln.week > current:
            continue
        key = item_key(ln.upc)
        if key is None:
            no_upc_rows += 1
            no_upc_units += ln.units
            continue
        store = store_key(BRANCH, ln.store)
        if store is None:
            continue
        a = agg.setdefault((store, key, ln.sku), [0.0, 0.0, set()])
        a[0] += ln.units
        if ln.week == current:
            a[1] += ln.oh
        if " Data wk" not in ln.source:  # a weekly file or a corrected week, not the Working file
            a[2].add(ln.source)
    if no_upc_rows:
        findings.append(Finding("INFO", "cgx.no_upc",
                                f"{no_upc_rows:,} CGX rows have no UPC ('NO UPC'); they can't match "
                                f"a promo item and were left out ({no_upc_units:,.0f} units).",
                                where=where, count=no_upc_rows))
    out = []
    for (store, key, sku), (sold, oh, srcs) in agg.items():
        src = f"{where} SKU {sku}" + (f" [{'; '.join(sorted(srcs))}]" if srcs else "")
        out.append(SourceRow(BRANCH, store, key, sold, oh, src))
    return out


def extract(cfg) -> Extract:
    """Read CGX for the week ending cfg.week_end. See the module docstring."""
    findings: list[Finding] = []
    pol = cfg.policy.get(BRANCH)
    extra = pol.extra if pol else {}
    mode = extra.get("source", "working")
    fix = bool(extra.get("fix_eom_as_weekly", False))
    current = week_number(cfg.week_end, cfg.fiscal_year_start)
    folder = Path(cfg.paths["cgx_weekly_dir"])

    # 1. Parse the weekly + month-end files and run the file-level checks.
    files = scan_folder(folder, cfg.fiscal_year_start.year, findings)
    for f in files:
        check_total_row(f, findings)
    copies = find_eom_copies(files, findings)

    # 2. Load store x SKU x week lines from the chosen source.
    if mode == "working":
        path = Path(cfg.paths["cgx_working"])
        where = f"{path.name} Data"
        lines = lines_from_working(path, vendor_variants(files), findings)
    elif mode == "weekly":
        where = "CGX weekly files"
        lines = lines_from_weekly(files)
        if not any(not f.is_month_end and f.first_week == current for f in files):
            findings.append(Finding("ERROR", "cgx.no_current_week",
                                    f"No CGX weekly file for week {current} in {folder}.",
                                    where=str(folder)))
    else:
        raise ValueError(f"policy.CGX.source must be 'working' or 'weekly', not {mode!r}")

    # 3. Checks on the loaded weeks, then the month-end reconciliation (before any correction).
    check_weeks(lines, current, where, findings)
    recon = reconcile_eom(files, lines, current, where, findings)

    # 4. Optional correction of a month-end file loaded as a week.
    if fix and copies:
        lines = fix_eom_as_weekly(lines, copies, recon, findings)

    rows = to_rows(lines, current, findings, where)
    meta = {
        "mode": mode,
        "week": current,
        "week_end": cfg.week_end,
        "fix_eom_as_weekly": fix,
        "files": [f.name for f in files],
        "eom_copies": {f"{v} wk{w}": e.name for (v, w), e in copies.items()},
        "raw_sold": sum(r.sold for r in rows),
        "raw_on_hand": sum(r.on_hand for r in rows),
    }
    return Extract(BRANCH, rows, findings, meta)
