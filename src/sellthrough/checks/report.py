"""Report-side checks: read a finished report (and the previous one) and list problems.

These work on Jennifer's hand-built report as it is today, before it goes out. Each check is a
small function that appends `Finding`s; `check_report(cfg)` runs them all. Errors seen in the
10/31 report (notes/1031-files/findings-1031.md) are named E1..E9 in the comments.

Levels: ERROR = the published numbers are wrong; WARN = needs a look; INFO = worth knowing.
"""
from __future__ import annotations

import datetime as dt
import difflib
from collections import Counter, defaultdict
from pathlib import Path

from .. import report_io as rio
from ..keys import norm_header
from ..model import BRANCHES, Finding
from ..report_io import Grid, cell

STALE_SHARE = 0.90        # share of unchanged store x item rows above which a branch looks stale
STALE_MIN_ROWS = 50       # don't judge staleness on a handful of rows
CLOSE_MATCH = 0.88        # difflib ratio for suggesting a renamed Summary / header
TOL = 0.5                 # unit tolerance when comparing cached values (they are whole units)


def _n(x: float) -> str:
    """Whole units with thousands separators; -0 shown as 0."""
    return f"{round(x) + 0:,}"


def _d(d: dt.date | None) -> str:
    return f"{d.month}/{d.day}/{d.year}" if d else "(no date)"


def _eq(a: float, b: float) -> bool:
    # % columns are fractions, unit columns whole numbers; a relative tolerance covers both.
    return abs(a - b) <= max(1e-6, 1e-9 * max(abs(a), abs(b)))


class _Report:
    """Everything read from one report file, read once and shared by the checks."""

    def __init__(self, path: Path):
        self.path = Path(path)
        self.week_end = rio.week_end_from_name(self.path)
        self.info = rio.workbook_info(self.path)
        self.grids: dict[str, Grid] = {t: rio.read_grid(self.path, t) for t in rio.grid_tabs(self.path)}
        self.data = rio.read_data(self.path)
        self.drills = {t: rio.read_drilldown(self.path, t) for t in rio.drilldown_tabs(self.path, self.info)}

    @property
    def label(self) -> str:
        return _d(self.week_end) if self.week_end else self.path.name

    def header_index(self) -> dict[str, list[tuple[str, rio.Group]]]:
        """norm(group name) -> [(tab, group)] for groups that read data (no Total / SUMMARY groups)."""
        idx: dict[str, list] = defaultdict(list)
        for tab, g in self.grids.items():
            for grp in g.groups:
                if not grp.is_total and not grp.is_placeholder:
                    idx[grp.key].append((tab, grp))
        return idx


def check_report(cfg) -> list[Finding]:
    """Run every report-side check on cfg.paths['report'] (and cfg.paths['previous_report'] if it exists)."""
    cur = _Report(cfg.paths["report"])
    prev_path = cfg.paths.get("previous_report")
    prev = _Report(prev_path) if prev_path and Path(prev_path).exists() else None
    week_end = cfg.week_end

    out: list[Finding] = []
    _check_file_date(cur, week_end, out)
    _check_last_report(cur, prev, week_end, out)       # E1
    _check_summaries(cur, prev, out)                    # E4, double counts
    _check_store_lists(cur, out)                        # stores missing from a tab, VALIDATE FALSE
    _check_regions(cur, out)                            # region NA stores
    _check_duplicates(cur, out)                         # E2 duplicates
    if prev:
        _check_stale_branches(cur, prev, out)           # E2 stale data, YTD down
        _check_week_over_week(cur, prev, out)           # real drops
    _check_drilldowns(cur, week_end, out)               # E8
    _check_pivots(cur, week_end, out)                   # E9
    _check_calc_mode(cur, out)
    return out


# ---------------------------------------------------------------------------------------------

def _check_file_date(cur: _Report, week_end: dt.date, out: list[Finding]) -> None:
    if cur.week_end and cur.week_end != week_end:
        out.append(Finding("WARN", "report.file_date",
                           f"The report file name says {_d(cur.week_end)} but this run is for the week ending "
                           f"{_d(week_end)}. Check that the right file is being checked.", cur.path.name))


# ---------------------------------------------------------------------------------------------
# E1: LAST REPORT provenance

def _block_rows(rows: list[tuple[str, str, rio.GridRow]]) -> dict[tuple[str, str], rio.GridRow]:
    return {(band, lbl): r for band, lbl, r in rows}


def _positional_match(lr_rows: dict, src_rows: dict, width: int) -> tuple[int, int]:
    """Compare the LAST REPORT block with another tab's subtotal rows column for column, the way
    the block is pasted today. Returns (columns that match in every row, columns with any value)."""
    filled = matched = 0
    for c in range(4, width):
        vals = [r.num(c) for r in lr_rows.values()]
        if not any(vals):
            continue
        filled += 1
        if all(k in src_rows and _eq(r.num(c), src_rows[k].num(c)) for k, r in lr_rows.items()):
            matched += 1
    return matched, filled


def _check_last_report(cur: _Report, prev: _Report | None, week_end: dt.date, out: list[Finding]) -> None:
    for tab, g in cur.grids.items():
        lr = g.last_report
        if lr is None:
            out.append(Finding("WARN", "report.last_report_missing",
                               f"The {tab} tab has no LAST REPORT block, so there is no week-over-week comparison.", tab))
            continue
        where_date = f"{tab}!{lr.date_cell or cell(lr.row, 1)}"

        if prev is None:
            # Without the previous report we can only sanity-check the date.
            if lr.date and lr.date >= week_end:
                out.append(Finding("WARN", "report.last_report_date",
                                   f"The LAST REPORT date on {tab} is {_d(lr.date)}, which is not before this "
                                   f"report's week end {_d(week_end)}. It should be the previous report's date.",
                                   where_date))
            continue

        # The date must be the previous report's week end.
        if prev.week_end and lr.date != prev.week_end:
            out.append(Finding("WARN", "report.last_report_date",
                               f"The LAST REPORT date on {tab} is {_d(lr.date)}, but the previous report is for "
                               f"{_d(prev.week_end)}. Update the date (and check the block was copied from that report).",
                               where_date))

        pg = prev.grids.get(tab)
        if pg is None:
            out.append(Finding("INFO", "report.last_report_unchecked",
                               f"The previous report has no {tab} tab, so the {tab} LAST REPORT block can't be checked.", tab))
            continue

        lr_rows = _block_rows(lr.rows())
        prev_rows = _block_rows(pg.subtotal_rows())

        # By header name: for each group, the 13 pasted rows must equal last report's subtotal
        # rows for the group with the same name on the same tab. This is what the block should hold.
        bad: list[tuple[float, str, float, float]] = []  # (abs diff, group, shown, should be)
        new_groups = []
        checked = 0
        for grp in g.groups:
            pgrp = pg.group(grp.name)
            if pgrp is None:
                new_groups.append(grp.name)
                continue
            pairs = [(lr_rows[k], prev_rows[k]) for k in lr_rows if k in prev_rows]
            vals = [x for a, b in pairs for x in (a.sold(grp), a.on_hand(grp), b.sold(pgrp), b.on_hand(pgrp))]
            if not any(vals):
                continue  # all zero both weeks: proves nothing either way
            checked += 1
            if not all(_eq(a.sold(grp), b.sold(pgrp)) and _eq(a.on_hand(grp), b.on_hand(pgrp)) for a, b in pairs):
                gt_lr = lr_rows.get(("BRANCH", "GRAND TOTALS"))
                gt_pv = prev_rows.get(("BRANCH", "GRAND TOTALS"))
                shown = gt_lr.sold(grp) if gt_lr else 0.0
                should = gt_pv.sold(pgrp) if gt_pv else 0.0
                bad.append((abs(shown - should), grp.name, shown, should))
        block = f"{tab}!{cell(lr.first_row, 4)}:{cell(lr.last_row, max(g.width - 1, 4))}"

        if new_groups:
            out.append(Finding("INFO", "report.last_report_new_groups",
                               f"{len(new_groups)} group(s) on {tab} are not in the previous report, so they have no "
                               f"last-week figures: {', '.join(new_groups)}.", tab, len(new_groups)))
        if not bad:
            out.append(Finding("INFO", "report.last_report_ok",
                               f"The LAST REPORT block on {tab} matches the {prev.label} {tab} subtotals "
                               f"({checked} groups with figures, matched by name).", block))
            continue

        # Something doesn't match. Find where the block came from: compare it, position by
        # position, with each tab of the previous report.
        scores = {}
        for ptab, pgrid in prev.grids.items():
            src = _block_rows(pgrid.subtotal_rows())
            scores[ptab] = _positional_match(lr_rows, src, max(g.width, pgrid.width))
        best_tab, (best_m, best_f) = max(scores.items(), key=lambda kv: (kv[1][0], kv[0] == tab))
        same_m, same_f = scores.get(tab, (0, 0))
        bad.sort(reverse=True)
        examples = "; ".join(f"{name} shows {_n(shown)} sold last report, the {prev.label} {tab} tab had {_n(should)}"
                             for _, name, shown, should in bad[:3])

        if best_tab != tab and best_f and best_m / best_f >= 0.8:
            opened_on = (f" The {prev.label} file opens on the {best_tab} tab, which is probably how it happened."
                         if prev.info.active_tab == best_tab else "")
            out.append(Finding(
                "ERROR", "report.last_report_wrong_tab",
                f"The LAST REPORT block on {tab} was copied from the previous report's {best_tab} tab, not its {tab} tab: "
                f"{best_m} of {best_f} filled columns match {prev.label} {best_tab} and {same_m} match {prev.label} {tab}. "
                f"Every 'TW vs LW' figure on {tab} is wrong ({len(bad)} of {checked} groups). "
                f"For example: {examples}. Re-paste the block from the {prev.label} {tab} tab.{opened_on}",
                block, len(bad)))
        else:
            out.append(Finding(
                "ERROR", "report.last_report_mismatch",
                f"The LAST REPORT block on {tab} doesn't match the {prev.label} report's {tab} subtotals for "
                f"{len(bad)} of {checked} groups (matched by group name). For example: {examples}. "
                f"Re-paste the block from the {prev.label} {tab} tab; if groups were added or moved, paste by group, not as one block.",
                block, len(bad)))


# ---------------------------------------------------------------------------------------------
# E4: Summary values vs grid headers

def _spelling(rows: list[dict], field: str = "Summary") -> str:
    """The most common original spelling of a field among rows."""
    return Counter(str(r[field]).strip() for r in rows).most_common(1)[0][0]


def _by_branch(rows: list[dict], key: str = "_sold") -> str:
    tot: dict[str, float] = defaultdict(float)
    for r in rows:
        tot[str(r["Branch"]).strip().upper()] += r[key]
    order = [b for b in BRANCHES if b in tot] + sorted(set(tot) - set(BRANCHES))
    return ", ".join(f"{b} {_n(tot[b])}" for b in order)


def _tab_names(keys: set[str]) -> str:
    return ", ".join(sorted(keys))


def _check_summaries(cur: _Report, prev: _Report | None, out: list[Finding]) -> None:
    idx = cur.header_index()
    by_summary: dict[str, list[dict]] = defaultdict(list)
    for r in cur.data:
        by_summary[r["_summary"]].append(r)

    # 1) Summary values (other than pivot-only rows) that no grid header picks up: their units
    #    are on no tab at all, and VALIDATE can't notice because it keys on the header text.
    for key, rows in sorted(by_summary.items()):
        grid_rows = [r for r in rows if r["_tab"] != rio.PIVOT_ONLY]
        if not grid_rows or key in idx:
            continue
        name = _spelling(grid_rows)
        tabs = Counter(str(r["Summary Tab"]).strip() for r in grid_rows)
        close = difflib.get_close_matches(key, list(idx), n=1, cutoff=CLOSE_MATCH)
        hint = ""
        if close:
            t, grp = idx[close[0]][0]
            hint = f" The closest header is '{grp.name}' on {t} (cell {cell(1, grp.col)}): if the Summary was renamed, rename the header to match (or change the Summary back)."
        sold = sum(r["_sold"] for r in grid_rows)
        oh = sum(r["_oh"] for r in grid_rows)
        out.append(Finding(
            "ERROR", "report.summary_unmatched",
            f"Summary '{name}' (Summary Tab {', '.join(tabs)}) matches no column header on any grid tab, so "
            f"{len(grid_rows)} data rows with {_n(sold)} units sold and {_n(oh)} on hand are missing from the report "
            f"(sold by branch: {_by_branch(grid_rows)}).{hint}",
            f"data!P (rows with Summary '{name}')", len(grid_rows)))

    # 2) Grid headers that match no data rows: usually the other half of a rename. A header that
    #    had data in the previous report lost it this week (WARN); one that was already empty is
    #    an old column waiting for cleanup (INFO).
    #    Units, not row counts, decide: 0/0 rows dropped by the zero-row cleanup lose nothing.
    prev_rows: Counter = Counter()
    prev_units: dict[str, list[float]] = defaultdict(lambda: [0.0, 0.0])
    for r in (prev.data if prev else []):
        prev_rows[r["_summary"]] += 1
        prev_units[r["_summary"]][0] += r["_sold"]
        prev_units[r["_summary"]][1] += r["_oh"]
    for key, places in sorted(idx.items()):
        if key in by_summary:
            continue
        close = difflib.get_close_matches(key, list(by_summary), n=1, cutoff=CLOSE_MATCH)
        hint = f" The closest Summary in the data tab is '{_spelling(by_summary[close[0]])}'." if close else ""
        had = prev_rows.get(key, 0)
        ps, po = prev_units[key] if key in prev_units else (0.0, 0.0)
        level = "WARN" if (ps or po or close or prev is None) else "INFO"
        if not prev:
            last = ""
        elif ps or po:
            last = f" The {prev.label} report had {had} data rows for it ({_n(ps)} sold / {_n(po)} on hand)."
        elif had:
            last = f" The {prev.label} report had {had} data rows for it, all 0 sold / 0 on hand, so nothing was lost."
        else:
            last = f" It had no data in the {prev.label} report either."
        for tab, grp in places:
            out.append(Finding(
                level, "report.header_no_data",
                f"The column '{grp.name}' on {tab} matches no Summary in the data tab, so it shows 0. "
                f"It may have been renamed or dropped from the item list.{hint}{last}",
                f"{tab}!{cell(1, grp.col)}"))

    # 3) A Summary with a column on more than one tab is counted on each of them.
    for key, places in sorted(idx.items()):
        tabs = sorted({t for t, _ in places})
        if len(tabs) < 2 or key not in by_summary:
            continue
        rows = by_summary[key]
        sold = sum(r["_sold"] for r in rows)
        oh = sum(r["_oh"] for r in rows)
        split = Counter(str(r["Summary Tab"]).strip() for r in rows)
        out.append(Finding(
            "WARN", "report.summary_on_two_tabs",
            f"'{places[0][1].name}' has a column on {' and '.join(tabs)}, so its {_n(sold)} sold / {_n(oh)} on hand "
            f"are counted on each tab. The data rows' Summary Tab says: "
            f"{', '.join(f'{k} {v} rows' for k, v in split.most_common())}. Keep the column on one tab only.",
            ", ".join(f"{t}!{cell(1, g.col)}" for t, g in places), len(rows)))

    # 4) Rows whose Summary Tab names a different tab from where the column actually is, and
    #    pivot-only rows that a grid column still pulls in by name.
    for key, places in sorted(idx.items()):
        tabs = {norm_header(t) for t, _ in places}
        rows = by_summary.get(key, [])
        name = places[0][1].name
        elsewhere = [r for r in rows if r["_tab"] not in tabs and r["_tab"] != rio.PIVOT_ONLY]
        if elsewhere:
            out.append(Finding(
                "WARN", "report.summary_tab_mismatch",
                f"{len(elsewhere)} data rows for '{name}' have Summary Tab "
                f"{', '.join(sorted({str(r['Summary Tab']).strip() for r in elsewhere}))}, but the column is on "
                f"{_tab_names({t for t, _ in places})}. They are counted there anyway; fix the Summary Tab in the item list if it is wrong.",
                f"data!Q (Summary '{name}')", len(elsewhere)))
        pivot_only = [r for r in rows if r["_tab"] == rio.PIVOT_ONLY]
        if pivot_only:
            out.append(Finding(
                "INFO", "report.pivot_only_in_grid",
                f"{len(pivot_only)} data rows for '{name}' are marked 'NA, PIVOT ONLY' but are still counted in the "
                f"{_tab_names({t for t, _ in places})} column ({_n(sum(r['_sold'] for r in pivot_only))} sold, "
                f"{_n(sum(r['_oh'] for r in pivot_only))} on hand), because the grids match on Summary only.",
                f"data!Q (Summary '{name}')", len(pivot_only)))


# ---------------------------------------------------------------------------------------------
# Stores missing from a tab's typed store list; VALIDATE FALSE; grid vs data

def _check_store_lists(cur: _Report, out: list[Finding]) -> None:
    for tab, g in cur.grids.items():
        keys = {grp.key: grp for grp in g.groups if not grp.is_total and not grp.is_placeholder}
        listed = {s.store_key for s in g.real_stores() if s.store_key}

        # Data rows for this tab's groups whose store has no row on the tab.
        missing: dict[str, dict] = {}
        data_tot: dict[str, list[float]] = defaultdict(lambda: [0.0, 0.0])
        for r in cur.data:
            grp = keys.get(r["_summary"])
            if grp is None:
                continue
            data_tot[grp.key][0] += r["_sold"]
            data_tot[grp.key][1] += r["_oh"]
            if r["_store_key"] in listed or not (r["_sold"] or r["_oh"]):
                continue
            m = missing.setdefault(r["_store_key"], {"name": str(r["Store Name"]).strip(), "branch": r["Branch"],
                                                      "groups": defaultdict(lambda: [0.0, 0.0])})
            m["groups"][grp.name][0] += r["_sold"]
            m["groups"][grp.name][1] += r["_oh"]
        if missing:
            parts = []
            for sk, m in sorted(missing.items()):
                gtxt = "; ".join(f"{gname} {_n(s)} sold / {_n(o)} OH" for gname, (s, o) in m["groups"].items())
                parts.append(f"{sk} {m['name']} ({gtxt})")
            sold = sum(s for m in missing.values() for s, _ in m["groups"].values())
            oh = sum(o for m in missing.values() for _, o in m["groups"].values())
            out.append(Finding(
                "WARN", "report.store_not_on_tab",
                f"{len(missing)} store(s) have data for {tab} groups but no row on the {tab} tab, so "
                f"{_n(sold)} sold / {_n(oh)} on hand are left out of it: {', '.join(parts)}. Add the store row(s).",
                f"{tab}!A:D", len(missing)))

        # VALIDATE FALSE cells (the sheet's own check), with the variance next to them.
        if g.validate:
            for grp in g.groups:
                flags = [g.validate.get(grp.sold_col), g.validate.get(grp.oh_col)]
                if False not in flags:
                    continue
                var = g.variance
                vs = f"{_n(var.sold(grp))} sold / {_n(var.on_hand(grp))} on hand" if var else "unknown"
                causes = [f"{sk}" for sk, m in sorted(missing.items()) if grp.name in m["groups"]]
                cause = f" Stores not on the tab with data for it: {', '.join(causes)}." if causes else ""
                out.append(Finding(
                    "WARN", "report.validate_false",
                    f"VALIDATE is FALSE for '{grp.name}' on {tab}: the tab differs from the data tab by {vs}.{cause}",
                    f"{tab}!{cell(g.validate.row, grp.sold_col)}:{cell(g.validate.row, grp.oh_col)}"))

        # Our own check against the data tab, independent of cached check rows. A difference
        # that VALIDATE doesn't show means the cached values are stale (manual calc, no F9).
        gt = g.branch.grand_total if g.branch else None
        if gt:
            for gk, grp in keys.items():
                ds, do = data_tot.get(gk, [0.0, 0.0])
                gs, go = gt.sold(grp), gt.on_hand(grp)
                flagged = g.validate is not None and False in (g.validate.get(grp.sold_col), g.validate.get(grp.oh_col))
                missing_s = sum(m["groups"][grp.name][0] for m in missing.values() if grp.name in m["groups"])
                missing_o = sum(m["groups"][grp.name][1] for m in missing.values() if grp.name in m["groups"])
                # Explained by missing stores -> already reported above.
                if abs(ds - gs - missing_s) <= TOL and abs(do - go - missing_o) <= TOL:
                    continue
                if not flagged:
                    out.append(Finding(
                        "WARN", "report.grid_vs_data",
                        f"On {tab}, '{grp.name}' grand total is {_n(gs)} sold / {_n(go)} on hand, but the data tab adds "
                        f"up to {_n(ds)} / {_n(do)}. The workbook probably wasn't recalculated (press F9) after the data was pasted.",
                        f"{tab}!{cell(gt.row, grp.sold_col)}"))

        # RBM grand total should equal the Branch grand total (stores outside every RBM region break this).
        if g.rbm and g.rbm.grand_total and gt:
            diffs = [grp.name for grp in g.groups
                     if abs(g.rbm.grand_total.sold(grp) - gt.sold(grp)) > TOL
                     or abs(g.rbm.grand_total.on_hand(grp) - gt.on_hand(grp)) > TOL]
            if diffs:
                out.append(Finding(
                    "WARN", "report.rbm_vs_branch",
                    f"On {tab}, the RBM grand total differs from the Branch grand total for {len(diffs)} group(s) "
                    f"({', '.join(diffs[:8])}{'...' if len(diffs) > 8 else ''}), usually because a store has a region "
                    f"that isn't one of the RBM rows.",
                    f"{tab}!{g.rbm.grand_total.row}", len(diffs)))


def _check_regions(cur: _Report, out: list[Finding]) -> None:
    """Stores whose region is not an RBM row (e.g. 'NA'): they count in the branch subtotals only."""
    rbm = set(rio.RBM_LABELS) - {"GRAND TOTALS"}
    for tab, g in cur.grids.items():
        odd = [s for s in g.real_stores() if s.region.upper() not in rbm]
        if not odd:
            continue
        groups = [grp for grp in g.groups if not grp.is_total and not grp.is_placeholder]
        parts = [f"{s.store_key or s.store} {s.name} (region '{s.region}', {_n(sum(s.sold(grp) for grp in groups))} sold, "
                 f"row {s.row})" for s in odd]
        out.append(Finding(
            "INFO", "report.store_region_na",
            f"{len(odd)} store(s) on {tab} have a region that has no RBM subtotal row, so they appear in the branch "
            f"subtotals but not the RBM subtotals: {', '.join(parts)}.",
            f"{tab}!A", len(odd)))


# ---------------------------------------------------------------------------------------------
# E2: duplicates, stale branch data, YTD going down

def _check_duplicates(cur: _Report, out: list[Finding]) -> None:
    rows_by_key: dict[tuple, list[dict]] = defaultdict(list)
    for r in cur.data:
        rows_by_key[rio.data_row_key(r)].append(r)
    dup_by_branch: dict[str, list[tuple]] = defaultdict(list)
    for k, rows in rows_by_key.items():
        if len(rows) > 1:
            dup_by_branch[k[0]].append(k)
    for branch, keys in sorted(dup_by_branch.items()):
        extra_sold = sum(sum(r["_sold"] for r in rows_by_key[k][1:]) for k in keys)
        ex = []
        for k in keys[:3]:
            rr = rows_by_key[k]
            vals = " and ".join(_n(r["_sold"]) + "/" + _n(r["_oh"]) for r in rr)
            ex.append(f"store {k[1]} UPC {k[2]} on rows {', '.join(str(r['_row']) for r in rr)} ({vals} sold/OH)")
        out.append(Finding(
            "ERROR", "report.duplicate_rows",
            f"{branch} has {len(keys)} store x UPC combinations that appear more than once in the data tab, so the "
            f"grids add them twice (the repeat rows carry {_n(extra_sold)} units sold). Examples: {'; '.join(ex)}. "
            f"Check the {branch} combine file before pasting.",
            f"data (Branch {branch})", len(keys)))


def _keyed_totals(data: list[dict]) -> dict[tuple, tuple[float, float]]:
    tot: dict[tuple, list[float]] = defaultdict(lambda: [0.0, 0.0])
    for r in data:
        t = tot[rio.data_row_key(r)]
        t[0] += r["_sold"]
        t[1] += r["_oh"]
    return {k: (s, o) for k, (s, o) in tot.items()}


def _check_stale_branches(cur: _Report, prev: _Report, out: list[Finding]) -> None:
    a, b = _keyed_totals(cur.data), _keyed_totals(prev.data)
    branches = sorted({k[0] for k in a} | {k[0] for k in b},
                      key=lambda x: (BRANCHES.index(x) if x in BRANCHES else 99, x))
    for br in branches:
        common = [k for k in a if k[0] == br and k in b]
        same = sum(1 for k in common if _eq(a[k][0], b[k][0]) and _eq(a[k][1], b[k][1]))
        cur_rows = sum(1 for k in a if k[0] == br)
        if len(common) >= STALE_MIN_ROWS and same / len(common) >= STALE_SHARE:
            out.append(Finding(
                "ERROR", "report.branch_stale",
                f"{br} data looks unchanged since the {prev.label} report: {_n(same)} of {_n(len(common))} store x UPC "
                f"rows ({same / len(common):.0%}) have exactly the same SOLD and ON HAND; only "
                f"{_n(len(common) - same)} changed and {_n(cur_rows - len(common))} are new. Check that this week's {br} file was loaded and the combine recalculated.",
                f"data (Branch {br})", same))

        # YTD sold can only go up (returns aside); a branch total falling means lost rows or old data.
        s_now = sum(r["_sold"] for r in cur.data if str(r["Branch"]).strip().upper() == br)
        s_prev = sum(r["_sold"] for r in prev.data if str(r["Branch"]).strip().upper() == br)
        if s_now < s_prev - TOL:
            out.append(Finding(
                "ERROR", "report.branch_ytd_down",
                f"{br} year-to-date units sold went down, from {_n(s_prev)} in the {prev.label} report to {_n(s_now)}. "
                f"YTD sales can't fall; rows are missing or the data is old.",
                f"data (Branch {br})"))
        if s_prev and not cur_rows:
            out.append(Finding("ERROR", "report.branch_missing",
                               f"{br} has no rows in the data tab (the {prev.label} report had {_n(s_prev)} units sold).",
                               "data"))


def _check_week_over_week(cur: _Report, prev: _Report, out: list[Finding]) -> None:
    """Grid totals vs the previous report, same tab and same group name (not by position)."""
    for tab, g in cur.grids.items():
        pg = prev.grids.get(tab)
        if pg is None or not g.branch or not pg.branch:
            continue
        real = [grp for grp in g.groups if not grp.is_placeholder]
        tot_now = tot_prev = 0.0
        for grp in real:
            pgrp = pg.group(grp.name)
            if pgrp is None:
                continue
            rows = [(lbl, g.branch.rows.get(lbl), pg.branch.rows.get(lbl)) for lbl in rio.BRANCH_LABELS]
            rows = [(lbl, r, p) for lbl, r, p in rows if r and p]
            if not grp.is_total:
                gt = g.branch.grand_total
                pgt = pg.branch.grand_total
                if gt and pgt:
                    tot_now += gt.sold(grp)
                    tot_prev += pgt.sold(pgrp)
            drops = [(lbl, p.sold(pgrp), r.sold(grp)) for lbl, r, p in rows if r.sold(grp) < p.sold(pgrp) - TOL]
            if not drops:
                continue
            gt_drop = next((d for d in drops if d[0] == "GRAND TOTALS"), None)
            br_drops = [d for d in drops if d[0] != "GRAND TOTALS"]
            head = (f"total {_n(gt_drop[1])} -> {_n(gt_drop[2])}" if gt_drop else
                    f"total {_n(pg.branch.grand_total.sold(pgrp))} -> {_n(g.branch.grand_total.sold(grp))}")
            to_zero = any(new == 0 for _, _, new in br_drops)
            out.append(Finding(
                "WARN", "report.wow_sold_down",
                f"On {tab}, '{grp.name}' units sold went down since {prev.label} ({head}; "
                f"{', '.join(f'{lbl} {_n(old)} -> {_n(new)}' for lbl, old, new in br_drops) or 'no single branch'}). "
                f"YTD sold shouldn't fall"
                f"{': a branch dropping to 0 usually means its rows are missing from the data tab or the Summary was renamed' if to_zero else '; check for missing rows or returns'}.",
                f"{tab}!{cell(g.branch.grand_total.row if g.branch.grand_total else g.branch.title_row, grp.sold_col)}"))
        out.append(Finding(
            "INFO", "report.wow_total",
            f"{tab}: total units sold {_n(tot_prev)} ({prev.label}) -> {_n(tot_now)} ({cur.label}), "
            f"same groups matched by name, Total groups excluded.", tab))
        gone = [pgrp.name for pgrp in pg.groups if g.group(pgrp.name) is None]
        if gone:
            out.append(Finding("INFO", "report.groups_removed",
                               f"{len(gone)} group(s) on the {prev.label} {tab} tab are gone this week: {', '.join(gone)}.",
                               tab, len(gone)))


# ---------------------------------------------------------------------------------------------
# E8: Clinique / Estee Lauder drilldowns

def _check_drilldowns(cur: _Report, week_end: dt.date, out: list[Finding]) -> None:
    idx = cur.header_index()
    for tab, d in cur.drills.items():
        if d.as_of != week_end:
            out.append(Finding(
                "WARN", "report.drilldown_date",
                f"The '{tab}' tab's as-of date is {_d(d.as_of)}, not this report's week end {_d(week_end)}, "
                f"so its weeks/days to Christmas are off. Update the date.",
                f"'{tab}'!{d.as_of_cell or 'D1'}"))

        # The drilldown should add up to the grid group of the same name (e.g. SETS 'Clinique Sets').
        places = idx.get(norm_header(tab))
        if not places:
            out.append(Finding("INFO", "report.drilldown_unmatched",
                               f"No grid column is named '{tab}', so the drilldown's totals can't be checked.", f"'{tab}'"))
            continue
        gtab, grp = places[0]
        gt = cur.grids[gtab].branch.grand_total
        gs, go = gt.sold(grp), gt.on_hand(grp)
        if d.total_sold >= gs - TOL and d.total_on_hand >= go - TOL:
            continue

        # Explain the gap: stores with data for these UPCs that the drilldown doesn't list, and
        # Summary rows whose UPC has no column on the drilldown.
        upcs = {it.upc_key for it in d.items}
        listed = {s.store_key for s in d.stores if s.store_key}
        rows = [r for r in cur.data if r["_summary"] == grp.key]
        miss_store: dict[str, list[float]] = defaultdict(lambda: [0.0, 0.0])
        miss_item: dict[str, list[float]] = defaultdict(lambda: [0.0, 0.0])
        for r in rows:
            if r["_upc_key"] not in upcs:
                miss_item[str(r["UPC"])][0] += r["_sold"]
                miss_item[str(r["UPC"])][1] += r["_oh"]
            elif r["_store_key"] not in listed:
                miss_store[r["_store_key"]][0] += r["_sold"]
                miss_store[r["_store_key"]][1] += r["_oh"]
        why = []
        ms = [(k, v) for k, v in sorted(miss_store.items()) if v[0] or v[1]]
        if ms:
            why.append(f"{len(ms)} store(s) with data are not listed on it: "
                       + ", ".join(f"{k} ({_n(s)}/{_n(o)})" for k, (s, o) in ms[:15]) + ("..." if len(ms) > 15 else ""))
        mi = [(k, v) for k, v in sorted(miss_item.items()) if v[0] or v[1]]
        if mi:
            why.append(f"{len(mi)} UPC(s) have no column: " + ", ".join(f"{k} ({_n(s)}/{_n(o)})" for k, (s, o) in mi[:10]))
        out.append(Finding(
            "WARN", "report.drilldown_short",
            f"The '{tab}' tab adds up to {_n(d.total_sold)} sold / {_n(d.total_on_hand)} on hand, but the "
            f"'{grp.name}' column on {gtab} has {_n(gs)} / {_n(go)} ({_n(gs - d.total_sold)} sold / "
            f"{_n(go - d.total_on_hand)} on hand short). " + (" ".join(why) + " (sold/OH)." if why else ""),
            f"'{tab}'!{d.gt_row}:{d.gt_row}" if d.gt_row else f"'{tab}'"))


# ---------------------------------------------------------------------------------------------
# E9: pivots; calc mode

def _check_pivots(cur: _Report, week_end: dt.date, out: list[Finding]) -> None:
    n_data = len(cur.data)
    for pc in cur.info.pivot_caches:
        sheets = ", ".join(pc.pivot_sheets) or "(no pivot table found)"
        if pc.refreshed and pc.refreshed.date() < week_end:
            out.append(Finding(
                "WARN", "report.pivot_stale",
                f"The pivots on {sheets} were last refreshed {_d(pc.refreshed.date())}, before this report's week end "
                f"{_d(week_end)}, so they show old numbers. Refresh them (Data > Refresh All).",
                sheets))
        rows = pc.source_rows
        if pc.source_sheet == rio.DATA_TAB and rows is not None and rows < n_data:
            out.append(Finding(
                "WARN", "report.pivot_range_short",
                f"The pivots on {sheets} read the fixed range {pc.source_sheet}!{pc.source_ref} ({_n(rows)} data rows; the cache holds "
                f"{_n(pc.record_count or 0)} records), but the "
                f"data tab has {_n(n_data)} rows, so even after a refresh {_n(n_data - rows)} rows are left out. "
                f"Change the pivot source to cover the whole data tab (better: make it a Table).",
                f"{pc.source_sheet}!{pc.source_ref}", n_data - rows))


def _check_calc_mode(cur: _Report, out: list[Finding]) -> None:
    if cur.info.calc_mode == "manual":
        out.append(Finding(
            "INFO", "report.calc_manual",
            "The workbook is saved in manual calculation mode, so the values on the grid tabs are only as fresh as the "
            "last F9. These checks read the saved values; press F9 and save before sending.",
            "xl/workbook.xml calcPr"))
