"""Generate `Promo Sell Through by Store <year>-<MMDD>.xlsx` (plan step 5).

Input: the week's `data <year>-<MMDD>.xlsx` (written by `build`), the masters, and last week's
report (for the LAST REPORT blocks). Output: a workbook with the same tabs and layout as
Jennifer's report (notes/1031-files/final-report.md section 2), so `check` and next week's run
can read it the same way:

  SETS, LTD ED, LAUNCH   store x group grids. Same SUMIFS formulas as today, each saved with its
                         computed value, so the numbers are right when the file opens even in
                         manual calc mode.
  data                   the build's rows.
  Clinique Sets, Estee Lauder Sets   per-item drilldowns (one 2-column group per UPC).

What it does differently from the hand-made report, on purpose (decided 2026-11-12):
  - Store rows: every Include=Y store in stores.xlsx plus any store in data, the same rows on
    every tab, sorted Region > Branch > Store Name. No store is silently left out.
  - Column groups: one per Summary value, on the tab named by the item's Summary Tab
    (promo_items.xlsx), alphabetical. 'Total' groups come from [report.total_groups] in the
    config. A renamed Summary can't silently drop out of a grid.
  - LAST REPORT: last week's subtotal rows matched by tab and group name, never by position (E1).
  - No pivot tabs yet (Python can't create pivots; see plan step 5). The always-zero SUMMARY
    placeholder group and the 'blank' filler rows are left out.
"""
from __future__ import annotations

import datetime as dt
from collections import defaultdict
from dataclasses import dataclass, field
from pathlib import Path

import xlsxwriter

from . import report_io as rio
from .keys import item_key, norm_header, number
from .model import Finding, Item, Store

GRID_TABS = {"sets": "SETS", "ltd ed": "LTD ED", "launch": "LAUNCH"}  # norm Summary Tab -> tab
RBM = ("CENTRAL", "EAST", "SOUTH", "WEST", "EUROPE", "PAC", "ECOM")
BRANCH_ORDER = ("AAFES", "NAVY", "MCX", "CGX")
FIRST_GROUP_COL = 4  # column E

# Data-tab columns the formulas point at (letters), checked against DATA_COLUMNS at write time.
_DATA_LETTER = {"Store": "D", "UPC": "L", "Summary": "P", "SOLD": "R", "ON HAND": "S"}

DEFAULT_DRILLDOWNS = {
    "Clinique Sets": {"summary": "CLINIQUE SETS", "title": "Clinique Gift Set Sell Through as of "},
    "Estee Lauder Sets": {"summary": "ESTEE LAUDER SETS",
                          "title": "Estee Lauder Gift Set Sell Through as of "},
}


# ---------------------------------------------------------------------------------------------
# keys that behave like Excel's SUMIFS matching

def _store_match(v) -> str:
    """Store as SUMIFS compares it: '01100', 1100 and 1100.0 are equal; text case-insensitive."""
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = str(v).strip()
    return (s.lstrip("0") or "0") if s.isdigit() else s.casefold()


def _summary_match(v) -> str:
    return "" if v is None else str(v).casefold()


# ---------------------------------------------------------------------------------------------
# layout model

@dataclass
class GroupSpec:
    name: str                          # header text (row 1)
    siblings: tuple[str, str] | None = None  # set for a 'Total' group: the two groups it adds

    @property
    def key(self) -> str:
        return norm_header(self.name)


@dataclass
class StoreSpec:
    region: str
    branch: str
    store: str   # as shown in column C (text)
    name: str

    @property
    def match(self) -> str:
        return _store_match(self.store)


@dataclass
class Sums:
    """Cached values for the formulas, computed from the data rows the way SUMIFS would."""
    by_store_summary: dict = field(default_factory=lambda: defaultdict(lambda: [0.0, 0.0]))
    by_summary: dict = field(default_factory=lambda: defaultdict(lambda: [0.0, 0.0]))
    by_store_upc: dict = field(default_factory=lambda: defaultdict(lambda: [0.0, 0.0]))

    @classmethod
    def of(cls, data: list[dict]) -> "Sums":
        s = cls()
        for d in data:
            st, sm, up = _store_match(d["Store"]), _summary_match(d["Summary"]), item_key(d["UPC"])
            sold, oh = number(d["SOLD"]), number(d["ON HAND"])
            for acc, k in ((s.by_store_summary, (st, sm)), (s.by_summary, sm), (s.by_store_upc, (st, up))):
                acc[k][0] += sold
                acc[k][1] += oh
        return s


def plan_groups(items: list[Item], cfg_report: dict, previous: dict[str, rio.Grid],
                findings: list[Finding]) -> dict[str, list[GroupSpec]]:
    """Column groups per grid tab, from the items' Summary / Summary Tab."""
    names: dict[str, dict[str, str]] = {t: {} for t in GRID_TABS.values()}  # tab -> key -> name
    pivot_only: set[str] = set()
    for it in items:
        tab = GRID_TABS.get(norm_header(it.summary_tab))
        if not it.summary:
            continue
        if tab is None:
            pivot_only.add(it.summary)
            continue
        names[tab].setdefault(norm_header(it.summary), it.summary)

    # Prefer last week's header spelling ('Clinique Sets' rather than 'CLINIQUE SETS') when it is
    # the same text apart from case, so the grids look as they did.
    for tab, keyed in names.items():
        prev = previous.get(tab)
        if prev:
            for g in prev.groups:
                if g.key in keyed and g.name.casefold() == keyed[g.key].casefold():
                    keyed[g.key] = g.name

    totals_cfg = cfg_report.get("total_groups", {})
    out: dict[str, list[GroupSpec]] = {}
    for tab, keyed in names.items():
        totals = totals_cfg.get(tab, {})
        # A Total group's siblings always get a column, even with no items (Kylie Fragrance Sets).
        for parts in totals.values():
            for p in parts:
                keyed.setdefault(norm_header(p), p)
        groups = [GroupSpec(keyed[k]) for k in sorted(keyed)]
        for tname, parts in totals.items():
            a, b = (norm_header(p) for p in parts)
            pos = max(i for i, g in enumerate(groups) if g.key in (a, b))
            groups.insert(pos + 1, GroupSpec(tname, (keyed[a], keyed[b])))
        out[tab] = groups

    only = sorted(pivot_only - {n for keyed in names.values() for n in keyed.values()})
    if only:
        findings.append(Finding("INFO", "report.pivot_only_summaries",
                                f"{len(only)} Summary values have Summary Tab 'NA, PIVOT ONLY' and no grid "
                                f"column: {', '.join(only)}.", count=len(only)))
    return out


def plan_stores(stores: list[Store], data: list[dict], findings: list[Finding]) -> list[StoreSpec]:
    """Every Include=Y master store plus any store with data rows, sorted Region > Branch > Name."""
    out: dict[tuple, StoreSpec] = {}
    for s in stores:
        if s.include:
            out[(s.branch.upper(), _store_match(s.store))] = StoreSpec(s.region, s.branch.upper(), s.store, s.name)
    extra = 0
    for d in data:
        b = str(d["Branch"] or "").upper()
        k = (b, _store_match(d["Store"]))
        if k not in out:
            store = d["Store"]
            store = str(int(store)) if isinstance(store, float) and store.is_integer() else str(store)
            out[k] = StoreSpec(str(d["Region"] or ""), b, store, str(d["Store Name"] or ""))
            extra += 1
    if extra:
        findings.append(Finding("WARN", "report.store_not_on_master",
                                f"{extra} stores have data rows but are not on stores.xlsx; added to the "
                                "grids with the Region and Store Name from the data tab.", count=extra))
    odd = [s for s in out.values() if s.region.upper() not in RBM]
    if odd:
        findings.append(Finding("WARN", "report.region_not_rbm",
                                f"{len(odd)} stores have a Region that is not one of {', '.join(RBM)}, so they "
                                "count in the Branch subtotals but in no RBM subtotal: "
                                + "; ".join(f"{s.branch} {s.store} {s.name} ({s.region or 'blank'})" for s in odd[:10]),
                                count=len(odd)))
    return sorted(out.values(), key=lambda s: (s.region.upper(), s.branch, s.name.upper(), s.match))


# ---------------------------------------------------------------------------------------------
# writer

class _Fmt:
    def __init__(self, wb):
        base = {"font_name": "Calibri", "font_size": 10}
        f = lambda **kw: wb.add_format({**base, **kw})
        self.text = f()
        self.store = f(num_format="@")
        self.num = f(num_format="#,##0")
        self.pct = f(num_format="0%")
        self.bold = f(bold=True)
        self.hdr1 = f(bold=True, align="center")
        self.hdr1_first = f(bold=True, align="center")
        self.hdr2 = f(bold=True, text_wrap=True, valign="bottom")
        self.hdr2_first = f(bold=True, text_wrap=True, valign="bottom", left=2)
        self.num_first = f(num_format="#,##0", left=2)
        self.rbm_title = f(bold=True, bg_color="#CCFFCC")
        self.rbm_gt = f(bold=True, num_format="#,##0", bg_color="#CCFFCC")
        self.rbm_gt_pct = f(bold=True, num_format="0%", bg_color="#CCFFCC")
        self.br_title = f(bold=True, bg_color="#DCE6F1")
        self.br_gt = f(bold=True, num_format="#,##0", bg_color="#DCE6F1")
        self.br_gt_pct = f(bold=True, num_format="0%", bg_color="#DCE6F1")
        self.last_num = f(num_format="#,##0", font_color="#0000FF")
        self.last_pct = f(num_format="0%", font_color="#0000FF")
        self.last_bold = f(bold=True, num_format="#,##0", font_color="#0000FF")
        self.date = f(num_format="d-mmm", bold=True)
        self.date_dd = f(num_format="mm-dd-yy", bold=True)
        self.dec = f(num_format="0")
        self.item_hdr = f(bold=True, align="center", bg_color="#CCFFFF", text_wrap=True)


def _col(c: int) -> str:
    return rio.col_letter(c)


def _pct(s: float, oh: float) -> float:
    return s / (s + oh) if (s + oh) else 0.0


def _write_grid(wb, ws, fmt: _Fmt, tab: str, groups: list[GroupSpec], stores: list[StoreSpec],
                sums: Sums, prev: rio.Grid | None, prev_date: dt.date | None,
                findings: list[Finding], cleanup: bool = False) -> None:
    D = _DATA_LETTER
    gcol = {g.name: FIRST_GROUP_COL + 3 * i for i, g in enumerate(groups)}  # Sold column (0-based)
    last_col = FIRST_GROUP_COL + 3 * len(groups) - 1
    helper = last_col + 1

    # Header rows.
    for c, h in enumerate(("REGION", "Branch", "Store", "Store Name")):
        ws.write_string(1, c, h, fmt.hdr2)
    for g in groups:
        c = gcol[g.name]
        ws.write_string(0, c + 1, g.name, fmt.hdr1)
        ws.write_string(1, c, "Sold", fmt.hdr2_first)
        ws.write_string(1, c + 1, "On Hand", fmt.hdr2)
        ws.write_string(1, c + 2, "%", fmt.hdr2)
    ws.set_row(1, 30)

    # Store rows (Excel rows 3..), with cached values.
    first = 3
    vals: dict[tuple[int, str], list[float]] = {}  # (excel row, group) -> [sold, oh]
    for i, s in enumerate(stores):
        r = first + i
        ws.write_string(r - 1, 0, s.region, fmt.text)
        ws.write_string(r - 1, 1, s.branch, fmt.text)
        ws.write_string(r - 1, 2, s.store, fmt.store)
        ws.write_string(r - 1, 3, s.name, fmt.text)
        for g in groups:
            c = gcol[g.name]
            S, O, P = _col(c), _col(c + 1), _col(c + 2)
            if g.siblings:
                a, b = (vals[(r, x)] for x in g.siblings)
                v = [a[0] + b[0], a[1] + b[1]]
                ca, cb = gcol[g.siblings[0]], gcol[g.siblings[1]]
                fs = f"={_col(ca)}{r}+{_col(cb)}{r}"
                fo = f"={_col(ca + 1)}{r}+{_col(cb + 1)}{r}"
            else:
                v = list(sums.by_store_summary.get((s.match, _summary_match(g.name)), (0.0, 0.0)))
                fs = f"=SUMIFS(data!${D['SOLD']}:${D['SOLD']},data!${D['Store']}:${D['Store']},$C{r},data!${D['Summary']}:${D['Summary']},{O}$1)"
                fo = f"=SUMIFS(data!${D['ON HAND']}:${D['ON HAND']},data!${D['Store']}:${D['Store']},$C{r},data!${D['Summary']}:${D['Summary']},{O}$1)"
            vals[(r, g.name)] = v
            ws.write_formula(r - 1, c, fs, fmt.num_first, v[0])
            ws.write_formula(r - 1, c + 1, fo, fmt.num, v[1])
            ws.write_formula(r - 1, c + 2, f"=IFERROR({S}{r}/({S}{r}+{O}{r}),0)", fmt.pct, _pct(*v))
        row_total = sum(vals[(r, g.name)][0] + vals[(r, g.name)][1] + _pct(*vals[(r, g.name)]) for g in groups)
        ws.write_formula(r - 1, helper, f"=SUM({_col(FIRST_GROUP_COL)}{r}:{_col(last_col)}{r})", fmt.num, row_total)
    last = first + len(stores) - 1

    def band_values(attr: str, label: str, g: GroupSpec) -> list[float]:
        rows = [first + i for i, s in enumerate(stores) if getattr(s, attr).upper() == label]
        return [sum(vals[(r, g.name)][k] for r in rows) for k in (0, 1)]

    def write_band(title_row: int, title: str, labels: tuple[str, ...], key_col: str, attr: str,
                   title_fmt, gt_fmt, gt_pct_fmt) -> dict[str, tuple[int, dict]]:
        ws.write_string(title_row - 1, 0, title, title_fmt)
        out = {}
        for j, lbl in enumerate(labels):
            r = title_row + 1 + j
            ws.write_string(r - 1, 0, lbl, fmt.text)
            rv = {}
            for g in groups:
                c = gcol[g.name]
                S, O = _col(c), _col(c + 1)
                v = band_values(attr, lbl, g)
                rv[g.name] = v
                for k, cc in enumerate((c, c + 1)):
                    L = _col(cc)
                    ws.write_formula(r - 1, cc, f"=SUMIF(${key_col}${first}:${key_col}${last},$A{r},{L}${first}:{L}${last})",
                                     fmt.num_first if k == 0 else fmt.num, v[k])
                ws.write_formula(r - 1, c + 2, f"=IFERROR({S}{r}/({S}{r}+{O}{r}),0)", fmt.pct, _pct(*v))
            out[lbl] = (r, rv)
        gt = title_row + 1 + len(labels)
        ws.write_string(gt - 1, 0, "GRAND TOTALS", gt_fmt)
        rv = {}
        for g in groups:
            c = gcol[g.name]
            S, O = _col(c), _col(c + 1)
            v = [sum(out[l][1][g.name][k] for l in labels) for k in (0, 1)]
            rv[g.name] = v
            for cc, k in ((c, 0), (c + 1, 1)):
                L = _col(cc)
                ws.write_formula(gt - 1, cc, f"=SUM({L}{title_row + 1}:{L}{gt - 1})", gt_fmt, v[k])
            ws.write_formula(gt - 1, c + 2, f"=IFERROR({S}{gt}/({S}{gt}+{O}{gt}),0)", gt_pct_fmt, _pct(*v))
        out["GRAND TOTALS"] = (gt, rv)
        return out

    rbm_title = last + 3
    rbm = write_band(rbm_title, "SUBTOTALS BY RBM", RBM, "A", "region", fmt.rbm_title, fmt.rbm_gt, fmt.rbm_gt_pct)
    br_title = rbm["GRAND TOTALS"][0] + 2
    br = write_band(br_title, "SUBTOTALS BY BRANCH", BRANCH_ORDER, "B", "branch", fmt.br_title, fmt.br_gt, fmt.br_gt_pct)
    br_gt = br["GRAND TOTALS"][0]

    # Check rows: the tab's grand total against the data tab, per group (not for Total groups).
    chk = br_gt + 3
    ws.write_string(chk - 1, 3, "from Item Sales for Check", fmt.text)
    ws.write_string(chk, 3, "VALIDATE", fmt.text)
    ws.write_string(chk + 1, 3, "variance, this tab vs. item sales for check", fmt.text)
    bad = []
    for g in groups:
        if g.siblings:
            continue
        c = gcol[g.name]
        O = _col(c + 1)
        want = sums.by_summary.get(_summary_match(g.name), (0.0, 0.0))
        got = br["GRAND TOTALS"][1][g.name]
        for k, (cc, col) in enumerate(((c, D["SOLD"]), (c + 1, D["ON HAND"]))):
            L = _col(cc)
            ws.write_formula(chk - 1, cc, f"=SUMIF(data!${D['Summary']}:${D['Summary']},{O}$1,data!${col}:${col})", fmt.num, want[k])
            ok = abs(want[k] - got[k]) < 1e-6
            ws.write_formula(chk, cc, f"={L}{chk}={L}{br_gt}", fmt.text, ok)
            ws.write_formula(chk + 1, cc, f"={L}{br_gt}-{L}{chk}", fmt.num, got[k] - want[k])
            if not ok:
                bad.append(f"{g.name} {'Sold' if k == 0 else 'On Hand'} {got[k] - want[k]:+,.0f}")
    if bad:
        findings.append(Finding("ERROR", "report.validate",
                                f"{tab}: the grid total differs from the data tab for {'; '.join(bad)}.",
                                where=f"{tab} row {chk + 1}", count=len(bad)))

    # LAST REPORT: last week's subtotals for the same tab and group name, as values (blue).
    lr = chk + 4
    ws.write_string(lr - 1, 0, "LAST REPORT ", fmt.bold)
    if prev_date:
        ws.write_datetime(lr - 1, 1, dt.datetime.combine(prev_date, dt.time()), fmt.date)
    prev_groups = {g.key: g for g in prev.groups} if prev else {}
    missing = [g.name for g in groups if g.key not in prev_groups]
    if prev and missing:
        findings.append(Finding("INFO", "report.last_report_new_group",
                                f"{tab}: no column in last week's report for {', '.join(missing)}; their LAST REPORT "
                                "cells are left blank, so TW vs LW shows the whole amount.", where=tab, count=len(missing)))
    gone = [g.name for k, g in prev_groups.items() if k not in {x.key for x in groups} and not g.is_placeholder]
    if gone:
        findings.append(Finding("WARN", "report.group_dropped",
                                f"{tab}: last week's report had columns that are gone this week: {', '.join(gone)}. "
                                "A renamed Summary shows up here (and as a new column above).", where=tab, count=len(gone)))

    def prev_band(band: rio.Band | None, label: str, g: GroupSpec) -> list[float] | None:
        pg = prev_groups.get(g.key)
        if not band or pg is None or label not in band.rows:
            return None
        row = band.rows[label]
        return [row.sold(pg), row.on_hand(pg)]

    lr_vals = {}
    for band_title, labels, src, off, title_fmt, gt_fmt in (
            ("SUBTOTALS BY RBM", RBM, prev.rbm if prev else None, 1, fmt.rbm_title, fmt.last_bold),
            ("SUBTOTALS BY BRANCH", BRANCH_ORDER, prev.branch if prev else None, 11, fmt.br_title, fmt.last_bold)):
        t = lr + off
        ws.write_string(t - 1, 0, band_title, title_fmt)
        for j, lbl in enumerate(labels + ("GRAND TOTALS",)):
            r = t + 1 + j
            ws.write_string(r - 1, 0, lbl, fmt.bold if lbl == "GRAND TOTALS" else fmt.text)
            for g in groups:
                v = prev_band(src, lbl, g)
                lr_vals[(band_title, lbl, g.name)] = v
                if v is None:
                    continue
                c = gcol[g.name]
                ws.write_number(r - 1, c, v[0], gt_fmt if lbl == "GRAND TOTALS" else fmt.last_num)
                ws.write_number(r - 1, c + 1, v[1], gt_fmt if lbl == "GRAND TOTALS" else fmt.last_num)
                ws.write_number(r - 1, c + 2, _pct(*v), fmt.last_pct)
    lr_br_gt = lr + 11 + 1 + len(BRANCH_ORDER)

    # TW vs LW and per-branch deltas.
    tw = lr + 17
    for k, lbl in enumerate(("TW vs LW", "TW vs LW %", "Sold+OH TW vs LW")):
        ws.write_string(tw - 1 + k, 3, lbl, fmt.text)
    for g in groups:
        c = gcol[g.name]
        cur = br["GRAND TOTALS"][1][g.name]
        pv = lr_vals[("SUBTOTALS BY BRANCH", "GRAND TOTALS", g.name)] or [0.0, 0.0]
        d = [cur[0] - pv[0], cur[1] - pv[1]]
        for k, cc in enumerate((c, c + 1)):
            L = _col(cc)
            ws.write_formula(tw - 1, cc, f"={L}{br_gt}-{L}{lr_br_gt}", fmt.num, d[k])
            ws.write_formula(tw, cc, f"=IFERROR({L}{tw}/{L}{lr_br_gt},0)", fmt.pct, d[k] / pv[k] if pv[k] else 0.0)
        ws.write_formula(tw + 1, c, f"=SUM({_col(c)}{tw}:{_col(c + 1)}{tw})", fmt.num, d[0] + d[1])
    for j, b in enumerate(BRANCH_ORDER):
        r = tw + 5 + j
        ws.write_string(r - 1, 3, b.lower(), fmt.text)
        for g in groups:
            c = gcol[g.name]
            cur = br[b][1][g.name]
            pv = lr_vals[("SUBTOTALS BY BRANCH", b, g.name)] or [0.0, 0.0]
            for k, cc in enumerate((c, c + 1)):
                L = _col(cc)
                ws.write_formula(r - 1, cc, f"={L}{br[b][0]}-{L}{lr + 12 + j}", fmt.num, cur[k] - pv[k])

    # Cleanup (rules: docs/runbook.md, "Cleanup rules"): hide, never delete, this tab's store rows
    # and column groups that are all zero, and the row-total helper column. Bands stay visible.
    hide_groups: set[str] = set()
    if cleanup:
        zero = lambda v: abs(v[0]) < 1e-9 and abs(v[1]) < 1e-9
        hidden_rows = 0
        for i in range(len(stores)):
            r = first + i
            if all(zero(vals[(r, g.name)]) for g in groups):
                ws.set_row(r - 1, None, None, {"hidden": True})
                hidden_rows += 1
        hide_groups = {g.name for g in groups if zero(br["GRAND TOTALS"][1][g.name])}
        findings.append(Finding("INFO", "report.cleanup",
                                f"{tab}: hid {hidden_rows} of {len(stores)} store rows and {len(hide_groups)} of "
                                f"{len(groups)} column groups that are all zero"
                                + (f" ({', '.join(sorted(hide_groups))})" if hide_groups else "")
                                + ", and the row-total column.", where=tab, count=hidden_rows))

    # Sheet setup: widths, freeze at B3, filter on row 2, helper column grouped like hers.
    ws.set_column(0, 0, 14.4)
    ws.set_column(1, 1, 8)
    ws.set_column(2, 2, 9.1)
    ws.set_column(3, 3, 32)
    for g in groups:
        c = gcol[g.name]
        ws.set_column(c, c + 2, 9.4, None, {"hidden": g.name in hide_groups})
    ws.set_column(helper, helper, 9.4, None, {"level": 1, "hidden": cleanup})
    ws.freeze_panes(2, 1)
    ws.autofilter(1, 0, last - 1, helper)
    ws.set_tab_color("#9BC2E6")


def _write_data(ws, fmt: _Fmt, data: list[dict]) -> None:
    cols = rio.DATA_COLUMNS
    for k, letter in _DATA_LETTER.items():
        assert _col(cols.index(k)) == letter, f"data column {k} is not in column {letter}"
    for c, h in enumerate(cols):
        ws.write_string(0, c, h, fmt.bold)
    pct = cols.index("Sell Through %")
    for i, d in enumerate(data, start=1):
        for c, h in enumerate(cols):
            v = d.get(h)
            if v is None or v == "":
                continue
            if isinstance(v, bool):
                ws.write_boolean(i, c, v)
            elif isinstance(v, (int, float)):
                ws.write_number(i, c, v, fmt.pct if c == pct else None)
            else:
                ws.write_string(i, c, str(v))
    ws.freeze_panes(1, 0)
    ws.autofilter(0, 0, max(len(data), 1), len(cols) - 1)
    ws.set_column(0, len(cols) - 1, 12)
    ws.set_column(cols.index("Store Name"), cols.index("Store Name"), 26)
    ws.set_column(cols.index("Full Description"), cols.index("Full Description"), 40)


def _write_drilldown(ws, fmt: _Fmt, title: str, items: list[Item], stores: list[StoreSpec],
                     sums: Sums, week_end: dt.date, christmas: dt.date, findings: list[Finding],
                     cleanup: bool = False) -> None:
    D = _DATA_LETTER
    first_item = 9  # column J
    last_col = first_item + 2 * len(items) - 1
    L0, L1 = _col(first_item), _col(last_col)
    xmas = f"DATE({christmas.year},{christmas.month},{christmas.day})"
    weeks = (christmas - week_end).days / 7
    days = (christmas - week_end).days - 1

    ws.write_string(0, 0, title, fmt.bold)
    ws.write_datetime(0, 3, dt.datetime.combine(week_end, dt.time()), fmt.date_dd)
    ws.write_string(0, 4, "Total Sets - Summary", fmt.bold)
    ws.write_string(1, 0, "Weeks to Sell Through by Christmas", fmt.text)
    ws.write_formula(1, 3, f'=IF(({xmas}-D1)/7>0,({xmas}-D1)/7,"na")', fmt.dec, weeks if weeks > 0 else "na")
    ws.write_string(2, 0, "Days to Sell Through by Christmas", fmt.text)
    ws.write_formula(2, 3, f'=IF(({xmas}-D1-1)>0,{xmas}-D1-1,"na")', fmt.dec, days if days > 0 else "na")
    heads = ("REGION", "Branch", "Store", "Store Name", "Sold", "On Hand", "Sell Through %",
             "# of Sets Remaining", "# of Sets to Sell per wk")
    for c, h in enumerate(heads):
        ws.write_string(3, c, h, fmt.hdr2)
    for i, it in enumerate(items):
        c = first_item + 2 * i
        ws.write_string(0, c, it.vsn, fmt.item_hdr)
        ws.write_string(1, c, it.description, fmt.item_hdr)
        ws.write_string(2, c, it.upc, fmt.item_hdr)
        ws.write_string(3, c, "Sold", fmt.hdr2_first)
        ws.write_string(3, c + 1, "On Hand", fmt.hdr2)
    ws.set_row(3, 30)

    first = 5
    col_tot = defaultdict(float)
    tot = [0.0, 0.0]
    hidden_rows = 0
    for j, s in enumerate(stores):
        r = first + j
        ws.write_string(r - 1, 0, s.region, fmt.text)
        ws.write_string(r - 1, 1, s.branch, fmt.text)
        ws.write_string(r - 1, 2, s.store, fmt.store)
        ws.write_string(r - 1, 3, s.name, fmt.text)
        row = [0.0, 0.0]
        for i, it in enumerate(items):
            c = first_item + 2 * i
            U = _col(c)
            v = sums.by_store_upc.get((s.match, it.upc_key), (0.0, 0.0))
            for k, cc in enumerate((c, c + 1)):
                col = D["SOLD"] if k == 0 else D["ON HAND"]
                ws.write_formula(r - 1, cc, f"=SUMIFS(data!${col}:${col},data!${D['Store']}:${D['Store']},$C{r},data!${D['UPC']}:${D['UPC']},{U}$3)",
                                 fmt.num_first if k == 0 else fmt.num, v[k])
                col_tot[cc] += v[k]
                row[k] += v[k]
        tot[0] += row[0]
        tot[1] += row[1]
        ws.write_formula(r - 1, 4, f'=SUMIF(${L0}$4:${L1}$4,"sold",${L0}{r}:${L1}{r})', fmt.num, row[0])
        ws.write_formula(r - 1, 5, f'=SUMIF(${L0}$4:${L1}$4,"on hand",${L0}{r}:${L1}{r})', fmt.num, row[1])
        ws.write_formula(r - 1, 6, f"=IFERROR(E{r}/(E{r}+F{r}),0)", fmt.pct, _pct(*row))
        ws.write_formula(r - 1, 7, f"=F{r}", fmt.num, row[1])
        ws.write_formula(r - 1, 8, f'=IFERROR(H{r}/$D$2,"na")', fmt.dec, row[1] / weeks if weeks > 0 else "na")
        if cleanup and row == [0.0, 0.0]:
            ws.set_row(r - 1, None, None, {"hidden": True})
            hidden_rows += 1
    last = first + len(stores) - 1
    gt = last + 1
    ws.write_string(gt - 1, 0, "GRAND TOTALS", fmt.bold)
    for c, k in ((4, 0), (5, 1), (7, 1)):
        L = _col(c)
        ws.write_formula(gt - 1, c, f"=SUM({L}{first}:{L}{last})", fmt.br_gt, tot[k])
    ws.write_formula(gt - 1, 6, f"=IFERROR(E{gt}/(E{gt}+F{gt}),0)", fmt.br_gt_pct, _pct(*tot))
    for i in range(len(items)):
        c = first_item + 2 * i
        for cc in (c, c + 1):
            L = _col(cc)
            ws.write_formula(gt - 1, cc, f"=SUM({L}{first}:{L}{last})", fmt.br_gt, col_tot[cc])
        S, O = _col(c), _col(c + 1)
        ws.write_formula(gt, c, f"=IFERROR({S}{gt}/({S}{gt}+{O}{gt}),0)", fmt.pct, _pct(col_tot[c], col_tot[c + 1]))
    ws.set_column(0, 0, 14.4)
    ws.set_column(3, 3, 32)
    ws.set_column(4, 8, 10)
    hidden_items = 0
    for i, it in enumerate(items):
        c = first_item + 2 * i
        hide = cleanup and col_tot[c] == 0 and col_tot[c + 1] == 0
        hidden_items += hide
        ws.set_column(c, c + 1, 10, None, {"hidden": hide})
    if cleanup:
        findings.append(Finding("INFO", "report.cleanup",
                                f"{ws.name}: hid {hidden_rows} of {len(stores)} store rows and {hidden_items} of "
                                f"{len(items)} items that are all zero.", where=ws.name, count=hidden_rows))
    ws.freeze_panes(4, 4)
    ws.autofilter(3, 0, last - 1, last_col)
    ws.set_tab_color("#66CCFF")


# ---------------------------------------------------------------------------------------------
# entry point

def generate(cfg, data: list[dict], items: list[Item], stores: list[Store], out_path: Path,
             previous_report: Path | None) -> list[Finding]:
    findings: list[Finding] = []
    rep = cfg.report or {}

    previous: dict[str, rio.Grid] = {}
    prev_date = None
    if previous_report and Path(previous_report).exists():
        prev_date = rio.week_end_from_name(previous_report)
        for tab in rio.grid_tabs(previous_report):
            try:
                previous[tab] = rio.read_grid(previous_report, tab)
            except Exception as e:
                findings.append(Finding("ERROR", "report.previous_unreadable",
                                        f"Could not read {tab} in last week's report: {e}. Its LAST REPORT block is left empty.",
                                        where=Path(previous_report).name))
    else:
        findings.append(Finding("WARN", "report.no_previous",
                                "No previous report found (paths.previous_report), so the LAST REPORT blocks are empty.",
                                where=str(previous_report or "")))

    mode = rep.get("cleanup", "none")
    if mode not in ("hide", "none"):
        raise ValueError(f'[report] cleanup must be "hide" or "none", not {mode!r}')
    cleanup = mode == "hide"

    groups = plan_groups(items, rep, previous, findings)
    store_rows = plan_stores(stores, data, findings)
    sums = Sums.of(data)

    # Summary values in data that match no grid column and aren't pivot-only.
    on_grid = {_summary_match(g.name) for gs in groups.values() for g in gs}
    lost = defaultdict(lambda: [0.0, 0])
    for d in data:
        sm = _summary_match(d["Summary"])
        if sm and sm not in on_grid and norm_header(d["Summary Tab"]) in GRID_TABS:
            lost[d["Summary"]][0] += number(d["SOLD"])
            lost[d["Summary"]][1] += 1
    if lost:
        findings.append(Finding("ERROR", "report.summary_without_column",
                                "Data rows whose Summary has no grid column, so their units show on no tab: "
                                + "; ".join(f"{k} ({n} rows, {u:,.0f} sold)" for k, (u, n) in lost.items()),
                                count=sum(n for _, n in lost.values())))

    wb = xlsxwriter.Workbook(str(out_path), {"strings_to_numbers": False, "strings_to_formulas": False,
                                             "strings_to_urls": False})
    fmt = _Fmt(wb)
    for tab in ("SETS", "LTD ED", "LAUNCH"):
        ws = wb.add_worksheet(tab)
        _write_grid(wb, ws, fmt, tab, groups[tab], store_rows, sums, previous.get(tab), prev_date, findings,
                    cleanup)
    _write_data(wb.add_worksheet(rio.DATA_TAB), fmt, data)

    christmas = rep.get("christmas") or dt.date(cfg.week_end.year, 12, 25)
    for tab, spec in (rep.get("drilldowns") or DEFAULT_DRILLDOWNS).items():
        key = norm_header(spec["summary"])
        seen, its = set(), []
        for it in items:
            if norm_header(it.summary) == key and it.upc_key and it.upc_key not in seen:
                seen.add(it.upc_key)
                its.append(it)
        if not its:
            findings.append(Finding("WARN", "report.drilldown_empty",
                                    f"No promo items with Summary '{spec['summary']}'; tab {tab} left out."))
            continue
        upcs = {it.upc_key for it in its}
        has = {(str(d["Branch"] or "").upper(), _store_match(d["Store"])) for d in data if item_key(d["UPC"]) in upcs}
        dd_stores = [s for s in store_rows if (s.branch, s.match) in has]
        _write_drilldown(wb.add_worksheet(tab), fmt, spec.get("title", f"{tab} Sell Through as of "),
                         its, dd_stores, sums, cfg.week_end, christmas, findings, cleanup)

    wb.worksheets()[0].activate()
    wb.close()
    return findings
