"""Read a finished `Promo Sell Through by Store 2026-MMDD.xlsx` report.

Used by the report-side checks (checks/report.py) and by the diff tool. Everything is located by
label text or header name, never by fixed row number or column letter: the band rows sit at
different rows on each grid tab (SETS 276/286/298, LTD ED 263/273/285, LAUNCH 270/280/292) and move
whenever a store row is added.

Values come from calamine (cached values; the workbook is saved in manual calc mode, so they are
only as fresh as the last F9 — see `workbook_info().calc_mode`). Workbook-level facts (calc mode,
pivot caches) come from the xlsx XML directly.

Row numbers in the returned objects are 1-based Excel rows; column numbers are 0-based indexes
into the row lists (use `cell()` to turn them into an address such as "E284").
"""
from __future__ import annotations

import datetime as dt
import re
import zipfile
from dataclasses import dataclass, field
from functools import lru_cache
from pathlib import Path, PurePosixPath
from xml.etree import ElementTree as ET

from python_calamine import CalamineWorkbook

from .keys import item_key, norm_header, number, store_key

GRID_TABS = ("SETS", "LTD ED", "LAUNCH")
DATA_TAB = "data"

# The 22 columns of the data tab, in their usual order (read by name, so order doesn't matter).
DATA_COLUMNS = (
    "Branch", "Region", "ELC Region", "Store", "Store Name", "Company", "House", "Brand", "Type",
    "VSN", "Full Description", "UPC", "RIN", "CRC", "MCX Style", "Summary", "Summary Tab",
    "SOLD", "ON HAND", "Sold + On Hand", "Sell Through %", "Store + Summary",
)
PIVOT_ONLY = "na, pivot only"  # norm_header() of the Summary Tab that feeds only the pivots

# Row labels of the two subtotal bands (column A), in sheet order.
RBM_LABELS = ("CENTRAL", "EAST", "SOUTH", "WEST", "EUROPE", "PAC", "ECOM", "GRAND TOTALS")
BRANCH_LABELS = ("AAFES", "NAVY", "MCX", "CGX", "GRAND TOTALS")


# ---------------------------------------------------------------------------------------------
# small helpers

def col_letter(col: int) -> str:
    """0-based column index -> Excel letters (0 -> A, 26 -> AA)."""
    s = ""
    col += 1
    while col:
        col, r = divmod(col - 1, 26)
        s = chr(65 + r) + s
    return s


def cell(row: int, col: int) -> str:
    """Excel address from a 1-based row and 0-based column."""
    return f"{col_letter(col)}{row}"


def _text(v) -> str:
    return "" if v is None else str(v).strip()


def _as_date(v) -> dt.date | None:
    """A typed date cell: calamine gives date/datetime; a bare serial number is also accepted."""
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, (int, float)) and not isinstance(v, bool) and 20000 < v < 80000:
        return (dt.datetime(1899, 12, 30) + dt.timedelta(days=float(v))).date()
    return None


def _grid_store_key(branch: str, value) -> str | None:
    """Store key for a grid/drilldown store cell (text '1011902', 'CGX-101')."""
    b = _text(branch).upper()
    if not b:
        return None
    return store_key(b, value)


@lru_cache(maxsize=32)
def _sheet_cached(path: str, mtime: float, tab: str) -> tuple:
    wb = CalamineWorkbook.from_path(path)
    rows = wb.get_sheet_by_name(tab).to_python(skip_empty_area=False)
    return tuple(rows)


def sheet_rows(path: Path | str, tab: str) -> tuple:
    """All values of one sheet (cached per file version, so several checks can share a read).

    Treat the result as read-only: it is shared between callers.
    """
    p = Path(path)
    return _sheet_cached(str(p), p.stat().st_mtime, tab)


def sheet_names(path: Path | str) -> list[str]:
    return CalamineWorkbook.from_path(str(path)).sheet_names


def week_end_from_name(path: Path | str) -> dt.date | None:
    """Week-end date from a report file name '... 2026-1010.xlsx' -> 2026-10-10."""
    m = re.search(r"(\d{4})-(\d{2})(\d{2})", Path(path).stem)
    if not m:
        return None
    try:
        return dt.date(int(m[1]), int(m[2]), int(m[3]))
    except ValueError:
        return None


# ---------------------------------------------------------------------------------------------
# data tab

def read_data(path: Path | str) -> list[dict]:
    """The `data` tab as one dict per row, keyed by the header names in DATA_COLUMNS.

    Extra keys added for convenience:
      _row        1-based Excel row
      _store_key  keys.store_key(Branch, Store)
      _upc_key    keys.item_key(UPC)
      _summary    norm_header(Summary)       _tab  norm_header(Summary Tab)
      _sold / _oh SOLD / ON HAND as floats (blank = 0)
    Columns that are missing from the header come back as None (the checks then say so).
    """
    rows = sheet_rows(path, DATA_TAB)
    if not rows:
        return []
    # Header is row 1 today; scan a few rows in case a title row is ever added.
    hdr_idx = 0
    for i, r in enumerate(rows[:10]):
        normed = {norm_header(c) for c in r}
        if {"branch", "store", "summary", "sold"} <= normed:
            hdr_idx = i
            break
    header = [norm_header(c) for c in rows[hdr_idx]]
    cols = {name: (header.index(norm_header(name)) if norm_header(name) in header else None)
            for name in DATA_COLUMNS}
    out = []
    for i in range(hdr_idx + 1, len(rows)):
        r = rows[i]
        if all(c is None or c == "" for c in r):
            continue
        d = {name: (r[c] if c is not None and c < len(r) else None) for name, c in cols.items()}
        branch = _text(d["Branch"]).upper()
        d["_row"] = i + 1
        d["_store_key"] = store_key(branch, d["Store"]) if branch else None
        d["_upc_key"] = item_key(d["UPC"])
        d["_summary"] = norm_header(d["Summary"])
        d["_tab"] = norm_header(d["Summary Tab"])
        d["_sold"] = number(d["SOLD"])
        d["_oh"] = number(d["ON HAND"])
        out.append(d)
    return out


def data_row_key(d: dict) -> tuple:
    """Branch x Store x item key of one data row. Falls back to RIN/CRC/Style when UPC is blank."""
    item = d["_upc_key"]
    if item is None:
        item = "|".join(_text(d.get(k)) for k in ("RIN", "CRC", "MCX Style"))
    return (_text(d["Branch"]).upper(), d["_store_key"], item)


# ---------------------------------------------------------------------------------------------
# grid tabs (SETS / LTD ED / LAUNCH)

@dataclass
class Group:
    """One 3-column group: Sold | On Hand | %. The header text sits over the On Hand column."""
    name: str
    col: int  # 0-based column of the header cell (= On Hand column)

    @property
    def key(self) -> str:
        return norm_header(self.name)

    @property
    def sold_col(self) -> int:
        return self.col - 1

    @property
    def oh_col(self) -> int:
        return self.col

    @property
    def pct_col(self) -> int:
        return self.col + 1

    @property
    def is_placeholder(self) -> bool:
        """The trailing SUMMARY group sums the literal Summary 'SUMMARY' and is always 0."""
        return self.key == "summary"

    @property
    def is_total(self) -> bool:
        """SETS 'Total' groups (3B Sets Total, COTY SETS - TOTAL, ...) add two sibling groups
        instead of reading data, so they never match a Summary. Detected by name."""
        return "total" in self.key


@dataclass
class GridRow:
    row: int       # 1-based Excel row
    label: str     # the row's label (column A, or D for check / TW-vs-LW rows)
    values: list   # the whole row, as read

    def get(self, col: int):
        return self.values[col] if 0 <= col < len(self.values) else None

    def num(self, col: int) -> float:
        return number(self.get(col))

    def sold(self, g: Group) -> float:
        return self.num(g.sold_col)

    def on_hand(self, g: Group) -> float:
        return self.num(g.oh_col)


@dataclass
class StoreRow(GridRow):
    region: str = ""
    branch: str = ""
    store: str = ""            # as typed in column C
    store_key: str | None = None
    name: str = ""

    @property
    def is_filler(self) -> bool:
        """The 'blank' filler rows at the bottom of the store list."""
        return self.region.lower() == "blank" or self.store.lower() == "blank"


@dataclass
class Band:
    """A subtotal band: the title row ('SUBTOTALS BY RBM') and its labelled rows."""
    title: str
    title_row: int
    rows: dict[str, GridRow] = field(default_factory=dict)  # upper-cased label -> row

    @property
    def grand_total(self) -> GridRow | None:
        return self.rows.get("GRAND TOTALS")

    @property
    def last_row(self) -> int:
        return max([r.row for r in self.rows.values()], default=self.title_row)


@dataclass
class LastReport:
    """The LAST REPORT block: previous report's subtotal rows pasted as values, plus a typed date."""
    row: int                    # row of the 'LAST REPORT' label
    date: dt.date | None
    date_cell: str              # e.g. 'B298'
    rbm: Band | None
    branch: Band | None

    def rows(self) -> list[tuple[str, str, GridRow]]:
        """(band, label, row) for every labelled row: band is 'RBM' or 'BRANCH'."""
        out = []
        for band_name, band in (("RBM", self.rbm), ("BRANCH", self.branch)):
            if band:
                out += [(band_name, lbl, r) for lbl, r in band.rows.items()]
        return out

    @property
    def first_row(self) -> int:
        return self.row + 1

    @property
    def last_row(self) -> int:
        return max(self.branch.last_row if self.branch else self.row,
                   self.rbm.last_row if self.rbm else self.row)


@dataclass
class Grid:
    path: Path
    tab: str
    groups: list[Group]
    stores: list[StoreRow]            # store rows, filler 'blank' rows included (see is_filler)
    rbm: Band | None
    branch: Band | None
    check_sum: GridRow | None         # 'from Item Sales for Check'
    validate: GridRow | None          # 'VALIDATE'
    variance: GridRow | None          # 'variance, this tab vs. item sales for check'
    last_report: LastReport | None
    tw_vs_lw: dict[str, GridRow]      # 'TW VS LW', 'TW VS LW %', 'SOLD+OH TW VS LW'
    deltas: dict[str, GridRow]        # per-branch delta rows: 'AAFES', 'NAVY', 'MCX', 'CGX'
    width: int                        # number of columns read

    def group(self, name: str) -> Group | None:
        k = norm_header(name)
        return next((g for g in self.groups if g.key == k), None)

    def subtotal_rows(self) -> list[tuple[str, str, GridRow]]:
        """(band, label, row) for this report's own RBM and Branch subtotal rows."""
        out = []
        for band_name, band in (("RBM", self.rbm), ("BRANCH", self.branch)):
            if band:
                out += [(band_name, lbl, r) for lbl, r in band.rows.items()]
        return out

    def real_stores(self) -> list[StoreRow]:
        return [s for s in self.stores if not s.is_filler]


def _label(row: list, col: int = 0) -> str:
    return _text(row[col]).upper() if col < len(row) else ""


def _read_band(rows, start: int, allowed: tuple[str, ...]) -> Band:
    """Read a band whose title is at index `start`: labelled rows until GRAND TOTALS."""
    band = Band(title=_text(rows[start][0]), title_row=start + 1)
    for i in range(start + 1, min(start + 1 + 3 * len(allowed), len(rows))):
        lbl = _label(rows[i])
        if lbl in allowed and lbl not in band.rows:
            band.rows[lbl] = GridRow(i + 1, lbl, list(rows[i]))
            if lbl == "GRAND TOTALS":
                break
        elif lbl and lbl not in allowed:
            break  # ran into the next block
    return band


def _find(rows, pred, start: int = 0, stop: int | None = None) -> int | None:
    for i in range(start, len(rows) if stop is None else min(stop, len(rows))):
        if pred(rows[i]):
            return i
    return None


def read_grid(path: Path | str, tab: str) -> Grid:
    """Read one store x group grid tab (SETS / LTD ED / LAUNCH) by its labels.

    Layout found in the 10/10 and 10/31 files: row 1 = group names (middle column of each
    3-column group), row 2 = REGION | Branch | Store | Store Name | Sold | On Hand | % ...,
    store rows, then 'SUBTOTALS BY RBM', 'SUBTOTALS BY BRANCH', check rows labelled in column D,
    'LAST REPORT' (date in the same row) with its own two bands, then TW vs LW rows.
    """
    path = Path(path)
    rows = sheet_rows(path, tab)
    width = max((len(r) for r in rows), default=0)

    # Header row: the one starting REGION | Branch | Store | Store Name. Group names are in the row above.
    hdr = _find(rows, lambda r: [norm_header(c) for c in r[:4]] == ["region", "branch", "store", "store name"],
                stop=10)
    if hdr is None:
        raise ValueError(f"{tab}: no 'REGION | Branch | Store | Store Name' header row")
    names_row = rows[hdr - 1] if hdr > 0 else []
    groups = [Group(_text(v), c) for c, v in enumerate(names_row)
              if c >= 4 and _text(v) and norm_header(rows[hdr][c] if c < len(rows[hdr]) else "") == "on hand"]

    # Bands, located by title text. The first 'SUBTOTALS BY RBM' is this week's; the one after
    # 'LAST REPORT' belongs to that block.
    rbm_i = _find(rows, lambda r: _label(r) == "SUBTOTALS BY RBM", hdr + 1)
    end_stores = rbm_i if rbm_i is not None else len(rows)

    stores = []
    for i in range(hdr + 1, end_stores):
        r = rows[i]
        region, branch, store, name = (_text(r[c]) if c < len(r) else "" for c in range(4))
        if not (region or branch or store or name):
            continue  # blank spacer rows above the bands
        stores.append(StoreRow(i + 1, store, list(r), region=region, branch=branch, store=store,
                               store_key=_grid_store_key(branch, store), name=name))

    rbm = _read_band(rows, rbm_i, RBM_LABELS) if rbm_i is not None else None
    br_i = _find(rows, lambda r: _label(r) == "SUBTOTALS BY BRANCH", (rbm_i or hdr) + 1)
    branch = _read_band(rows, br_i, BRANCH_LABELS) if br_i is not None else None

    # LAST REPORT label (column A, 'LAST REPORT' with or without a trailing space). The date is
    # typed in whichever cell of that row holds a date (B on SETS/LAUNCH, C on LTD ED).
    lr_i = _find(rows, lambda r: _label(r).startswith("LAST REPORT"), (br_i or hdr) + 1)
    after_bands = branch.last_row if branch else (rbm.last_row if rbm else end_stores)
    check_stop = lr_i if lr_i is not None else len(rows)

    # Check rows are labelled in column D, between the branch band and LAST REPORT.
    def drow(pred, start, stop):
        i = _find(rows, lambda r: pred(norm_header(r[3]) if len(r) > 3 else ""), start, stop)
        return GridRow(i + 1, _text(rows[i][3]), list(rows[i])) if i is not None else None

    check_sum = drow(lambda s: s.startswith("from item sales"), after_bands, check_stop)
    validate = drow(lambda s: s == "validate", after_bands, check_stop)
    variance = drow(lambda s: s.startswith("variance"), after_bands, check_stop)

    last_report = None
    tw: dict[str, GridRow] = {}
    deltas: dict[str, GridRow] = {}
    if lr_i is not None:
        r = rows[lr_i]
        date, date_cell = None, ""
        for c in range(1, min(len(r), 8)):
            d = _as_date(r[c])
            if d:
                date, date_cell = d, cell(lr_i + 1, c)
                break
        lr_rbm_i = _find(rows, lambda x: _label(x) == "SUBTOTALS BY RBM", lr_i + 1, lr_i + 4)
        lr_rbm = _read_band(rows, lr_rbm_i, RBM_LABELS) if lr_rbm_i is not None else None
        lr_br_i = _find(rows, lambda x: _label(x) == "SUBTOTALS BY BRANCH", (lr_rbm_i or lr_i) + 1)
        lr_br = _read_band(rows, lr_br_i, BRANCH_LABELS) if lr_br_i is not None else None
        last_report = LastReport(lr_i + 1, date, date_cell, lr_rbm, lr_br)

        # TW vs LW rows and the per-branch delta rows (labels in column D) follow the block.
        for i in range(last_report.last_row, len(rows)):
            lbl = _label(rows[i], 3)
            if lbl.startswith("TW VS LW") or lbl.startswith("SOLD+OH TW VS LW"):
                tw[lbl] = GridRow(i + 1, lbl, list(rows[i]))
            elif lbl in ("AAFES", "NAVY", "MCX", "CGX"):
                deltas[lbl] = GridRow(i + 1, lbl, list(rows[i]))

    return Grid(path, tab, groups, stores, rbm, branch, check_sum, validate, variance,
                last_report, tw, deltas, width)


def grid_tabs(path: Path | str) -> list[str]:
    """The grid tabs present in a report, in GRID_TABS order."""
    names = set(sheet_names(path))
    return [t for t in GRID_TABS if t in names]


# ---------------------------------------------------------------------------------------------
# drilldown tabs (Clinique Sets / Estee Lauder Sets)

@dataclass
class DrillItem:
    vsn: str
    description: str
    upc: str
    upc_key: str | None
    sold_col: int
    oh_col: int


@dataclass
class Drilldown:
    path: Path
    tab: str
    title: str
    as_of: dt.date | None
    as_of_cell: str
    items: list[DrillItem]
    stores: list[StoreRow]
    gt_row: int | None
    total_sold: float     # sum of the item Sold columns over the store rows
    total_on_hand: float


def read_drilldown(path: Path | str, tab: str) -> Drilldown:
    """Per-item drilldown: title + as-of date in row 1, VSN/description/UPC in rows 1-3 over each
    item's Sold column, a REGION | Branch | Store | Store Name ... header row, store rows, GRAND TOTALS."""
    path = Path(path)
    rows = sheet_rows(path, tab)
    hdr = _find(rows, lambda r: [norm_header(c) for c in r[:4]] == ["region", "branch", "store", "store name"],
                stop=15)
    if hdr is None or hdr < 3:
        raise ValueError(f"{tab}: no drilldown header row")
    top = rows[0]
    title = _text(top[0])
    as_of, as_of_cell = None, ""
    for c in range(1, min(len(top), 8)):
        d = _as_date(top[c])
        if d:
            as_of, as_of_cell = d, cell(1, c)
            break

    # Item groups: a 'Sold' header whose UPC row (just above the header row) holds a key.
    # This skips the row-total columns E..I, which have no UPC.
    h = rows[hdr]
    items = []
    for c in range(4, len(h)):
        if norm_header(h[c]) == "sold" and c + 1 < len(h) and norm_header(h[c + 1]) == "on hand":
            upc = rows[hdr - 1][c] if c < len(rows[hdr - 1]) else None
            k = item_key(upc)
            if k:
                items.append(DrillItem(_text(rows[hdr - 3][c]), _text(rows[hdr - 2][c]), _text(upc), k, c, c + 1))

    gt = _find(rows, lambda r: _label(r) == "GRAND TOTALS", hdr + 1)
    stores = []
    for i in range(hdr + 1, gt if gt is not None else len(rows)):
        r = rows[i]
        region, branch, store, name = (_text(r[c]) if c < len(r) else "" for c in range(4))
        if not (branch or store):
            continue
        stores.append(StoreRow(i + 1, store, list(r), region=region, branch=branch, store=store,
                               store_key=_grid_store_key(branch, store), name=name))
    sold = sum(s.num(it.sold_col) for s in stores for it in items)
    oh = sum(s.num(it.oh_col) for s in stores for it in items)
    return Drilldown(path, tab, title, as_of, as_of_cell, items, stores,
                     gt + 1 if gt is not None else None, sold, oh)


# ---------------------------------------------------------------------------------------------
# workbook-level facts from the XML: calc mode, pivot caches

@dataclass
class PivotCache:
    part: str                      # zip part name of the cache definition
    source_sheet: str
    source_ref: str                # e.g. 'A1:V28440'
    record_count: int | None
    refreshed: dt.datetime | None
    refreshed_by: str
    pivot_sheets: list[str]        # sheets holding pivot tables built on this cache

    @property
    def source_rows(self) -> int | None:
        """Data rows covered by the source range (header row excluded)."""
        m = re.fullmatch(r"\$?[A-Z]+\$?(\d+):\$?[A-Z]+\$?(\d+)", self.source_ref or "")
        return int(m[2]) - int(m[1]) if m else None


@dataclass
class WorkbookInfo:
    calc_mode: str                 # 'auto' (Excel's default when calcPr has no calcMode), 'manual', 'autoNoTable'
    sheets: list[str]
    active_tab: str | None         # the tab the file opens on
    pivot_caches: list[PivotCache]

    @property
    def pivot_sheets(self) -> set[str]:
        return {s for pc in self.pivot_caches for s in pc.pivot_sheets}


_NS = {
    "m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "pr": "http://schemas.openxmlformats.org/package/2006/relationships",
}


def _rels(z: zipfile.ZipFile, part: str) -> dict[str, tuple[str, str]]:
    """Relationship id -> (type suffix, absolute target part) for one part."""
    p = PurePosixPath(part)
    rels_part = str(p.parent / "_rels" / (p.name + ".rels"))
    if rels_part not in z.namelist():
        return {}
    out = {}
    for rel in ET.fromstring(z.read(rels_part)).findall("pr:Relationship", _NS):
        target = rel.get("Target", "")
        if target.startswith("/"):
            abs_t = target.lstrip("/")
        else:
            # resolve '../pivotTables/x.xml' relative to the part's folder
            parts = list(p.parent.parts)
            for seg in target.split("/"):
                if seg == "..":
                    parts.pop()
                elif seg and seg != ".":
                    parts.append(seg)
            abs_t = "/".join(parts)
        out[rel.get("Id")] = (rel.get("Type", "").rsplit("/", 1)[-1], abs_t)
    return out


def workbook_info(path: Path | str) -> WorkbookInfo:
    with zipfile.ZipFile(path) as z:
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        calc = wb.find("m:calcPr", _NS)
        calc_mode = (calc.get("calcMode") if calc is not None else None) or "auto"
        wb_rels = _rels(z, "xl/workbook.xml")

        sheets, sheet_part = [], {}
        for s in wb.findall("m:sheets/m:sheet", _NS):
            name = s.get("name")
            sheets.append(name)
            rid = s.get(f"{{{_NS['r']}}}id")
            if rid in wb_rels:
                sheet_part[name] = wb_rels[rid][1]
        view = wb.find("m:bookViews/m:workbookView", _NS)
        active = int(view.get("activeTab", "0")) if view is not None else 0
        active_tab = sheets[active] if 0 <= active < len(sheets) else None

        # Which sheets host pivot tables on which cache definition:
        # sheet rels -> pivotTable part -> its rels -> pivotCacheDefinition part.
        cache_sheets: dict[str, list[str]] = {}
        for name, part in sheet_part.items():
            for typ, target in _rels(z, part).values():
                if typ != "pivotTable":
                    continue
                for typ2, cache_part in _rels(z, target).values():
                    if typ2 == "pivotCacheDefinition":
                        cache_sheets.setdefault(cache_part, [])
                        if name not in cache_sheets[cache_part]:
                            cache_sheets[cache_part].append(name)

        caches = []
        for typ, part in wb_rels.values():
            if typ != "pivotCacheDefinition":
                continue
            d = ET.fromstring(z.read(part))
            src = d.find("m:cacheSource/m:worksheetSource", _NS)
            refreshed = None
            if d.get("refreshedDate"):
                refreshed = dt.datetime(1899, 12, 30) + dt.timedelta(days=float(d.get("refreshedDate")))
            rc = d.get("recordCount")
            caches.append(PivotCache(
                part=part,
                source_sheet=src.get("sheet", "") if src is not None else "",
                source_ref=(src.get("ref") or src.get("name") or "") if src is not None else "",
                record_count=int(rc) if rc else None,
                refreshed=refreshed,
                refreshed_by=d.get("refreshedBy", ""),
                pivot_sheets=cache_sheets.get(part, []),
            ))
    return WorkbookInfo(calc_mode, sheets, active_tab, caches)


def drilldown_tabs(path: Path | str, info: WorkbookInfo | None = None) -> list[str]:
    """Sheets that look like per-item drilldowns: not a grid, data or pivot sheet, and A1 reads
    '... Sell Through as of'. Pivot sheets are skipped without being read (they are large)."""
    info = info or workbook_info(path)
    skip = set(GRID_TABS) | {DATA_TAB} | info.pivot_sheets
    out = []
    for name in info.sheets:
        if name in skip:
            continue
        rows = sheet_rows(path, name)
        if rows and "as of" in _text(rows[0][0] if rows[0] else "").lower():
            out.append(name)
    return out
