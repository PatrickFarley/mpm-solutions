"""Build and load the consolidated promo item list and store list.

Until now the promo list lived as four drifting copies (the `Items` tab of each F26 combine file)
and the store list as four `Stores` tabs. `build_masters` merges them once into
`data/master/promo_items.xlsx` and `data/master/stores.xlsx`; from then on Jennifer edits those two
files and the builder reads them with `load_items` / `load_stores`.

Merge rules (see notes/1031-files/reference-and-allocation.md and combine-and-access.md section 2):
- Items: the CGX copy is the base (it equals the MCX copy). RIN / CRC / MCX Style that are TBC or
  blank are filled from the other three copies first, then (RIN/CRC only) from the allocation
  sheets' F26 tabs, matched on normalized UPC. When two sources give different real values the
  value already on Items wins and the disagreement is logged.
- Stores: union of the four A:I blocks, keyed on (Branch, store_key). Known non-stores (DCs, the
  AAFES ECOMM returns centers) are added or flagged with Include = N.
"""
from __future__ import annotations

import datetime as dt
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.utils import get_column_letter

from . import xl
from .keys import item_key, norm_header, store_key
from .model import Finding, Item, Store

# Combine-file copies in the order they are consulted. CGX is the base; the others fill gaps.
BASE_COPY = "CGX"
FILL_COPIES = ("AAFES", "MCX", "NAVY")
COMBINE_FILE = "F26 Combine File - {branch}.xlsx"

ITEMS_HEADER = ["Company", "House", "Brand", "Type", "VSN", "Full Description", "UPC", "RIN", "CRC",
                "MCX Style", "Summary", "Summary Tab", "Season", "Active", "Comments",
                "RIN Source", "CRC Source"]
STORES_HEADER = ["Branch", "Store", "Store Name", "Region", "ELC Region", "MAC Door",
                 "Location Type", "Include", "Source", "Comment"]
CHANGES_HEADER = ["UPC", "Field", "Old", "New", "Source", "Note"]

# Columns of a combine-file Items tab, by header text (logical name -> header).
_COMBINE_ITEMS_COLS = {
    "company": "Company", "house": "House", "brand": "Brand", "type": "Type", "vsn": "VSN",
    "description": "Full Description", "upc": "UPC", "rin": "RIN", "crc": "CRC",
    "mcx_style": "MCX Style", "summary": "Summary", "summary_tab": "Summary Tab",
    "comments": "Comments", "season": "season",
}
# Key fields that get filled from other sources (logical name -> Items header).
_KEY_FIELDS = {"rin": "RIN", "crc": "CRC", "mcx_style": "MCX Style"}

# Columns of a combine-file Stores tab. column_map takes the FIRST matching header, which is the
# A:I block; the side blocks N:T and V:Z repeat some headers further right and are ignored.
_COMBINE_STORES_COLS = {
    "branch": "Branch", "store": "Store", "name": "Store Name", "region": "REGION",
    "elc_region": "REGION (ELC)", "comment": "Comment", "mac_door": "MAC Door",
}

# Known non-store locations: Include = N so the builder drops them without flagging them.
# Names come from the 10/31 raw files (AAFES Inventory Trend Report, NEX file, MCX OH files).
NON_STORES = [
    # branch, store, name, location type
    ("NAVY", "9830", "SE REPLENISHMENT", "DC"),
    ("NAVY", "9840", "NE REPLENISHMT", "DC"),
    ("NAVY", "9950", "WC REPLENISHMENT", "DC"),
    ("NAVY", "9990", "YOKO REPLENISHMENT", "DC"),
    ("NAVY", "9991", "YOKO PROMO", "DC"),
    ("MCX", "60001", "RDC MCX EAST COAST", "DC"),
    ("MCX", "70001", "RDC MCX WEST COAST", "DC"),
    # AAFES ECOMM returns/fulfilment FACs (10131xx). Jennifer deletes these rows from the report
    # today, even though four of them are on the Stores tabs with region ECOM.
    ("AAFES", "1013107", "ECOMM HQ RETURNS", "ECOM-RETURNS"),
    ("AAFES", "1013112", "ECOMM DDDC RETURNS", "ECOM-RETURNS"),
    ("AAFES", "1013113", "ECOMM WADC RETURNS", "ECOM-RETURNS"),
    ("AAFES", "1013114", "ECOMM WCDC RETURNS", "ECOM-RETURNS"),
    ("AAFES", "1013115", "ECOMM FREIGHT RETURN", "ECOM-RETURNS"),
    ("AAFES", "1013105", "ECOMM DROP SHIP FULF", "ECOM-RETURNS"),
    ("AAFES", "1013102", "ECOMMERCE DEFAULT", "ECOM-RETURNS"),
]

# Allocation-sheet columns. Each logical field lists accepted header spellings, tried in order;
# a spelling ending in '*' matches by prefix (header text varies, e.g. ELC's
# 'UPC Values (do not omit leading zeros ...)'). Fields marked optional may be absent.
_ALLOC_COLS = {
    "vendor": ["vendor"],
    "house": ["house"],
    "brand": ["brand", "collection"],          # Shiseido Cosmetics has only COLLECTION
    "type": ["type"],
    "liability": ["include in liability?"],
    "item": ["item", "item (*"],
    "description": ["description", "description*"],
    "upc": ["upc", "upc values*"],
    "rin": ["rin"],
    "crc": ["crc"],                             # HFC has a second CRC column far right; first wins
    "date": ["date added", "added", "date submitted for order flow allocation sheet"],
}
_ALLOC_OPTIONAL = {"vendor", "house", "brand", "date", "item", "description"}

# Promo classification of allocation rows (the rule from the RA note, section 2: it reproduces
# Jennifer's inclusion with no exceptions on the excluded side).
_PROMO_TYPES = {"LAUNCH", "SET", "SETS", "LTD ED", "LTD", "LTD EDITION", "LIMITED EDITION",
                "LIMITED", "Z_2SET-SPECIAL PRICE"}
_EXCLUDE_WORDS = ("TESTER", "POSM", "GWP", "VIAL", "SAMPLE", "BLOTTER", "COLLATERAL")
# "Include in Liability?" -> proposed Summary Tab (predicts Jennifer's tab on ~93% of rows).
_LIABILITY_TAB = {"NO": "LAUNCH", "SET": "SETS", "SPECIAL PRICE": "SETS", "LIMITED": "LTD ED"}


# ---------------------------------------------------------------------------------------------
# small helpers

def _text(value) -> str:
    """Cell value as display text: whole floats lose '.0', None becomes '', text is stripped."""
    if value is None:
        return ""
    if isinstance(value, float) and value == value and value == int(value):
        return str(int(value))
    if isinstance(value, (dt.datetime, dt.date)):
        return value.strftime("%Y-%m-%d")
    return str(value).strip()


def _key_text(value) -> str:
    """Key cell (UPC/RIN/CRC/Style) as text; leading zeros of text values survive."""
    return _text(value)


def _upc_text(value) -> str:
    """UPC from an allocation sheet. A numeric cell has lost its leading zeros: pad to 12."""
    s = _text(value)
    if not isinstance(value, str) and s.isdigit() and len(s) < 12:
        s = s.zfill(12)
    return s


def _missing(value) -> bool:
    """True when a key cell holds no usable key (blank, TBC, NA, ...)."""
    return item_key(value) is None


def _find_col(norm: list[str], spellings: list[str]) -> int | None:
    """First column matching any spelling (exact, or prefix when the spelling ends in '*')."""
    for sp in spellings:
        if sp.endswith("*"):
            pre = sp[:-1]
            for i, h in enumerate(norm):
                if h.startswith(pre):
                    return i
        elif sp in norm:
            return norm.index(sp)
    return None


# ---------------------------------------------------------------------------------------------
# reading the sources

def _read_items_copy(path: Path) -> list[dict]:
    rows = xl.read_rows(path, "Items")
    h = xl.find_header_row(rows, ["Company", "UPC", "Summary Tab"])
    recs = xl.records(rows, h, _COMBINE_ITEMS_COLS)
    return [r for r in recs if item_key(r["upc"])]


def _read_stores_copy(path: Path, branch_file: str) -> list[dict]:
    rows = xl.read_rows(path, "Stores")
    h = xl.find_header_row(rows, ["Branch", "Store", "Store Name", "REGION"])
    out = []
    for r in xl.records(rows, h, _COMBINE_STORES_COLS):
        branch = _text(r["branch"]).upper()
        if not branch:  # a row that only has side-block (N:Z) content
            continue
        key = store_key(branch, r["store"])
        if key is None:
            continue
        r["branch"], r["key"], r["copy"] = branch, key, branch_file
        out.append(r)
    return out


@dataclass
class AllocRow:
    workbook: str
    vendor: str
    house: str
    brand: str
    type: str
    liability: str
    item: str
    description: str
    upc: str
    rin: str
    crc: str
    date: object
    upc_key: str = ""
    promo: bool = False


def _is_promo(workbook: str, type_: str, liability: str) -> bool:
    """Promo-typed allocation row: Launch/Set/Ltd Ed spellings or HFC's 2Set-Special Price; for
    Shiseido (Type column misused) a gift set is Include in Liability? = Set. Testers, POSM, GWP,
    vials and other z... lines never count."""
    t = " ".join(type_.split()).upper()
    if any(w in t for w in _EXCLUDE_WORDS):
        return False
    if t.startswith("Z") and t != "Z_2SET-SPECIAL PRICE":
        return False
    if t in _PROMO_TYPES:
        return True
    return workbook.lower().startswith("shiseido") and liability.strip().upper() == "SET"


def _proposed_tab(a: "AllocRow") -> str:
    """Proposed Summary Tab: from Include in Liability?, else (flag blank) from the Type."""
    tab = _LIABILITY_TAB.get(a.liability.strip().upper())
    if tab:
        return tab
    t = " ".join(a.type.split()).upper()
    if t == "LAUNCH":
        return "LAUNCH"
    if t in ("SET", "SETS", "Z_2SET-SPECIAL PRICE"):
        return "SETS"
    if t in ("LTD ED", "LTD", "LTD EDITION", "LIMITED EDITION", "LIMITED"):
        return "LTD ED"
    return ""


def _read_allocation(path: Path, findings: list[Finding]) -> list[AllocRow]:
    """F26 tab of one allocation workbook, rows with a UPC only (section-label rows dropped)."""
    rows = xl.read_rows(path, "F26")
    # Header row varies from 3 to 6; find it by the two headers every workbook has.
    hdr = None
    for i, row in enumerate(rows[:12]):
        norm = [norm_header(c) for c in row]
        if "include in liability?" in norm and _find_col(norm, _ALLOC_COLS["upc"]) is not None:
            hdr = i
            break
    if hdr is None:
        findings.append(Finding("ERROR", "masters.alloc_header",
                                "No header row with 'Include in Liability?' and 'UPC' found; workbook skipped.",
                                where=f"{path.name} > F26"))
        return []
    norm = [norm_header(c) for c in rows[hdr]]
    cols = {k: _find_col(norm, v) for k, v in _ALLOC_COLS.items()}
    missing = [k for k, i in cols.items() if i is None and k not in _ALLOC_OPTIONAL]
    if missing:
        findings.append(Finding("ERROR", "masters.alloc_columns",
                                f"Allocation sheet lacks columns {missing}; workbook skipped.",
                                where=f"{path.name} > F26"))
        return []
    # Vendor fallback for workbooks without a VENDOR column (the two Shiseido files).
    default_vendor = path.stem.replace("_F26", "")

    def get(row, k):
        i = cols[k]
        return row[i] if i is not None and i < len(row) else None

    out = []
    for row in rows[hdr + 1:]:
        k = item_key(get(row, "upc"))
        if not k:
            continue
        a = AllocRow(workbook=path.name, vendor=_text(get(row, "vendor")) or default_vendor,
                     house=_text(get(row, "house")), brand=_text(get(row, "brand")),
                     type=_text(get(row, "type")), liability=_text(get(row, "liability")),
                     item=_text(get(row, "item")), description=_text(get(row, "description")),
                     upc=_upc_text(get(row, "upc")), rin=_key_text(get(row, "rin")),
                     crc=_key_text(get(row, "crc")), date=get(row, "date"), upc_key=k)
        a.promo = _is_promo(a.workbook, a.type, a.liability)
        out.append(a)
    return out


# ---------------------------------------------------------------------------------------------
# items

@dataclass
class _ItemsResult:
    rows: list[dict]
    changes: list[list]
    candidates: list[list]
    groups: list[list]
    findings: list[Finding] = field(default_factory=list)
    alloc_files: list[str] = field(default_factory=list)


def _build_items(cfg) -> _ItemsResult:
    findings: list[Finding] = []
    changes: list[list] = []
    combine_dir = Path(cfg.paths["combine_dir"])

    # 1. Read the four copies; index each by normalized UPC.
    copies: dict[str, dict[str, dict]] = {}
    order: list[str] = []
    for branch in (BASE_COPY, *FILL_COPIES):
        recs = _read_items_copy(combine_dir / COMBINE_FILE.format(branch=branch))
        idx: dict[str, dict] = {}
        for r in recs:
            k = item_key(r["upc"])
            if k in idx:
                findings.append(Finding("WARN", "masters.items_dup_upc",
                                        f"UPC {_key_text(r['upc'])} appears twice in the {branch} Items tab; first row kept.",
                                        where=COMBINE_FILE.format(branch=branch)))
                continue
            idx[k] = r
            if branch == BASE_COPY:
                order.append(k)
        copies[branch] = idx
        findings.append(Finding("INFO", "masters.items_copy", f"{branch} Items tab: {len(idx)} UPCs.",
                                where=COMBINE_FILE.format(branch=branch), count=len(idx)))

    # UPC sets should agree; any UPC only in a non-base copy is appended (and flagged).
    for branch in FILL_COPIES:
        extra = [k for k in copies[branch] if k not in copies[BASE_COPY]]
        gone = [k for k in copies[BASE_COPY] if k not in copies[branch]]
        if extra or gone:
            findings.append(Finding("WARN", "masters.items_upc_sets",
                                    f"{branch} Items differs from CGX: {len(extra)} extra UPCs (added), {len(gone)} missing.",
                                    where=COMBINE_FILE.format(branch=branch), count=len(extra) + len(gone)))
        for k in extra:
            if k not in order:
                order.append(k)

    # 2. Check that the descriptive fields agree across copies (Summary / Summary Tab / Type
    #    drive the report's column groups, so a disagreement there matters most).
    for fld in ("type", "summary", "summary_tab", "company", "house", "brand", "description", "vsn"):
        diffs = sum(1 for branch in FILL_COPIES for k, r in copies[branch].items()
                    if k in copies[BASE_COPY] and _text(r[fld]) != _text(copies[BASE_COPY][k][fld]))
        level = "INFO" if diffs == 0 else "WARN"
        findings.append(Finding(level, f"masters.items_same_{fld}",
                                f"{_COMBINE_ITEMS_COLS[fld]}: {diffs} differences between the four Items copies.",
                                count=diffs))

    # 3. Start from the base copy (or the first copy that has the UPC) and fill key gaps from
    #    the other copies.
    items: list[dict] = []
    for k in order:
        base_branch = next(b for b in (BASE_COPY, *FILL_COPIES) if k in copies[b])
        r = copies[base_branch][k]
        row = {f: _text(r[f]) for f in _COMBINE_ITEMS_COLS}
        row["upc"] = _key_text(r["upc"])
        row["upc_key"] = k
        src = "Items" if base_branch == BASE_COPY else f"Items ({base_branch} copy)"
        row["src"] = {f: (src if not _missing(row[f]) else "") for f in _KEY_FIELDS}
        for f, label in _KEY_FIELDS.items():
            for branch in (BASE_COPY, *FILL_COPIES):
                if branch == base_branch or k not in copies[branch]:
                    continue
                other = _key_text(copies[branch][k][f])
                if _missing(other):
                    continue
                source = f"Items ({branch} copy)"
                if _missing(row[f]):
                    changes.append([row["upc"], label, row[f] or "(blank)", other, source,
                                    "filled from another Items copy"])
                    row[f], row["src"][f] = other, source
                elif item_key(other) != item_key(row[f]):
                    changes.append([row["upc"], label, row[f], other, source,
                                    f"conflict: kept {row['src'][f]} value"])
                    findings.append(Finding("WARN", "masters.items_copy_conflict",
                                            f"UPC {row['upc']}: {label} is {row[f]} in {row['src'][f]} but {other} in {source}; kept {row[f]}.",
                                            where=source))
        items.append(row)
    item_by_key = {r["upc_key"]: r for r in items}

    # 4. Allocation sheets: fill remaining RIN/CRC gaps, log disagreements.
    alloc_dir = Path(cfg.paths["allocation_dir"])
    alloc: list[AllocRow] = []
    alloc_files = sorted(p for p in alloc_dir.glob("*.xlsx") if not p.name.startswith("~$"))
    for p in alloc_files:
        rows = _read_allocation(p, findings)
        findings.append(Finding("INFO", "masters.alloc_rows", f"{p.name}: {len(rows)} F26 rows with a UPC.",
                                where=p.name, count=len(rows)))
        alloc.extend(rows)
    by_upc: dict[str, list[AllocRow]] = {}
    for a in alloc:
        by_upc.setdefault(a.upc_key, []).append(a)

    for row in items:
        for f, label in (("rin", "RIN"), ("crc", "CRC")):
            # Distinct real values the allocation rows give for this UPC, first workbook first.
            vals: dict[str, tuple[str, str]] = {}
            for a in by_upc.get(row["upc_key"], []):
                v = getattr(a, f)
                if not _missing(v):
                    vals.setdefault(item_key(v), (v, a.workbook))
            if not vals:
                continue
            if len(vals) > 1:
                listing = "; ".join(f"{v} ({wb})" for v, wb in vals.values())
                findings.append(Finding("WARN", "masters.alloc_conflict",
                                        f"UPC {row['upc']}: allocation sheets disagree on {label}: {listing}.",
                                        where="allocation"))
            if _missing(row[f]):
                v, wb = next(iter(vals.values()))
                source = f"allocation: {wb}"
                note = "filled from allocation sheet"
                if len(vals) > 1:
                    note += " (sheets disagree; first used, see other rows)"
                changes.append([row["upc"], label, row[f] or "(blank)", v, source, note])
                row[f], row["src"][f] = v, source
            # Log every allocation value that disagrees with what Items now holds.
            for key, (v, wb) in vals.items():
                if key != item_key(row[f]):
                    changes.append([row["upc"], label, row[f], v, f"allocation: {wb}",
                                    f"conflict: kept {row['src'][f]} value"])
                    findings.append(Finding("WARN", "masters.items_alloc_conflict",
                                            f"UPC {row['upc']}: {label} {row[f]} ({row['src'][f]}) vs {v} on {wb}; kept {row[f]}.",
                                            where=wb))

    # Where nothing filled a key, keep TBC (blank becomes TBC so the sheet reads uniformly).
    for row in items:
        for f in _KEY_FIELDS:
            if not row[f]:
                row[f] = "TBC"

    # 5. Count fills by source and what is left.
    for label in ("RIN", "CRC", "MCX Style"):
        by_src: dict[str, int] = {}
        for c in changes:
            if c[1] == label and c[5].startswith("filled"):
                by_src[c[4]] = by_src.get(c[4], 0) + 1
        f = {"RIN": "rin", "CRC": "crc", "MCX Style": "mcx_style"}[label]
        left = sum(1 for r in items if _missing(r[f]))
        detail = ", ".join(f"{n} from {s}" for s, n in by_src.items()) or "none"
        findings.append(Finding("INFO", f"masters.fill_{f}",
                                f"{label}: filled {sum(by_src.values())} ({detail}); {left} still TBC.",
                                count=sum(by_src.values())))

    # 6. Keys that more than one Items row carries: the builder would match them ambiguously.
    for f, label in (("rin", "RIN"), ("crc", "CRC"), ("mcx_style", "MCX Style")):
        seen: dict[str, list[dict]] = {}
        for r in items:
            k = item_key(r[f])
            if k:
                seen.setdefault(k, []).append(r)
        for k, rs in seen.items():
            if len(rs) > 1:
                upcs = ", ".join(r["upc"] for r in rs)
                findings.append(Finding("WARN", "masters.dup_key",
                                        f"{label} {rs[0][f]} is on {len(rs)} Items rows (UPCs {upcs}); retailer rows with this {label} cannot be told apart.",
                                        count=len(rs)))
                for r in rs:
                    changes.append([r["upc"], label, r[f], "", r["src"][f],
                                    f"duplicate key: {label} also on UPC(s) " +
                                    ", ".join(x["upc"] for x in rs if x is not r)])

    # 7. Candidates: promo-typed allocation UPCs that are not on Items, one row per UPC.
    cands: dict[str, list[AllocRow]] = {}
    for a in alloc:
        if a.promo and a.upc_key not in item_by_key:
            cands.setdefault(a.upc_key, []).append(a)
    candidates = []
    for k, rs in cands.items():
        a = rs[0]
        rin = next((x.rin for x in rs if not _missing(x.rin)), a.rin)
        crc = next((x.crc for x in rs if not _missing(x.crc)), a.crc)
        date = next((x.date for x in rs if x.date not in (None, "")), None)
        workbooks = "; ".join(dict.fromkeys(x.workbook for x in rs))
        candidates.append([a.vendor, a.house, a.brand, a.description, a.type, a.liability,
                           _proposed_tab(a), a.upc, a.item,
                           rin, crc, workbooks, date])
    promo_total = len({a.upc_key for a in alloc if a.promo})
    findings.append(Finding("INFO", "masters.candidates",
                            f"{len(candidates)} promo-typed allocation UPCs are not on Items ({promo_total} promo-typed in all).",
                            count=len(candidates)))

    # 8. Summary groups: each Summary with its tab(s), company and item count.
    groups: dict[str, dict] = {}
    for r in items:
        g = groups.setdefault(r["summary"], {"tabs": {}, "companies": {}, "n": 0})
        g["tabs"][r["summary_tab"]] = g["tabs"].get(r["summary_tab"], 0) + 1
        g["companies"][r["company"]] = g["companies"].get(r["company"], 0) + 1
        g["n"] += 1
    group_rows = []
    for s, g in groups.items():
        tabs = ", ".join(g["tabs"]) if len(g["tabs"]) == 1 else ", ".join(f"{t} ({n})" for t, n in g["tabs"].items())
        notes = []
        if len(g["tabs"]) > 1:
            notes.append("maps to more than one Summary Tab; check")
            findings.append(Finding("WARN", "masters.summary_tabs",
                                    f"Summary '{s}' maps to {len(g['tabs'])} Summary Tabs: {tabs}.", count=g["n"]))
        if len(g["companies"]) > 1:
            notes.append("more than one Company")
        group_rows.append([s, tabs, ", ".join(g["companies"]), g["n"], "; ".join(notes)])

    return _ItemsResult(items, changes, candidates, group_rows, findings, [p.name for p in alloc_files])


# ---------------------------------------------------------------------------------------------
# stores

def _build_stores(cfg) -> tuple[list[dict], list[list], list[Finding]]:
    findings: list[Finding] = []
    changes: list[list] = []
    combine_dir = Path(cfg.paths["combine_dir"])
    merged: dict[tuple[str, str], dict] = {}
    attrs = ("name", "region", "elc_region", "mac_door", "comment")
    labels = {"name": "Store Name", "region": "Region", "elc_region": "ELC Region",
              "mac_door": "MAC Door", "comment": "Comment"}

    # 1. Union of the four A:I blocks; the first copy that has a store supplies its attributes.
    for branch_file in (BASE_COPY, *FILL_COPIES):
        recs = _read_stores_copy(combine_dir / COMBINE_FILE.format(branch=branch_file), branch_file)
        findings.append(Finding("INFO", "masters.stores_copy", f"{branch_file} Stores tab: {len(recs)} rows.",
                                where=COMBINE_FILE.format(branch=branch_file), count=len(recs)))
        for r in recs:
            key = (r["branch"], r["key"])
            vals = {a: _text(r[a]) for a in attrs}
            if key not in merged:
                merged[key] = {"branch": r["branch"], "store": r["key"], **vals, "copies": [branch_file]}
                continue
            m = merged[key]
            if branch_file in m["copies"]:
                findings.append(Finding("WARN", "masters.stores_dup",
                                        f"{r['branch']} {r['key']} appears twice in the {branch_file} Stores tab.",
                                        where=COMBINE_FILE.format(branch=branch_file)))
                continue
            m["copies"].append(branch_file)
            for a in attrs:
                if vals[a] and vals[a] != m[a]:
                    if not m[a]:
                        m[a] = vals[a]  # a blank in an earlier copy is not a conflict
                        continue
                    changes.append([f"{r['branch']} {r['key']}", labels[a], m[a], vals[a],
                                    f"Stores ({branch_file} copy)", f"conflict: kept {m['copies'][0]} value"])
                    findings.append(Finding("WARN", "masters.stores_conflict",
                                            f"{r['branch']} {r['key']}: {labels[a]} '{m[a]}' vs '{vals[a]}' in {branch_file} copy; kept the first.",
                                            where=COMBINE_FILE.format(branch=branch_file)))

    n_all = sum(1 for m in merged.values() if len(m["copies"]) == 4)
    only = {k: m["copies"] for k, m in merged.items() if len(m["copies"]) < 4}
    findings.append(Finding("INFO", "masters.stores_union",
                            f"{len(merged)} stores in the union; {n_all} on all four tabs; not on all: "
                            + ", ".join(f"{b} {s} ({'/'.join(c)})" for (b, s), c in only.items()) + ".",
                            count=len(merged)))

    # 2. Location type from the region; then mark / add the known non-stores.
    for m in merged.values():
        m["location_type"] = "ECOM" if m["region"].upper() == "ECOM" else "STORE"
        m["include"] = "Y"
    added = flagged = 0
    for branch, store, name, ltype in NON_STORES:
        key = (branch, store_key(branch, store))
        if key in merged:
            m = merged[key]
            changes.append([f"{branch} {store}", "Include", "Y", "N", "masters.NON_STORES",
                            f"known non-store ({ltype}); was {m['location_type']} on the Stores tabs"])
            m["location_type"], m["include"] = ltype, "N"
            flagged += 1
        else:
            merged[key] = {"branch": branch, "store": key[1], "name": name, "region": "",
                           "elc_region": "", "mac_door": "", "comment": "", "copies": [],
                           "location_type": ltype, "include": "N"}
            changes.append([f"{branch} {store}", "(row)", "", name, "masters.NON_STORES",
                            f"added known non-store ({ltype}), Include = N"])
            added += 1
    findings.append(Finding("INFO", "masters.non_stores",
                            f"Non-stores: {flagged} existing rows set to Include = N, {added} rows added.",
                            count=flagged + added))

    rows = []
    for m in merged.values():
        m["source"] = ", ".join(m["copies"]) if m["copies"] else "added (known non-store)"
        if len(m["copies"]) == 4:
            m["source"] = "all four"
        rows.append(m)
    return rows, changes, findings


# ---------------------------------------------------------------------------------------------
# writing

_HEAD_FONT = Font(bold=True)
_HEAD_FILL = PatternFill("solid", fgColor="DDEBF7")


def _write_sheet(ws, header: list[str], rows: list[list], text_cols: tuple[str, ...] = (),
                 widths: dict[str, int] | None = None) -> None:
    """Header in row 1, rows below; key columns get the text format '@' (also for rows typed in
    later) so Excel keeps leading zeros."""
    ws.append(header)
    for c in ws[1]:
        c.font, c.fill = _HEAD_FONT, _HEAD_FILL
    for r in rows:
        # Control characters (e.g. a stray form feed in an allocation description) are not
        # allowed in xlsx cells; replace them with a space.
        ws.append([ILLEGAL_CHARACTERS_RE.sub(" ", v) if isinstance(v, str) else v for v in r])
    for name in text_cols:
        col = header.index(name) + 1
        letter = get_column_letter(col)
        ws.column_dimensions[letter].number_format = "@"
        for (cell,) in ws.iter_rows(min_row=2, min_col=col, max_col=col):
            cell.number_format = "@"
    for i, h in enumerate(header, start=1):
        ws.column_dimensions[get_column_letter(i)].width = (widths or {}).get(h, max(10, min(40, len(h) + 4)))
    ws.freeze_panes = "A2"
    if rows:
        ws.auto_filter.ref = ws.dimensions


def _write_items(path: Path, res: _ItemsResult, cfg) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Items"
    rows = [[r["company"], r["house"], r["brand"], r["type"], r["vsn"], r["description"], r["upc"],
             r["rin"], r["crc"], r["mcx_style"], r["summary"], r["summary_tab"], r["season"], "Y",
             r["comments"], r["src"]["rin"], r["src"]["crc"]] for r in res.rows]
    _write_sheet(ws, ITEMS_HEADER, rows, text_cols=("UPC", "RIN", "CRC", "MCX Style", "VSN"),
                 widths={"Company": 24, "Full Description": 44, "Summary": 30, "UPC": 15,
                         "RIN Source": 34, "CRC Source": 34})

    _write_sheet(wb.create_sheet("Changes"), CHANGES_HEADER, res.changes, text_cols=("UPC", "Old", "New"),
                 widths={"Source": 40, "Note": 60, "UPC": 15})

    cand_header = ["Vendor", "House", "Brand", "Description", "Type (as on sheet)",
                   "Include in Liability?", "Proposed Summary Tab", "UPC", "Item #", "RIN", "CRC",
                   "Source Workbook", "Date added / submitted (as on sheet)"]
    _write_sheet(wb.create_sheet("Candidates"), cand_header, res.candidates,
                 text_cols=("UPC", "RIN", "CRC", "Item #"),
                 widths={"Description": 44, "Source Workbook": 40, "UPC": 15})
    ws_c = wb["Candidates"]
    date_col = cand_header.index("Date added / submitted (as on sheet)") + 1
    for (cell,) in ws_c.iter_rows(min_row=2, min_col=date_col, max_col=date_col):
        if isinstance(cell.value, (dt.datetime, dt.date)):
            cell.number_format = "yyyy-mm-dd"

    _write_sheet(wb.create_sheet("Summary Groups"),
                 ["Summary", "Summary Tab(s)", "Company", "Items", "Note"], res.groups,
                 widths={"Summary": 34, "Company": 30, "Note": 44})

    combine = ", ".join(COMBINE_FILE.format(branch=b) for b in (BASE_COPY, *FILL_COPIES))
    readme = [
        ["Promo item list (master)"],
        [""],
        ["Items: THE promo item list. Edit this sheet. One row per UPC. The report builder reads only this sheet."],
        ["Changes: what the first build filled in or found in conflict (RIN/CRC/MCX Style), and keys used by more than one row. For review; not read by the builder."],
        ["Candidates: promo-typed items on the allocation sheets (Launch / Set / Ltd Ed / Special Price sets) that are NOT on Items. Review them; to add one, copy it into Items. Not read by the builder."],
        ["Summary Groups: each Summary (report column group) with its Summary Tab, company and item count. For checking spelling; not read by the builder."],
        [""],
        ["To add an item: add one row to Items. Type UPC, RIN, CRC and MCX Style as text (the columns are text-formatted, so leading zeros like 020714612221 stay). Write TBC when a number is not known yet. Fill Summary and Summary Tab exactly as spelled on other rows, or the report gets a new column."],
        ["To drop an item without deleting it: set Active to N. The builder ignores rows with Active = N."],
        ["RIN Source / CRC Source say where the number came from: 'Items' = the Items tab, 'Items (NAVY copy)' = another combine file's Items tab, 'allocation: <file>' = an allocation sheet."],
        [""],
        [f"Built from: {combine} (Items tabs); allocation sheets: {', '.join(res.alloc_files)}."],
        [f"Built: {dt.datetime.now():%Y-%m-%d %H:%M} by sellthrough.masters.build_masters (config {Path(cfg.path).name})."],
    ]
    ws_r = wb.create_sheet("README", 0)
    for line in readme:
        ws_r.append(line)
    ws_r["A1"].font = Font(bold=True, size=14)
    ws_r.column_dimensions["A"].width = 140
    wb.active = wb.sheetnames.index("Items")
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def _write_stores(path: Path, rows: list[dict], changes: list[list]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Stores"
    out = [[m["branch"], m["store"], m["name"], m["region"], m["elc_region"], m["mac_door"],
            m["location_type"], m["include"], m["source"], m["comment"]] for m in rows]
    _write_sheet(ws, STORES_HEADER, out, text_cols=("Store",),
                 widths={"Store Name": 40, "Source": 26, "Comment": 30})
    _write_sheet(wb.create_sheet("Changes"), ["Store", "Field", "Old", "New", "Source", "Note"], changes,
                 widths={"Source": 26, "Note": 60})
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def build_masters(cfg) -> list[Finding]:
    """Build promo_items.xlsx and stores.xlsx from the combine files and allocation sheets."""
    res = _build_items(cfg)
    items_path = Path(cfg.paths["items"])
    _write_items(items_path, res, cfg)
    stores, store_changes, store_findings = _build_stores(cfg)
    stores_path = Path(cfg.paths["stores"])
    _write_stores(stores_path, stores, store_changes)
    findings = res.findings + store_findings
    findings.append(Finding("INFO", "masters.written",
                            f"Wrote {len(res.rows)} items, {len(res.candidates)} candidates and {len(stores)} store rows.",
                            where=f"{items_path}; {stores_path}"))
    return findings


# ---------------------------------------------------------------------------------------------
# loading (what the builder calls)

def _yes(value, default: bool = True) -> bool:
    s = _text(value).upper()
    if not s:
        return default
    return s not in ("N", "NO", "FALSE", "0")


def load_items(path: Path | str) -> list[Item]:
    """Active rows of the Items sheet as Item objects, keys normalized."""
    rows = xl.read_rows(path, "Items")
    h = xl.find_header_row(rows, ["UPC", "Summary Tab", "Active"])
    wanted = {h_: h_ for h_ in ITEMS_HEADER if h_ not in ("RIN Source", "CRC Source", "Comments")}
    out = []
    for r in xl.records(rows, h, wanted):
        if not _yes(r["Active"]):
            continue
        upc = _key_text(r["UPC"])
        if not item_key(upc):
            continue  # a row without a usable UPC cannot be matched to anything
        rin, crc, style = _key_text(r["RIN"]), _key_text(r["CRC"]), _key_text(r["MCX Style"])
        out.append(Item(company=_text(r["Company"]), house=_text(r["House"]), brand=_text(r["Brand"]),
                        type=_text(r["Type"]), vsn=_text(r["VSN"]), description=_text(r["Full Description"]),
                        upc=upc, rin=rin, crc=crc, mcx_style=style, summary=_text(r["Summary"]),
                        summary_tab=_text(r["Summary Tab"]), season=_text(r["Season"]), active=True,
                        upc_key=item_key(upc), rin_key=item_key(rin), crc_key=item_key(crc),
                        mcx_style_key=item_key(style)))
    return out


def load_stores(path: Path | str) -> list[Store]:
    """All rows of the Stores sheet; include=False marks rows with Include = N (known non-stores),
    which the builder drops without flagging them."""
    rows = xl.read_rows(path, "Stores")
    h = xl.find_header_row(rows, ["Branch", "Store", "Include"])
    wanted = {"branch": "Branch", "store": "Store", "name": "Store Name", "region": "Region",
              "elc_region": "ELC Region", "location_type": "Location Type", "include": "Include"}
    out = []
    for r in xl.records(rows, h, wanted):
        branch = _text(r["branch"]).upper()
        key = store_key(branch, r["store"]) if branch else None
        if key is None:
            continue
        out.append(Store(branch=branch, store=key, name=_text(r["name"]), region=_text(r["region"]),
                         elc_region=_text(r["elc_region"]),
                         location_type=_text(r["location_type"]).upper() or "STORE",
                         include=_yes(r["include"])))
    return out
