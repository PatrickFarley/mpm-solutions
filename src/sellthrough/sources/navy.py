"""NAVY extractor: the SPS Commerce "Promo Sell Through" export (NEX YYYY-MMDD.xlsx).

Returns one SourceRow per raw row (grain: store x RIN, unique), keys normalized, nothing
filtered or zeroed. The builder drops DCs (store >= 9000), filters to promo RINs and applies the
NAVY policy (negatives are not zeroed on 10/31, Q8).

The file carries no date at all, so the week it covers comes from the run config
(`navy_week_end`), cross-checked against the date in the file name.
See notes/1031-files/raw-inputs.md section 2.
"""
from __future__ import annotations

import datetime as dt
import re
import time
from pathlib import Path

from .. import xl
from ..keys import item_key, number, store_key
from ..model import Extract, Finding, SourceRow

BRANCH = "NAVY"
DATA_SHEET = "Promo Sell Through"
DC_FROM = 9000  # 9830/9840/9950/9990/9991 are replenishment DCs, not stores

COLUMNS = {
    "rin": "ProductID",
    "store": "StoreNumber",
    "upc": "UPC",
    "on_hand": "TY WTD UNITS OH",
    "sold": "TY YTD UNITS SLS",
}
HEADER_REQUIRED = ["ProductID", "StoreNumber", "TY WTD UNITS OH", "TY YTD UNITS SLS"]

# "NEX 2026-1024.xlsx" -> 2026-10-24
_NAME_DATE_RE = re.compile(r"(\d{4})-(\d{2})(\d{2})")


def _date_from_name(name: str) -> dt.date | None:
    m = _NAME_DATE_RE.search(name)
    if not m:
        return None
    try:
        return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


def extract(cfg) -> Extract:
    path = Path(cfg.paths["navy"])
    t0 = time.perf_counter()
    findings: list[Finding] = []
    week_end = cfg.dates.get("navy_week_end")
    meta: dict = {"file": str(path), "week_end": week_end}

    # --- Which week is this? The file can't tell us; config states it, the file name backs it up.
    if week_end is None:
        findings.append(Finding("ERROR", "navy.week_unknown",
                                "sellthrough.toml has no navy_week_end; the NEX file carries no date, "
                                "so the week it covers is unknown.", where=str(cfg.path)))
    else:
        if week_end != cfg.week_end:
            findings.append(Finding("WARN", "navy.week_lag",
                                    f"NAVY data is through {week_end:%m/%d}, the other retailers through "
                                    f"{cfg.week_end:%m/%d}.", where=path.name))
        name_date = _date_from_name(path.name)
        meta["file_name_date"] = name_date
        if name_date is None:
            findings.append(Finding("WARN", "navy.file_name_date",
                                    f"The NEX file name '{path.name}' has no YYYY-MMDD date to confirm "
                                    f"navy_week_end {week_end:%m/%d/%y}.", where=path.name))
        elif name_date != week_end:
            findings.append(Finding("WARN", "navy.file_name_date",
                                    f"The NEX file name says {name_date:%m/%d/%y}, but navy_week_end in "
                                    f"sellthrough.toml says {week_end:%m/%d/%y}. Check which week the file is.",
                                    where=path.name))

    # --- Data: header found by names (row 3 today: title, blank, header).
    rows = xl.read_rows(path, DATA_SHEET)
    h = xl.find_header_row(rows, HEADER_REQUIRED)
    recs = xl.records(rows, h, COLUMNS)

    out: list[SourceRow] = []
    bad_keys = blank_oh = 0
    for r in recs:
        store = store_key(BRANCH, r["store"])
        key = item_key(r["rin"])
        if store is None or key is None:
            bad_keys += 1
            continue
        if r["on_hand"] is None or r["on_hand"] == "":
            blank_oh += 1  # SPS leaves OH blank when there is none; number() reads it as 0
        out.append(SourceRow(BRANCH, store, key, number(r["sold"]), number(r["on_hand"]), source=path.name))

    if bad_keys:
        findings.append(Finding("WARN", "navy.missing_keys",
                                f"{bad_keys} NAVY rows have no StoreNumber or ProductID (RIN) and were skipped.",
                                where=f"{path.name} > {DATA_SHEET}", count=bad_keys))

    # DCs are kept here (extractors don't filter); note them so dropping them later is expected.
    dc = [r for r in out if int(r.store) >= DC_FROM]
    if dc:
        findings.append(Finding("INFO", "navy.dc_rows",
                                f"{len(dc):,} NAVY rows are at stores numbered {DC_FROM}+ (distribution centers: "
                                f"{', '.join(sorted({r.store for r in dc}))}); the builder drops them.",
                                where=f"{path.name} > {DATA_SHEET}", count=len(dc)))

    # Duplicate store x RIN would double-count; the export has none today, so flag if it appears.
    keys = [(r.store, r.key) for r in out]
    dups = len(keys) - len(set(keys))
    if dups:
        findings.append(Finding("WARN", "navy.duplicate_keys",
                                f"{dups} NAVY store x RIN pairs appear on more than one row; they will be summed.",
                                where=f"{path.name} > {DATA_SHEET}", count=dups))

    meta.update(
        header_row=h + 1,  # 1-based, as Excel shows it
        rows=len(out),
        stores=len({r.store for r in out}),
        rins=len({r.key for r in out}),
        sold_total=sum(r.sold for r in out),
        on_hand_total=sum(r.on_hand for r in out),
        blank_on_hand_rows=blank_oh,
        negative_on_hand_rows=sum(1 for r in out if r.on_hand < 0),
        negative_sold_rows=sum(1 for r in out if r.sold < 0),
        dc_rows=len(dc),
        seconds=round(time.perf_counter() - t0, 2),
    )
    findings.append(Finding("INFO", "navy.rows",
                            f"Read {len(out):,} NAVY rows: {meta['sold_total']:,.0f} units sold YTD, "
                            f"{meta['on_hand_total']:,.0f} on hand ({blank_oh:,} blank on-hand read as 0).",
                            where=f"{path.name} > {DATA_SHEET}", count=len(out)))
    return Extract(BRANCH, out, findings, meta)
