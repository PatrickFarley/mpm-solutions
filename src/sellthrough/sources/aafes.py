"""AAFES extractor: the 1010data "Inventory Trend Report" export (AAFES YYYY-MMDD.xlsx).

Returns one SourceRow per raw export row (grain: location x CRC x UPC), keys normalized and
nothing filtered, summed or zeroed. The builder does that. Because 358 CRCs carry more than one
UPC, the builder must SUM rows by store x CRC; it must never dedupe them.

Findings check the `Overview` sheet, the only place the file states the period it covers.
See notes/1031-files/raw-inputs.md section 1.
"""
from __future__ import annotations

import datetime as dt
import re
import time
from collections import defaultdict
from pathlib import Path

from .. import xl
from ..keys import item_key, number, store_key
from ..model import Extract, Finding, SourceRow

BRANCH = "AAFES"
DATA_SHEET = "Inventory Trend Report"
OVERVIEW_SHEET = "Overview"

# Logical name -> accepted header spellings (matched after norm_header: line breaks collapsed,
# case-folded). 1010data has renamed at least one column before, so the vendor name accepts both.
COLUMNS = {
    "fac": "FAC 7 digit Number",
    "crc": "CRC Child",
    "upc": "UPC",
    "units": "Units",
    "on_hand": "EoP Store On Hand Units",
    "location": "Location Description",
}
# Headers that must all be present on the header row; used to find it (row 2 today).
HEADER_REQUIRED = ["FAC 7 digit Number", "CRC Child", "Units", "EoP Store On Hand Units"]

# "Curr: 02/01/26 to 10/31/26 (YTD)" and "Date: 20261104" on the Overview sheet.
_PERIOD_RE = re.compile(r"Curr:\s*(\d{1,2}/\d{1,2}/\d{2,4})\s*to\s*(\d{1,2}/\d{1,2}/\d{2,4})\s*\((\w+)\)", re.I)
_RUN_DATE_RE = re.compile(r"Date:\s*(\d{8})")


def _parse_mdy(s: str) -> dt.date:
    """'02/01/26' or '02/01/2026' -> date."""
    m, d, y = (int(p) for p in s.split("/"))
    if y < 100:
        y += 2000
    return dt.date(y, m, d)


def _check_overview(path: Path, cfg, findings: list[Finding], meta: dict) -> None:
    """Read the Overview sheet and check the reporting period against the run's config."""
    where = f"{path.name} > {OVERVIEW_SHEET}"
    try:
        rows = xl.read_rows(path, OVERVIEW_SHEET)
    except Exception as e:  # sheet missing or renamed: say so rather than crash the run
        findings.append(Finding("ERROR", "aafes.overview_missing",
                                f"Could not read the Overview sheet ({e}); the week this file covers is unknown.",
                                where=path.name))
        return
    # The period and run date sit in free-text cells; scan every cell rather than fix a position.
    text_cells = [str(c) for r in rows for c in r if isinstance(c, str)]
    period = next((m for c in text_cells if (m := _PERIOD_RE.search(c))), None)
    run = next((m for c in text_cells if (m := _RUN_DATE_RE.search(c))), None)

    if run:
        meta["run_date"] = dt.datetime.strptime(run.group(1), "%Y%m%d").date()
    if not period:
        findings.append(Finding("ERROR", "aafes.period_missing",
                                "The Overview sheet has no 'Curr: <start> to <end> (YTD)' line; "
                                "can't confirm which weeks this file covers.", where=where))
        return

    start, end, kind = _parse_mdy(period.group(1)), _parse_mdy(period.group(2)), period.group(3).upper()
    meta.update(period_start=start, period_end=end, period_text=period.group(0))
    if end != cfg.week_end:
        findings.append(Finding("ERROR", "aafes.period_end",
                                f"AAFES file runs through {end:%m/%d/%y}, but this report is for the week "
                                f"ending {cfg.week_end:%m/%d/%y}. Pull a new export.", where=where))
    if start != cfg.fiscal_year_start:
        findings.append(Finding("ERROR", "aafes.period_start",
                                f"AAFES file starts {start:%m/%d/%y}, not the fiscal year start "
                                f"{cfg.fiscal_year_start:%m/%d/%y}, so its Units are not fiscal YTD.", where=where))
    if kind != "YTD":
        findings.append(Finding("ERROR", "aafes.period_kind",
                                f"AAFES file period is '{kind}', not YTD.", where=where))


def extract(cfg) -> Extract:
    path = Path(cfg.paths["aafes"])
    t0 = time.perf_counter()
    findings: list[Finding] = []
    meta: dict = {"file": str(path)}

    _check_overview(path, cfg, findings, meta)

    # Data sheet: find the header row by names (row 2 today, row 1 is a title).
    rows = xl.read_rows(path, DATA_SHEET)
    h = xl.find_header_row(rows, HEADER_REQUIRED)
    recs = xl.records(rows, h, COLUMNS)

    out: list[SourceRow] = []
    bad_keys = 0
    upcs_per_crc: dict[str, set] = defaultdict(set)
    for r in recs:
        store = store_key(BRANCH, r["fac"])
        key = item_key(r["crc"])
        if store is None or key is None:
            # Not expected in a 1010data export; count it so the run log shows it, and skip it
            # since a row without a store or item key can't join to anything.
            bad_keys += 1
            continue
        upc = item_key(r["upc"])
        if upc:
            upcs_per_crc[key].add(upc)
        out.append(SourceRow(BRANCH, store, key, number(r["units"]), number(r["on_hand"]), source=path.name))

    if bad_keys:
        findings.append(Finding("WARN", "aafes.missing_keys",
                                f"{bad_keys} AAFES rows have no FAC store number or CRC and were skipped.",
                                where=f"{path.name} > {DATA_SHEET}", count=bad_keys))

    multi = sum(1 for s in upcs_per_crc.values() if len(s) > 1)
    meta.update(
        header_row=h + 1,  # 1-based, as Excel shows it
        rows=len(out),
        stores=len({r.store for r in out}),
        crcs=len(upcs_per_crc) or len({r.key for r in out}),
        sold_total=sum(r.sold for r in out),
        on_hand_total=sum(r.on_hand for r in out),
        negative_on_hand_rows=sum(1 for r in out if r.on_hand < 0),
        negative_sold_rows=sum(1 for r in out if r.sold < 0),
        # Distinct UPCs per CRC: the builder must sum across these, never dedupe.
        upcs_per_crc={k: len(v) for k, v in upcs_per_crc.items()},
        crcs_with_multiple_upcs=multi,
        seconds=round(time.perf_counter() - t0, 2),
    )
    findings.append(Finding("INFO", "aafes.rows",
                            f"Read {len(out):,} AAFES rows: {meta['sold_total']:,.0f} units sold, "
                            f"{meta['on_hand_total']:,.0f} on hand; {multi} CRCs carry more than one UPC "
                            f"(rows are summed by store x CRC).",
                            where=f"{path.name} > {DATA_SHEET}", count=len(out)))
    return Extract(BRANCH, out, findings, meta)
