"""MCX extractor: on-hand from the weekly vendor files, YTD sales from MPM's MCX Access database.

MCX sends no single weekly file. On-hand comes from ~24 emailed "Sales by Style" vendor reports
(one folder per week); those carry only the report week's sales, so YTD units come from the
`Sales table AAFES` table of MPM's MCX Access database (despite the name, it holds MCX data).

`extract(cfg)` returns every row, keys normalized and unfiltered; the shared builder filters to
promo items and stores, cleans and sums by store x item (so OH rows and sales rows merge).

Access is read through the 32-bit DAO engine (the only Access driver installed), run in the
built-in 32-bit Windows PowerShell; see `_run_dao` for why that mechanism.
"""
from __future__ import annotations

import base64
import csv
import datetime as dt
import json
import re
import shutil
import subprocess
import tempfile
import time
from collections import defaultdict
from pathlib import Path

from ..keys import item_key, number, store_key
from ..model import Extract, Finding, SourceRow
from ..xl import find_header_row, read_rows, records

BRANCH = "MCX"

# --------------------------------------------------------------------------------------------
# Part 1: on-hand from the vendor files
# --------------------------------------------------------------------------------------------

# Columns we keep, by header name (the files have moved columns before: Site went from J to P).
_OH_COLS = {
    "on_hand": "Qty on Hand",
    "site": "Site",
    "style": "Style",
    "barcode": "Bar Code ID",
}

# Footer: 'Total Inv. Qty = 3,217   Total Inv. Qty Available = ...   Row Count = 1,281'
_FOOTER_QTY = re.compile(r"Total Inv\. Qty\s*=\s*(-?[\d,]+(?:\.\d+)?)", re.I)
_FOOTER_ROWS = re.compile(r"Row Count\s*=\s*([\d,]+)", re.I)

# Parameter cells above the header: 'Start Date: Jun 28, 2026', 'Timeframe:  Last Week', ...
_PARAM = re.compile(r"^\s*(Start Date|End Date|Timeframe|Vendor)\s*:\s*(.*?)\s*$", re.I)


def _is_footer(row: list) -> bool:
    """The data block ends at the row whose first cell starts with 'Total Inv.'."""
    return bool(row) and isinstance(row[0], str) and row[0].strip().startswith("Total Inv.")


def _parse_date(text: str) -> dt.date | None:
    for fmt in ("%b %d, %Y", "%B %d, %Y", "%m/%d/%Y"):
        try:
            return dt.datetime.strptime(text.strip(), fmt).date()
        except ValueError:
            pass
    return None


def _run_date(rows: list[list], hdr: int) -> dt.date | None:
    """Run date printed below the 'Total Inv.' footer: last row, column A ('- 1 -' page no. after)."""
    for row in reversed(rows[hdr + 1:]):
        if row and isinstance(row[0], dt.datetime):
            return row[0].date()
        if row and isinstance(row[0], dt.date):
            return row[0]
        if _is_footer(row):
            return None
    return None


def _parse_params(rows: list[list]) -> dict[str, str]:
    """Report parameters from the rows above the header (each cell holds 'Label: value')."""
    out: dict[str, str] = {}
    for row in rows:
        for cell in row:
            if isinstance(cell, str):
                m = _PARAM.match(cell)
                if m:
                    out.setdefault(m.group(1).title(), m.group(2))
    return out


def read_oh_file(path: Path, week_end: dt.date, style_to_barcode: dict | None = None
                 ) -> tuple[list[SourceRow], list[Finding], dict]:
    """Parse one MCX 'Sales by Style' vendor file into on-hand SourceRows.

    Returns (rows, findings, meta). Every data row is emitted (zero and negative OH included,
    non-store sites included); filtering is the builder's job. If `style_to_barcode` is given,
    every Style key whose Bar Code ID gives a different key is added to it (key -> set of keys).
    """
    name = path.name
    findings: list[Finding] = []
    rows = read_rows(path, 0)
    hdr = find_header_row(rows, _OH_COLS.values())
    params = _parse_params(rows[:hdr])
    recs = records(rows, hdr, _OH_COLS, stop=_is_footer)

    # Footer checksum: the report states its own row count and on-hand total.
    footer = next((r for r in rows[hdr + 1:] if _is_footer(r)), None)
    oh_sum = sum(number(r["on_hand"]) for r in recs)
    meta = {"file": name, "rows": len(recs), "on_hand": oh_sum,
            "start": None, "end": None, "timeframe": params.get("Timeframe", ""),
            "vendor": params.get("Vendor", "")}
    if footer is None:
        findings.append(Finding("ERROR", "mcx.footer_missing",
                                "No 'Total Inv.' footer row found, so the file may be cut short.",
                                where=name))
    else:
        text = " ".join(str(c) for c in footer if isinstance(c, str))
        mq, mr = _FOOTER_QTY.search(text), _FOOTER_ROWS.search(text)
        f_qty = float(mq.group(1).replace(",", "")) if mq else None
        f_rows = int(mr.group(1).replace(",", "")) if mr else None
        meta["footer_on_hand"], meta["footer_rows"] = f_qty, f_rows
        if f_rows != len(recs) or f_qty is None or abs(f_qty - oh_sum) > 0.5:
            findings.append(Finding(
                "ERROR", "mcx.footer_mismatch",
                f"Parsed {len(recs):,} rows / {oh_sum:,.0f} on hand, but the footer says "
                f"{f_rows if f_rows is not None else '?'} rows / "
                f"{f_qty if f_qty is not None else '?'} on hand.", where=name))

    # Run date: on-hand is a snapshot taken when the report runs, whatever its date range says.
    # Parlux 1031 and 1107 had the same stale date range (Jun 28 - Jul 4) but different
    # on-hand, run 11/03 and 11/10. The MCX reports run on the Tuesday after the week ends, so
    # a run date on or before week_end, or more than a week after it, is the wrong on-hand.
    run = _run_date(rows, hdr)
    meta["run_date"] = run
    run_ok = run is not None and week_end < run <= week_end + dt.timedelta(days=7)
    if run is None:
        findings.append(Finding(
            "WARN", "mcx.file_run_date",
            "No run date found in the file's last row, so its on-hand date can't be confirmed.",
            where=name))
    elif not run_ok:
        findings.append(Finding(
            "ERROR", "mcx.file_run_date",
            f"Report was run on {run}, so its on-hand is as of that day, not the end of the "
            f"week ending {week_end}; ask the vendor contact for a file run after {week_end}.",
            where=name, count=len(recs)))

    # Report period: the date range the report was set to. It drives the file's own sales
    # columns (not used: YTD sales come from Access), not its on-hand. Still an ERROR (E7):
    # the report is set up wrong, and its sales columns cover the wrong weeks.
    start = _parse_date(params.get("Start Date", ""))
    end = _parse_date(params.get("End Date", ""))
    meta["start"], meta["end"] = start, end
    if end != week_end:
        on_hand_note = (f" The report was run on {run}, so its on-hand is current; only the "
                        f"date range setting is wrong (a saved manual range)." if run_ok else "")
        findings.append(Finding(
            "ERROR", "mcx.file_period",
            f"Report date range is {start} to {end} (Timeframe: {meta['timeframe'] or '?'}), "
            f"not the week ending {week_end}.{on_hand_note} Ask the vendor contact to set the "
            f"report to the last week.",
            where=name, count=len(recs)))

    # One SourceRow per data row. Key from Style with leading zeros stripped: that is what
    # Excel's SUMIFS does today when it matches the 14-digit Style to the 12/13-digit UPC.
    out: list[SourceRow] = []
    differs = 0
    blank_barcode = 0
    for r in recs:
        site = store_key(BRANCH, r["site"])
        key = item_key(r["style"])
        if site is None or key is None:
            continue
        bkey = item_key(r["barcode"])
        if bkey is None:
            blank_barcode += 1
        elif bkey != key:
            differs += 1
            if style_to_barcode is not None:
                style_to_barcode.setdefault(key, set()).add(bkey)
        out.append(SourceRow(BRANCH, site, key, 0.0, number(r["on_hand"]), source=name))
    skipped = len(recs) - len(out)
    meta.update(style_ne_barcode=differs, blank_barcode=blank_barcode, skipped=skipped)
    if skipped:
        findings.append(Finding("WARN", "mcx.oh_no_key",
                                f"{skipped} rows have no usable Site or Style and were skipped.",
                                where=name, count=skipped))
    return out, findings, meta


def extract_on_hand(cfg) -> tuple[list[SourceRow], list[Finding], list[dict], dict[str, set[str]]]:
    """All vendor files in the week folder: (rows, findings, per-file meta, style_to_barcode)."""
    from ..inputs import mcx_week_files
    folder = Path(cfg.paths["mcx_oh_dir"])
    files = mcx_week_files(folder, cfg.week_end)  # the week subfolder, or this week's dated files
    rows: list[SourceRow] = []
    findings: list[Finding] = []
    metas: list[dict] = []
    style_to_barcode: dict[str, set[str]] = {}
    if not files:
        findings.append(Finding("ERROR", "mcx.no_files", "No MCX vendor .xlsx files in the week folder.",
                                where=str(folder)))
    for p in files:
        try:
            r, f, m = read_oh_file(p, cfg.week_end, style_to_barcode)
        except (ValueError, KeyError) as e:  # no header row / missing column
            findings.append(Finding("ERROR", "mcx.unreadable", f"Could not parse the file: {e}",
                                    where=p.name))
            continue
        rows += r
        findings += f
        metas.append(m)

    # Style vs Bar Code ID: the key comes from Style. Where Bar Code ID is filled in and gives a
    # different key (Style = UPC + extra digit, internal codes such as 00000000053883), an item
    # matched on UPC misses those rows. The pairs go in meta['style_to_barcode'] so the builder
    # can flag promo UPCs that appear only as a Bar Code ID (121 rows / 917 OH on 10/31).
    diff = sum(m["style_ne_barcode"] for m in metas)
    blank = sum(m["blank_barcode"] for m in metas)
    if diff:
        findings.append(Finding(
            "INFO", "mcx.style_vs_barcode",
            f"{diff:,} on-hand rows have a Bar Code ID whose key differs from the Style-derived key "
            f"(key used: Style); {blank:,} rows have a blank Bar Code ID.", count=diff))
    return rows, findings, metas, style_to_barcode


# --------------------------------------------------------------------------------------------
# Part 2: YTD sales from the MCX Access database
# --------------------------------------------------------------------------------------------

# 32-bit PowerShell ships with every 64-bit Windows; from a 64-bit process SysWOW64 is not
# redirected, so this path really is the 32-bit host.
_PS32 = Path(r"C:\Windows\SysWOW64\WindowsPowerShell\v1.0\powershell.exe")
_DUMP_SCRIPT = Path(__file__).with_name("mcx_access_dump.ps1")

# The existing Access query drops these factories (HAVING clause). We keep the same rule; on
# 10/31 it removes 34 units overall (OTHER 6, ELC ESTEE LAUDER NS 28) and none of the promo units.
# (Access's Not Like would also drop a Null factory; the master table has none.)
def _factory_excluded(factory: str | None) -> bool:
    f = (factory or "").strip().casefold()
    return f.endswith("ns") or f.endswith("deleted") or f == "other"


def _run_dao(db: Path, queries: dict[str, str], work: Path) -> dict[str, list[dict]]:
    """Run read-only SQL on an Access file through 32-bit DAO and return rows as dicts.

    Mechanism: the built-in 32-bit Windows PowerShell creates DAO.DBEngine.120 and writes one
    CSV per query (mcx_access_dump.ps1). Chosen over a uv-managed 32-bit Python + pywin32
    because it needs nothing beyond what Jennifer's PC already has (Windows + Office/Access
    32-bit engine): no 32-bit interpreter download, no PyPI access, no second venv. The main
    tool stays 64-bit. VBScript/cscript was the other built-in option, but Microsoft is
    removing VBScript from Windows.

    The script is passed as -EncodedCommand (a script block plus arguments), not -File, so a
    restrictive PowerShell execution policy, which only governs script files, cannot stop it.
    """
    if not _PS32.exists():
        raise RuntimeError(f"32-bit PowerShell not found at {_PS32}")
    qfile = work / "queries.json"
    qfile.write_text(json.dumps(queries), encoding="utf-8")

    def lit(s) -> str:  # PowerShell single-quoted literal
        return "'" + str(s).replace("'", "''") + "'"

    script = _DUMP_SCRIPT.read_text(encoding="utf-8")
    command = f"& {{\n{script}\n}} -DbPath {lit(db)} -OutDir {lit(work)} -QueryFile {lit(qfile)}"
    encoded = base64.b64encode(command.encode("utf-16-le")).decode("ascii")
    proc = subprocess.run([str(_PS32), "-NoProfile", "-NonInteractive", "-EncodedCommand", encoded],
                          capture_output=True, text=True, timeout=900)
    if proc.returncode != 0:
        msg = (proc.stderr or proc.stdout or "").strip()
        raise RuntimeError(f"Access query failed (exit {proc.returncode}): {msg[:2000]}")

    out = {}
    for name in queries:
        with open(work / f"{name}.csv", newline="", encoding="utf-8-sig") as fh:
            out[name] = list(csv.DictReader(fh))
    return out


def _to_date(text: str) -> dt.date | None:
    return dt.date.fromisoformat(text[:10]) if text else None


def _sales_window(cfg) -> tuple[dt.date, dt.date]:
    """Weeks to count: fiscal year start (or 1 January when include_january) to week_end."""
    include_jan = bool(cfg.policy[BRANCH].extra.get("include_january")) if BRANCH in cfg.policy else False
    start = dt.date(cfg.fiscal_year_start.year, 1, 1) if include_jan else cfg.fiscal_year_start
    return start, cfg.week_end


# Our own SQL. It does not use the shared Brand/Date/Store "select" tables: those are global
# state that other reports in the same database overwrite. One row per MasterEAN x store x
# factory x week, so the factory rule is applied (and its effect reported) in Python.
# Dates come back as yyyy-mm-dd text, formatted in SQL, so nothing depends on how the CSV
# writer or the PC's regional settings would render a date.
_D = 'Format({0}, "yyyy-mm-dd")'
_SQL_SALES = f"""
SELECT m.MasterEAN, s.StoreNBR, m.Factory, {_D.format("s.[Curr Year From Day]")} AS FromDay,
       {_D.format("s.[Curr Year To Day]")} AS ToDay, Sum(s.[Qty Sold Period 1]) AS Units
FROM [Sales table AAFES] AS s INNER JOIN [Master Items Table AAFES] AS m
     ON s.ProductCode = m.[UPC Code]
WHERE s.[Curr Year From Day] >= #{{start}}# AND s.[Curr Year To Day] <= #{{end}}#
GROUP BY m.MasterEAN, s.StoreNBR, m.Factory, s.[Curr Year From Day], s.[Curr Year To Day]
"""
_SQL_MASTER = "SELECT DISTINCT MasterEAN FROM [Master Items Table AAFES]"
_SQL_WEEKS = (f"SELECT {_D.format('[Curr Year From Day]')} AS FromDay, "
              f"{_D.format('[Curr Year To Day]')} AS ToDay, Count(*) AS N, "
              "Sum([Qty Sold Period 1]) AS Units FROM [Sales table AAFES] "
              "GROUP BY [Curr Year From Day], [Curr Year To Day]")
_SQL_DATE_SELECT = (f"SELECT {_D.format('[Curr Year From Day]')} AS FromDay, "
                    f"{_D.format('[Curr Year To Day]')} AS ToDay, CInt([Select]) AS Sel "
                    "FROM [Date Select Table AAFES]")


def extract_sales(cfg, extra_queries: dict[str, str] | None = None
                  ) -> tuple[list[SourceRow], list[Finding], dict]:
    """YTD units by MasterEAN x store from a temporary copy of the MCX Access database.

    `extra_queries` lets a caller (tests) pull more tables in the same DAO session; their rows
    come back in meta['extra'].
    """
    findings: list[Finding] = []
    src = Path(cfg.paths["mcx_access"])
    start, end = _sales_window(cfg)
    queries = {
        "sales": _SQL_SALES.format(start=start.strftime("%m/%d/%Y"), end=end.strftime("%m/%d/%Y")),
        "master": _SQL_MASTER,
        "weeks": _SQL_WEEKS,
        "date_select": _SQL_DATE_SELECT,
        **(extra_queries or {}),
    }

    # Never open the database in place (it may sit on SharePoint, and Access writes a lock file
    # next to it): copy it into a temp folder under the run's output folder, query the copy
    # read-only, and delete the copy afterwards.
    t0 = time.perf_counter()
    with tempfile.TemporaryDirectory(prefix="mcx_access_", dir=cfg.out_dir()) as tmp:
        work = Path(tmp)
        copy = work / src.name
        shutil.copyfile(src, copy)
        t_copy = time.perf_counter() - t0
        res = _run_dao(copy, queries, work)
    t_total = time.perf_counter() - t0

    # Weeks loaded in the sales table, and whether the build week is among them.
    loaded = sorted((_to_date(w["ToDay"]), _to_date(w["FromDay"]), number(w["Units"])) for w in res["weeks"])
    last_loaded = loaded[-1][0] if loaded else None
    if last_loaded is None or last_loaded < end:
        findings.append(Finding(
            "ERROR", "mcx.access_week_missing",
            f"The MCX Access sales table runs only to {last_loaded}; the week ending {end} has not "
            f"been loaded, so YTD sales are short.", where=src.name))

    # Sum by key x store, dropping the factories the existing query drops.
    units: dict[tuple[str, str], float] = defaultdict(float)
    excluded_units = 0.0
    excluded_factories: dict[str, float] = defaultdict(float)
    weeks_used: set[tuple] = set()
    no_key = 0.0
    for r in res["sales"]:
        q = number(r["Units"])
        weeks_used.add((r["FromDay"], r["ToDay"]))
        if _factory_excluded(r["Factory"]):
            excluded_units += q
            excluded_factories[r["Factory"]] += q
            continue
        key, store = item_key(r["MasterEAN"]), store_key(BRANCH, r["StoreNBR"])
        if key is None or store is None:
            no_key += q
            continue
        units[(store, key)] += q
    rows = [SourceRow(BRANCH, s, k, q, 0.0, source=f"{src.name}: Sales table AAFES")
            for (s, k), q in units.items()]
    if no_key:
        # Master records without a MasterEAN can never match a promo GTIN, so this is INFO.
        findings.append(Finding("INFO", "mcx.sales_no_key",
                                f"{no_key:,.0f} units have a blank MasterEAN or store and were skipped.",
                                where=src.name))

    # The shared Date Select table drives Jennifer's existing query; show what it selects now
    # so a stale or odd selection is visible next to our own window.
    sel = [d for d in res["date_select"] if number(d["Sel"]) != 0]
    sel_dates = sorted(_to_date(d["FromDay"]) for d in sel)
    sel_ends = sorted(_to_date(d["ToDay"]) for d in sel)
    findings.append(Finding(
        "INFO", "mcx.date_select",
        (f"Access 'Date Select Table AAFES' has {len(sel)} of {len(res['date_select'])} weeks selected"
         + (f", {sel_dates[0]} to {sel_ends[-1]}" if sel else "")
         + f". This build counts weeks {start} to {end} ({len(weeks_used)} weeks with sales)."),
        where=src.name, count=len(sel)))

    meta = {
        "access_file": str(src),
        "window": (start, end),
        "weeks_used": sorted(weeks_used),
        "weeks_loaded": [(f, t) for t, f, _ in loaded],
        "last_week_loaded": last_loaded,
        "date_select": [(_to_date(d["FromDay"]), _to_date(d["ToDay"]), number(d["Sel"]) != 0)
                        for d in res["date_select"]],
        "master_eans": {k for k in (item_key(r["MasterEAN"]) for r in res["master"]) if k},
        "excluded_factory_units": excluded_units,
        "excluded_factories": dict(excluded_factories),
        "units": sum(units.values()),
        "seconds_copy": round(t_copy, 2),
        "seconds_access": round(t_total, 2),
        "extra": {k: res[k] for k in (extra_queries or {})},
    }
    return rows, findings, meta


# --------------------------------------------------------------------------------------------
# Entry point
# --------------------------------------------------------------------------------------------

def extract(cfg, extra_queries: dict[str, str] | None = None) -> Extract:
    """On-hand rows (sold = 0) followed by sales rows (on_hand = 0), unfiltered."""
    t0 = time.perf_counter()
    oh_rows, oh_find, oh_meta, style_to_barcode = extract_on_hand(cfg)
    t_oh = time.perf_counter() - t0
    sales_rows, s_find, s_meta = extract_sales(cfg, extra_queries)
    meta = {
        "files": oh_meta,  # per file: period, timeframe, rows, on hand, footer, Style/Bar Code counts
        "on_hand_rows": len(oh_rows),
        "on_hand_total": sum(r.on_hand for r in oh_rows),
        "style_to_barcode": style_to_barcode,  # Style key -> Bar Code ID keys, where they differ
        "sales_rows": len(sales_rows),
        **s_meta,
        "seconds_on_hand": round(t_oh, 2),
        "seconds_total": round(time.perf_counter() - t0, 2),
    }
    return Extract(BRANCH, oh_rows + sales_rows, oh_find + s_find, meta)
