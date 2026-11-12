"""Compare built data rows with the `data` tab of a published report.

Rows are matched on Branch x Store x UPC with keys normalized (the report stores AAFES/NAVY/MCX
stores as numbers and UPCs as text; a strict comparison would not match). Duplicate keys in the
report (the 158 NAVY duplicates on 10/31) are summed and counted.
"""
from __future__ import annotations

from collections import defaultdict
from pathlib import Path

from . import xl
from .build import DATA_COLUMNS
from .keys import item_key, number, store_key
from .model import BRANCHES, Finding


def read_report_data(path: Path) -> list[dict]:
    """The report's data tab (one reader for the whole tool lives in report_io)."""
    from .report_io import read_data
    return read_data(path)


def _key(r: dict) -> tuple:
    b = str(r["Branch"]).strip().upper()
    return (b, store_key(b, r["Store"]), item_key(r["UPC"]))


def _index(rows: list[dict]) -> tuple[dict, dict, dict]:
    """key -> [sold, on hand]; key -> Summary; key -> count (for duplicates)."""
    vals: dict[tuple, list[float]] = defaultdict(lambda: [0.0, 0.0])
    summ: dict[tuple, str] = {}
    cnt: dict[tuple, int] = defaultdict(int)
    for r in rows:
        k = _key(r)
        v = vals[k]
        v[0] += number(r["SOLD"]); v[1] += number(r["ON HAND"])
        summ.setdefault(k, str(r["Summary"]))
        cnt[k] += 1
    return vals, summ, cnt


def compare(built: list[dict], report: list[dict]) -> dict:
    """Return per-branch totals, per-branch x Summary deltas, and row-level differences."""
    b_vals, b_sum, _ = _index(built)
    r_vals, r_sum, r_cnt = _index(report)
    by_branch = {b: {"built_rows": 0, "built_sold": 0.0, "built_oh": 0.0,
                     "report_rows": 0, "report_sold": 0.0, "report_oh": 0.0,
                     "only_built": 0, "only_report": 0, "value_diff": 0, "same": 0,
                     "report_dup_keys": 0} for b in BRANCHES}
    by_summary: dict[tuple, list[float]] = defaultdict(lambda: [0.0, 0.0])  # (branch, summary) -> delta
    diffs = []
    for k in set(b_vals) | set(r_vals):
        branch = k[0]
        t = by_branch.setdefault(branch, dict.fromkeys(by_branch["CGX"], 0))
        b = b_vals.get(k); r = r_vals.get(k)
        summary = b_sum.get(k) or r_sum.get(k) or ""
        if b:
            t["built_rows"] += 1; t["built_sold"] += b[0]; t["built_oh"] += b[1]
        if r:
            t["report_rows"] += 1; t["report_sold"] += r[0]; t["report_oh"] += r[1]
            if r_cnt[k] > 1:
                t["report_dup_keys"] += 1
        if b and r:
            if abs(b[0] - r[0]) < 1e-9 and abs(b[1] - r[1]) < 1e-9:
                t["same"] += 1
                continue
            t["value_diff"] += 1; kind = "different values"
        elif b:
            t["only_built"] += 1; kind = "only in build"
        else:
            t["only_report"] += 1; kind = "only in report"
        bs, bo = (b or [0, 0]); rs, ro = (r or [0, 0])
        d = by_summary[(branch, summary)]
        d[0] += bs - rs; d[1] += bo - ro
        diffs.append({"Branch": branch, "Store": k[1], "UPC key": k[2], "Summary": summary, "Kind": kind,
                      "Built SOLD": bs, "Report SOLD": rs, "Built ON HAND": bo, "Report ON HAND": ro,
                      "Report copies": r_cnt.get(k, 0)})
    diffs.sort(key=lambda d: (d["Branch"], d["Summary"], d["Store"] or "", d["UPC key"] or ""))
    return {"by_branch": by_branch, "by_summary": dict(by_summary), "rows": diffs}


def findings_from(cmp: dict, report_name: str) -> list[Finding]:
    """Turn the comparison into findings: one line per branch whose totals disagree."""
    out = []
    for b, t in cmp["by_branch"].items():
        ds, do = t["built_sold"] - t["report_sold"], t["built_oh"] - t["report_oh"]
        if not t["report_rows"] and not t["built_rows"]:
            continue
        if abs(ds) < 0.5 and abs(do) < 0.5 and not (t["only_built"] or t["only_report"] or t["value_diff"]):
            out.append(Finding("INFO", "reconcile.branch_matches",
                               f"{b}: the report matches the raw files exactly "
                               f"({t['report_rows']:,} rows, {t['report_sold']:,.0f} sold, {t['report_oh']:,.0f} on hand)."))
            continue
        out.append(Finding(
            "ERROR" if abs(ds) >= 0.5 else "WARN", "reconcile.branch_differs",
            f"{b}: the report shows {t['report_sold']:,.0f} sold / {t['report_oh']:,.0f} on hand, the raw files give "
            f"{t['built_sold']:,.0f} / {t['built_oh']:,.0f} ({ds:+,.0f} / {do:+,.0f}). Rows: {t['same']:,} same, "
            f"{t['value_diff']:,} with different numbers, {t['only_built']:,} missing from the report, "
            f"{t['only_report']:,} only in the report.",
            where=f"{report_name} › data"))
    return out


def write_diff_sheets(wb, cmp: dict) -> None:
    """Add 'Reconcile by branch', 'Reconcile by Summary' and 'Row differences' sheets to wb."""
    from .output import _table_sheet
    ws = wb.create_sheet("Reconcile by branch")
    hdr = ["Branch", "Report rows", "Built rows", "Report SOLD", "Built SOLD", "Δ SOLD",
           "Report ON HAND", "Built ON HAND", "Δ ON HAND", "Same rows", "Different numbers",
           "Missing from report", "Only in report", "Duplicate keys in report"]
    rows = []
    for b, t in cmp["by_branch"].items():
        rows.append([b, t["report_rows"], t["built_rows"], t["report_sold"], t["built_sold"],
                     t["built_sold"] - t["report_sold"], t["report_oh"], t["built_oh"],
                     t["built_oh"] - t["report_oh"], t["same"], t["value_diff"], t["only_built"],
                     t["only_report"], t["report_dup_keys"]])
    _table_sheet(ws, hdr, rows)
    ws = wb.create_sheet("Reconcile by Summary")
    srows = sorted(([b, s, d[0], d[1]] for (b, s), d in cmp["by_summary"].items()),
                   key=lambda r: -abs(r[2]) - abs(r[3]))
    _table_sheet(ws, ["Branch", "Summary", "Δ SOLD (built − report)", "Δ ON HAND"], srows,
                 widths={2: 36})
    ws = wb.create_sheet("Row differences")
    cols = ["Branch", "Store", "UPC key", "Summary", "Kind", "Built SOLD", "Report SOLD",
            "Built ON HAND", "Report ON HAND", "Report copies"]
    _table_sheet(ws, cols, [[d[c] for c in cols] for d in cmp["rows"]], widths={4: 36, 5: 18})
