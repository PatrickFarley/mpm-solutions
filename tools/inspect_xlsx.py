# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl"]
# ///
"""Summarize the structure of Excel workbooks as markdown.

Usage: uv run tools/inspect_xlsx.py <out.md> <file.xlsx> [more.xlsx ...]

For each workbook it reports:
  - package-level features (Power Query, external links, pivots, tables, connections)
  - defined names
  - per sheet: size, visibility, header row, a few sample rows, and per-column formula
    patterns (row numbers normalized so copied-down formulas collapse into one pattern)

Opens files read-only and never writes to them. Point it at local copies, not the
synced SharePoint folder.
"""
import re
import sys
import zipfile
from collections import Counter, defaultdict
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

SAMPLE_ROWS = 3        # data rows shown under the header
MAX_SCAN_ROWS = 300_000  # cap for the formula-pattern scan on very large sheets
MAX_COLS = 80          # widest sheet we print in full
CELL_W = 40            # truncate long cell text in tables

# Row numbers in A1 refs: "B12" -> "B#", "$B$12" -> "$B$#"; whole-column refs (B:B) untouched.
ROW_REF = re.compile(r"(\$?[A-Z]{1,3}\$?)(\d+)\b")


def norm(formula: str) -> str:
    """Collapse row numbers so the same formula copied down compares equal."""
    return ROW_REF.sub(r"\1#", formula)


def short(v) -> str:
    s = "" if v is None else str(v)
    s = s.replace("|", "\\|").replace("\n", " ")
    return s if len(s) <= CELL_W else s[: CELL_W - 1] + "…"


def package_features(path: Path) -> list[str]:
    """Inspect the zip package for things openpyxl doesn't surface."""
    out = []
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        pivots = [n for n in names if n.startswith("xl/pivotTables/") and n.endswith(".xml")]
        caches = [n for n in names if n.startswith("xl/pivotCache/pivotCacheDefinition")]
        tables = [n for n in names if n.startswith("xl/tables/") and n.endswith(".xml")]
        if pivots:
            out.append(f"pivot tables: {len(pivots)} (caches: {len(caches)})")
        if tables:
            out.append(f"Excel tables (ListObjects): {len(tables)}")
        if "xl/connections.xml" in names:
            conns = re.findall(r'name="([^"]+)"', z.read("xl/connections.xml").decode("utf8", "ignore"))
            out.append(f"data connections: {', '.join(conns)}")
        # Power Query stores its M code in a base64 DataMashup blob under customXml.
        for n in names:
            if n.startswith("customXml/item") and n.endswith(".xml"):
                if b"DataMashup" in z.read(n)[:400]:
                    out.append("Power Query (DataMashup) present")
                    break
        # External links: the .rels target is the referenced workbook path.
        for n in names:
            if n.startswith("xl/externalLinks/_rels/"):
                for t in re.findall(r'Target="([^"]+)"', z.read(n).decode("utf8", "ignore")):
                    out.append(f"external link -> {t}")
        if any(n.startswith("xl/vbaProject") for n in names):
            out.append("VBA macros present")
    return out


def sheet_summary(ws_v, ws_f, lines: list[str]):
    """ws_v: values view (cached results); ws_f: formulas view of the same sheet."""
    # Read-only sheets trust the stored <dimension> tag; some writers omit it, so fall
    # back to a full scan when it's missing.
    if ws_v.max_row is None:
        ws_v.reset_dimensions()
        ws_f.reset_dimensions()
        ws_v.calculate_dimension(force=True)
    max_r, max_c = ws_v.max_row or 0, ws_v.max_column or 0
    lines.append(f"- dimensions: `{ws_v.calculate_dimension()}` ({max_r:,} rows x {max_c} cols)")
    if max_r == 0 or max_c == 0:
        return
    ncols = min(max_c, MAX_COLS)

    # Header = first row with at least 2 non-empty cells within the first 15 rows.
    head_rows = list(ws_v.iter_rows(min_row=1, max_row=min(max_r, 15 + SAMPLE_ROWS), max_col=ncols, values_only=True))
    hdr_idx = next((i for i, r in enumerate(head_rows[:15]) if sum(c is not None for c in r) >= 2), 0)
    if hdr_idx:
        lines.append(f"- header detected on row {hdr_idx + 1}; rows above it:")
        for r in head_rows[:hdr_idx]:
            vals = [short(c) for c in r if c is not None]
            if vals:
                lines.append(f"  - {' · '.join(vals)}")
    header = head_rows[hdr_idx] if head_rows else ()
    letters = [get_column_letter(i + 1) for i in range(ncols)]

    lines.append("")
    lines.append("| col | header | " + " | ".join(f"row {hdr_idx + 2 + k}" for k in range(SAMPLE_ROWS)) + " |")
    lines.append("|---|---|" + "---|" * SAMPLE_ROWS)
    samples = head_rows[hdr_idx + 1 : hdr_idx + 1 + SAMPLE_ROWS]
    for i in range(ncols):
        h = header[i] if i < len(header) else None
        vals = [short(r[i]) if i < len(r) else "" for r in samples]
        if h is None and not any(vals):
            continue
        lines.append(f"| {letters[i]} | {short(h)} | " + " | ".join(vals) + " |")
    if max_c > MAX_COLS:
        lines.append(f"\n({max_c - MAX_COLS} more columns not shown)")

    # Formula scan: per column, count normalized patterns and constants.
    patterns: dict[int, Counter] = defaultdict(Counter)
    first_row: dict[tuple, int] = {}
    consts = Counter()
    scanned = 0
    for r_off, row in enumerate(
        ws_f.iter_rows(min_row=hdr_idx + 2, max_row=min(max_r, hdr_idx + 1 + MAX_SCAN_ROWS), max_col=ncols, values_only=True)
    ):
        scanned += 1
        for i, c in enumerate(row):
            if isinstance(c, str) and c.startswith("="):
                p = norm(c)
                patterns[i][p] += 1
                first_row.setdefault((i, p), hdr_idx + 2 + r_off)
            elif c is not None:
                consts[i] += 1
    if patterns:
        lines.append("\nFormula columns (pattern, count, first row seen):")
        for i in sorted(patterns):
            pats = patterns[i].most_common()
            lines.append(f"- **{letters[i]}** ({short(header[i] if i < len(header) else '')}) — "
                         f"{sum(patterns[i].values()):,} formulas, {consts[i]:,} constants")
            for p, n in pats[:4]:
                lines.append(f"  - `{p}` ×{n:,} (from row {first_row[(i, p)]})")
            if len(pats) > 4:
                lines.append(f"  - … {len(pats) - 4} more variants")
    else:
        lines.append("\nNo formulas in data rows (values only).")
    if scanned >= MAX_SCAN_ROWS:
        lines.append(f"\n(formula scan capped at {MAX_SCAN_ROWS:,} rows)")


def inspect(path: Path, lines: list[str]):
    lines.append(f"\n## {path.name}\n")
    lines.append(f"- size: {path.stat().st_size / 1e6:.1f} MB")
    try:
        for f in package_features(path):
            lines.append(f"- {f}")
    except zipfile.BadZipFile:
        lines.append("- not a zip-based workbook; skipped")
        return
    # Two read-only views: cached values and raw formulas.
    wb_v = load_workbook(path, read_only=True, data_only=True)
    wb_f = load_workbook(path, read_only=True, data_only=False)
    try:
        names = list(wb_f.defined_names.items()) if hasattr(wb_f.defined_names, "items") else []
        if names:
            lines.append("- defined names: " + ", ".join(f"`{n}`=`{d.attr_text}`" for n, d in names[:30]))
    except Exception:
        pass
    lines.append("- sheets: " + ", ".join(
        f"`{ws.title}`" + ("" if ws.sheet_state == "visible" else f" ({ws.sheet_state})") for ws in wb_f.worksheets))
    for ws_f in wb_f.worksheets:
        ws_v = wb_v[ws_f.title]
        lines.append(f"\n### {path.name} › {ws_f.title}" + ("" if ws_f.sheet_state == "visible" else f" ({ws_f.sheet_state})"))
        try:
            sheet_summary(ws_v, ws_f, lines)
        except Exception as e:  # keep going; one odd sheet shouldn't stop the report
            lines.append(f"- error reading sheet: {e!r}")
    wb_v.close()
    wb_f.close()


def main():
    out = Path(sys.argv[1])
    lines = ["# Workbook structure", "", "Generated by `tools/inspect_xlsx.py`."]
    for p in sys.argv[2:]:
        print(f"inspecting {p}", flush=True)
        inspect(Path(p), lines)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text("\n".join(lines) + "\n", encoding="utf8")
    print(f"wrote {out}")


if __name__ == "__main__":
    main()
