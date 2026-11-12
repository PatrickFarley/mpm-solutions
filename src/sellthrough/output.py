"""Write the builder's results as Excel files Jennifer can open."""
from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from .build import DATA_COLUMNS
from .model import Finding

_LEVEL_ORDER = {"ERROR": 0, "WARN": 1, "INFO": 2}
_LEVEL_FILL = {"ERROR": "FFF4CCCC", "WARN": "FFFFF2CC", "INFO": None}


def _table_sheet(ws, header: list[str], rows: list[list], widths: dict[int, int] | None = None):
    """Header in bold, frozen, with an autofilter; then the rows."""
    ws.append(header)
    for c in ws[1]:
        c.font = Font(bold=True)
    for r in rows:
        ws.append(r)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(header))}{max(len(rows) + 1, 1)}"
    for i, w in (widths or {}).items():
        ws.column_dimensions[get_column_letter(i)].width = w


def write_data(path: Path, rows: list[dict]) -> Path:
    """The report's `data` tab, ready to paste into (or replace) the report workbook's data tab."""
    wb = Workbook()
    ws = wb.active
    ws.title = "data"
    _table_sheet(ws, DATA_COLUMNS, [[r[c] for c in DATA_COLUMNS] for r in rows])
    # Keys as text so leading zeros survive; percentages formatted like the report.
    pct_col = DATA_COLUMNS.index("Sell Through %") + 1
    for row in ws.iter_rows(min_row=2, min_col=pct_col, max_col=pct_col):
        row[0].number_format = "0%"
    wb.save(path)
    return path


def sort_findings(findings: list[Finding]) -> list[Finding]:
    return sorted(findings, key=lambda f: (_LEVEL_ORDER.get(f.level, 9), f.code))


def write_findings(ws, findings: list[Finding]):
    """Findings sheet: ERRORs first, colored so they stand out."""
    fs = sort_findings(findings)
    _table_sheet(ws, ["Level", "Check", "What it means", "Where", "Count"],
                 [[f.level, f.code, f.message, f.where, f.count] for f in fs],
                 widths={1: 8, 2: 34, 3: 110, 4: 40, 5: 8})
    for i, f in enumerate(fs, start=2):
        fill = _LEVEL_FILL.get(f.level)
        if fill:
            for c in ws[i]:
                c.fill = PatternFill("solid", fgColor=fill)


def print_findings(findings: list[Finding], levels=("ERROR", "WARN")) -> None:
    fs = [f for f in sort_findings(findings) if f.level in levels]
    for f in fs:
        # Show which file/sheet the finding is about; several messages don't name it themselves.
        where = f"  [{f.where}]" if f.where else ""
        print(f"  {f.level:5} {f.code}: {f.message}{where}")
    hidden = len(findings) - len(fs)
    if hidden:
        print(f"  (+{hidden} INFO lines in the workbook)")
