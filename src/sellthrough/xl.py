"""Read worksheets by header name.

Retailers rename and move columns (AAFES 'Vendor Master Description' -> 'Name'; MCX Site moved
from J to P), so nothing here addresses a column by letter. Callers name the headers they need
and get back dicts keyed by those names.
"""
from __future__ import annotations

from pathlib import Path
from typing import Iterable

from python_calamine import CalamineWorkbook

from .keys import norm_header


def sheet_names(path: Path | str) -> list[str]:
    return CalamineWorkbook.from_path(str(path)).sheet_names


def read_rows(path: Path | str, sheet: str | int = 0) -> list[list]:
    """All cell values of one sheet as a list of rows (calamine; values only, read-only)."""
    wb = CalamineWorkbook.from_path(str(path))
    name = wb.sheet_names[sheet] if isinstance(sheet, int) else sheet
    return wb.get_sheet_by_name(name).to_python(skip_empty_area=False)


def find_header_row(rows: list[list], required: Iterable[str], max_scan: int = 30) -> int:
    """Index of the first row (within max_scan) that contains every required header."""
    need = {norm_header(h) for h in required}
    for i, row in enumerate(rows[:max_scan]):
        have = {norm_header(c) for c in row}
        if need <= have:
            return i
    raise ValueError(f"no header row with {sorted(need)} in the first {max_scan} rows")


def column_map(header: list, wanted: dict[str, str | list[str]]) -> dict[str, int]:
    """Map logical names to column indexes.

    `wanted` maps a logical name to one header text or a list of accepted spellings. The first
    column whose normalized header matches wins. Raises if any wanted column is missing.
    """
    norm = [norm_header(c) for c in header]
    out: dict[str, int] = {}
    for logical, spellings in wanted.items():
        options = [spellings] if isinstance(spellings, str) else spellings
        for opt in options:
            n = norm_header(opt)
            if n in norm:
                out[logical] = norm.index(n)
                break
        else:
            raise KeyError(f"column {logical!r} not found (looked for {options}); header = {header}")
    return out


def records(rows: list[list], header_idx: int, wanted: dict[str, str | list[str]],
            stop=None) -> list[dict]:
    """Rows below header_idx as dicts of the wanted columns.

    `stop(row) -> bool` ends reading early (e.g. at an MCX footer row). Fully blank rows are skipped.
    """
    cols = column_map(rows[header_idx], wanted)
    out = []
    for row in rows[header_idx + 1:]:
        if stop and stop(row):
            break
        if all(c is None or c == "" for c in row):
            continue
        out.append({k: (row[i] if i < len(row) else None) for k, i in cols.items()})
    return out
