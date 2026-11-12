"""Key normalization.

Excel's SUMIFS/MATCH quietly treat number-like text as numbers, so today `01100` matches `1100`
and a 14-digit MCX Style matches a 12-digit UPC. A strict join in Python would not. Every key
therefore goes through one of these functions before it is compared with anything.
"""
from __future__ import annotations

# Values that mean "no key" in the source files.
_MISSING = {"", "TBC", "NA", "N/A", "NO UPC", "NONE", "#N/A"}


def digits(value) -> str | None:
    """Return the digit string of a cell value with leading zeros stripped, or None.

    Handles ints, floats that are whole numbers (1100.0), and text ('01100', ' 020714612221 ').
    Text containing anything other than digits and surrounding whitespace returns None, so a
    stray label such as 'TBC' or 'NO UPC' never becomes a key.
    """
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, float):
        if value != value or value != int(value):  # NaN or fractional: not a key
            return None
        value = int(value)
    if isinstance(value, int):
        s = str(value)
    else:
        s = str(value).strip()
        if s.upper() in _MISSING:
            return None
        if s.endswith(".0") and s[:-2].isdigit():  # number stored as text by a float round-trip
            s = s[:-2]
        if not s.isdigit():
            return None
    s = s.lstrip("0")
    return s or None


def item_key(value) -> str | None:
    """UPC / GTIN / CRC / RIN / MCX Style key: digits, leading zeros stripped."""
    return digits(value)


def store_key(branch: str, value) -> str | None:
    """Store key as used in the store master and the report's `data` tab column D.

    AAFES, NAVY and MCX stores are plain numbers (leading zeros stripped: MCX site '01100' ->
    '1100'). CGX stores carry a 'CGX-' prefix ('101' -> 'CGX-101'), matching the Stores tabs.
    """
    if value is None:
        return None
    if branch == "CGX":
        s = str(value).strip().upper()
        if s.startswith("CGX-"):
            s = s[4:]
        d = digits(s)
        return f"CGX-{d}" if d else None
    return digits(value)


def number(value) -> float:
    """Numeric cell value; blank and non-numeric text count as 0 (e.g. NEX blank on-hand)."""
    if value is None or isinstance(value, bool):
        return 0.0
    if isinstance(value, (int, float)):
        return float(value) if value == value else 0.0
    s = str(value).strip().replace(",", "")
    try:
        return float(s)
    except ValueError:
        return 0.0


def norm_header(value) -> str:
    """Header text for matching: line breaks and runs of spaces collapsed, case-folded."""
    if value is None:
        return ""
    return " ".join(str(value).split()).casefold()
