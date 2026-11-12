"""Shared data structures. Every module talks in these types."""
from __future__ import annotations

from dataclasses import dataclass, field

BRANCHES = ("CGX", "MCX", "AAFES", "NAVY")  # also the stacking order of the report's data tab

# Which Items column each retailer's raw data is matched on.
ITEM_KEY_FIELD = {"CGX": "upc", "MCX": "upc", "AAFES": "crc", "NAVY": "rin"}


@dataclass
class SourceRow:
    """One raw row from a retailer file, keys normalized, NOT yet filtered or cleaned.

    store: keys.store_key(branch, ...)    key: keys.item_key(...) of the retailer's item key
    sold:  YTD units (or the part of YTD this row carries, e.g. one CGX week)
    on_hand: latest-week on-hand units (0 on rows that carry only sales)
    """
    branch: str
    store: str
    key: str
    sold: float
    on_hand: float
    source: str = ""  # file name (and sheet/week if useful), for tracing a number back


@dataclass
class Finding:
    """One check result. level: ERROR (numbers are wrong), WARN (needs a look), INFO."""
    level: str
    code: str          # short dotted slug, e.g. "mcx.file_period"
    message: str       # one plain sentence a non-programmer can act on
    where: str = ""    # file / sheet / cell
    count: int | None = None


@dataclass
class Extract:
    """What a retailer extractor returns."""
    branch: str
    rows: list[SourceRow]
    findings: list[Finding] = field(default_factory=list)
    meta: dict = field(default_factory=dict)  # period dates, files read, raw totals, ...


@dataclass
class Item:
    """One row of the consolidated promo item list (data/master/promo_items.xlsx, sheet Items).

    Display fields keep the text as written (UPC with leading zeros, 'TBC'); the *_key fields
    hold keys.item_key() of them, or None when blank/TBC.
    """
    company: str
    house: str
    brand: str
    type: str
    vsn: str
    description: str
    upc: str
    rin: str
    crc: str
    mcx_style: str
    summary: str
    summary_tab: str
    season: str = ""
    active: bool = True
    upc_key: str | None = None
    rin_key: str | None = None
    crc_key: str | None = None
    mcx_style_key: str | None = None


@dataclass
class Store:
    """One row of the consolidated store list (data/master/stores.xlsx, sheet Stores).

    store is keys.store_key(branch, ...). include=False marks known non-stores (DCs, ECOMM
    returns centers) so dropping them is expected rather than flagged.
    """
    branch: str
    store: str
    name: str
    region: str
    elc_region: str
    location_type: str = "STORE"  # STORE | ECOM | DC | ECOM-RETURNS | OTHER
    include: bool = True
