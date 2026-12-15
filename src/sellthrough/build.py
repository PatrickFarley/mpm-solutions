"""Turn retailer extracts into the report's `data` tab.

This replaces the four Combine workbooks. For each retailer (overview §4):
  1. keep rows whose item key is on the promo list (UPC for CGX/MCX, CRC for AAFES, RIN for NAVY)
  2. keep rows whose store is on the store list with Include = Y (others are logged, not lost silently)
  3. zero negative on-hand per raw row, if that retailer's policy says so
  4. sum by store x item key (this merges duplicate description rows, multiple UPCs per CRC,
     and MCX's separate sales and on-hand rows)
  5. drop store x item rows with sold = 0 and on hand = 0, if the policy says so
  6. enrich from the item and store lists into the 22 report columns
Then stack the retailers in the report's order: CGX, MCX, AAFES, NAVY.
"""
from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass, field

from .config import Config
from .model import BRANCHES, ITEM_KEY_FIELD, Extract, Finding, Item, Store

# The report's data-tab columns, in order (final-report.md §1.1).
DATA_COLUMNS = [
    "Branch", "Region", "ELC Region", "Store", "Store Name", "Company", "House", "Brand", "Type",
    "VSN", "Full Description", "UPC", "RIN", "CRC", "MCX Style", "Summary", "Summary Tab",
    "SOLD", "ON HAND", "Sold + On Hand", "Sell Through %", "Store + Summary",
]


@dataclass
class BuildResult:
    rows: list[dict]                       # data-tab rows, keyed by DATA_COLUMNS
    findings: list[Finding] = field(default_factory=list)
    totals: dict = field(default_factory=dict)  # branch -> {"rows", "sold", "on_hand"}


def _index_items(items: list[Item], branch: str, findings: list[Finding]) -> dict[str, Item]:
    """Map the branch's item key -> Item. First row wins on duplicates, as INDEX/MATCH does."""
    attr = ITEM_KEY_FIELD[branch] + "_key"
    idx: dict[str, Item] = {}
    dups: dict[str, list[Item]] = defaultdict(list)
    for it in items:
        k = getattr(it, attr)
        if not k:
            continue
        if k in idx:
            dups[k].append(it)
        else:
            idx[k] = it
    for k, others in dups.items():
        upcs = ", ".join(o.upc for o in others)
        msg = (f"{branch}: {ITEM_KEY_FIELD[branch].upper()} {k} is on more than one promo item "
               f"(UPCs {idx[k].upc}, {upcs}); all its sales are credited to the first one")
        # Same Summary on every item: the grid totals are unaffected, only a per-UPC view is.
        if all(o.summary == idx[k].summary for o in others):
            findings.append(Finding(
                "INFO", "build.duplicate_item_key",
                f"{msg}. They share Summary {idx[k].summary!r}, so the grid totals are right.",
                where="promo_items.xlsx › Items"))
        else:
            findings.append(Finding(
                "WARN", "build.duplicate_item_key", f"{msg}.",
                where="promo_items.xlsx › Items"))
    return idx


def _store_value(branch: str, store: str):
    """Store as the report shows it: a number for AAFES/NAVY/MCX, text 'CGX-nnn' for CGX."""
    return store if branch == "CGX" else int(store)


def build_branch(cfg: Config, ex: Extract, items: list[Item], stores: dict[tuple, Store],
                 findings: list[Finding]) -> list[dict]:
    branch = ex.branch
    pol = cfg.policy[branch]
    item_idx = _index_items(items, branch, findings)

    acc: dict[tuple[str, str], list[float]] = defaultdict(lambda: [0.0, 0.0])
    unknown_store: dict[str, list[float]] = defaultdict(lambda: [0.0, 0.0, 0])
    excluded: dict[str, list[float]] = defaultdict(lambda: [0.0, 0.0, 0])
    zeroed = zeroed_units = 0

    for r in ex.rows:
        # 1. promo items only
        if r.key not in item_idx:
            continue
        # 2. real stores only; keep a tally of what is dropped and why
        st = stores.get((branch, r.store))
        if st is None:
            u = unknown_store[r.store]; u[0] += r.sold; u[1] += r.on_hand; u[2] += 1
            continue
        if not st.include:
            u = excluded[r.store]; u[0] += r.sold; u[1] += r.on_hand; u[2] += 1
            continue
        # 3. negative on-hand -> 0, per raw row (how AAFES and CGX do it today)
        oh = r.on_hand
        if pol.zero_negative_on_hand and oh < 0:
            zeroed += 1; zeroed_units += oh; oh = 0.0
        # 4. sum by store x key
        a = acc[(r.store, r.key)]
        a[0] += r.sold; a[1] += oh

    # Report the drops. Unknown stores are a WARN: Jennifer may want them added (Q35).
    for store, (s, oh, n) in sorted(unknown_store.items(), key=lambda kv: -abs(kv[1][0]) - abs(kv[1][1])):
        if s == 0 and oh == 0:
            continue
        findings.append(Finding(
            "WARN", "build.store_not_on_list",
            f"{branch} store {store} has promo activity ({s:,.0f} sold, {oh:,.0f} on hand) but is not on "
            f"the store list, so it is left out. Add it to stores.xlsx if it should count.",
            where="stores.xlsx", count=n))
    if excluded:
        s = sum(v[0] for v in excluded.values()); oh = sum(v[1] for v in excluded.values())
        findings.append(Finding(
            "INFO", "build.excluded_locations",
            f"{branch}: left out {len(excluded)} non-store locations marked Include = N "
            f"({', '.join(sorted(excluded))}): {s:,.0f} sold, {oh:,.0f} on hand.",
            where="stores.xlsx"))
    if zeroed:
        findings.append(Finding(
            "INFO", "build.zeroed_negative_on_hand",
            f"{branch}: set {zeroed} negative on-hand rows to 0 (total {zeroed_units:,.0f}).", count=zeroed))

    # 5. + 6. drop empty rows, enrich
    out = []
    dropped_zero = 0
    neg_sold = 0
    for (store, key), (sold, oh) in acc.items():
        if pol.drop_zero_rows and sold == 0 and oh == 0:
            dropped_zero += 1
            continue
        if sold < 0:
            neg_sold += 1
        it = item_idx[key]
        st = stores[(branch, store)]
        total = sold + oh
        out.append({
            "Branch": st.branch, "Region": st.region, "ELC Region": st.elc_region,
            "Store": _store_value(branch, store), "Store Name": st.name,
            "Company": it.company, "House": it.house, "Brand": it.brand, "Type": it.type,
            "VSN": it.vsn, "Full Description": it.description, "UPC": it.upc, "RIN": it.rin,
            "CRC": it.crc, "MCX Style": it.mcx_style, "Summary": it.summary,
            "Summary Tab": it.summary_tab, "SOLD": sold, "ON HAND": oh, "Sold + On Hand": total,
            "Sell Through %": (sold / total) if total else 0,
            "Store + Summary": f"{_store_value(branch, store)}{it.summary}",
        })
    if dropped_zero:
        findings.append(Finding("INFO", "build.dropped_zero_rows",
                                f"{branch}: dropped {dropped_zero} store x item rows with 0 sold and 0 on hand.",
                                count=dropped_zero))
    if neg_sold:
        findings.append(Finding("INFO", "build.negative_sold",
                                f"{branch}: {neg_sold} store x item rows have negative YTD sold (more returns "
                                f"than sales); they are kept and show negative sell-through (Q8).", count=neg_sold))

    # Stable order: store, then UPC, so two runs on the same input produce the same file.
    out.sort(key=lambda r: (str(r["Store"]), str(r["UPC"])))
    return out


def mcx_master_check(ex: Extract, items: list[Item], rows: list[dict]) -> list[Finding]:
    """E5: promo items with no MCX Access master record can never show MCX sales."""
    masters = ex.meta.get("master_eans")
    if not masters:
        return []
    missing = {it.upc_key for it in items if it.upc_key and it.upc_key not in masters}
    if not missing:
        return []
    from .keys import item_key
    stocked = [r for r in rows if item_key(r["UPC"]) in missing and r["ON HAND"] > 0]
    stocked_items = {item_key(r["UPC"]) for r in stocked}
    oh = sum(r["ON HAND"] for r in stocked)
    return [Finding(
        "WARN", "mcx.item_not_in_access_master",
        f"{len(missing)} promo items have no record in the MCX Access master item table, so their MCX "
        f"sales can't be read. {len(stocked_items)} of them have MCX stock ({oh:,.0f} units) and show 0 sold.",
        where="MCX Access › Master Items Table AAFES", count=len(missing))]


def build(cfg: Config, extracts: dict[str, Extract], items: list[Item], stores: list[Store],
          branches: tuple[str, ...] | list[str] = BRANCHES) -> BuildResult:
    """`branches` is what this run was asked to build (all four unless --only); only those
    are reported missing when they have no data."""
    findings: list[Finding] = []
    store_idx = {(s.branch, s.store): s for s in stores}
    result = BuildResult(rows=[])
    for branch in (b for b in BRANCHES if b in branches):
        ex = extracts.get(branch)
        if ex is None:
            findings.append(Finding("ERROR", "build.missing_branch", f"No {branch} data was read; "
                                    f"the report would be missing {branch}."))
            continue
        findings.extend(ex.findings)
        rows = build_branch(cfg, ex, items, store_idx, findings)
        if branch == "MCX":
            findings.extend(mcx_master_check(ex, items, rows))
        result.rows.extend(rows)
        result.totals[branch] = {"rows": len(rows), "sold": sum(r["SOLD"] for r in rows),
                                 "on_hand": sum(r["ON HAND"] for r in rows)}
    result.findings = findings
    return result
