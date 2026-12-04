"""List the promo items with no record in the MCX Access master (build finding mcx.item_not_in_access_master).

Usage (repo root): uv run python tools/mcx_items_not_in_master.py --config sellthrough-1114.toml
Writes '<out_dir>/MCX items not in Access master <week>.xlsx', one row per item, with its MCX on hand
from the run's data tab ('data <week>.xlsx', which must exist).
"""
import argparse
from collections import defaultdict

import openpyxl
from openpyxl.styles import Font

from sellthrough import config
from sellthrough.keys import item_key
from sellthrough.masters import load_items
from sellthrough.sources import mcx

ap = argparse.ArgumentParser()
ap.add_argument("--config", required=True)
args = ap.parse_args()
cfg = config.load(args.config)
wk = cfg.week_end.strftime("%Y-%m%d")

items = load_items(cfg.paths["items"])
_, _, meta = mcx.extract_sales(cfg)
masters = meta["master_eans"]

# MCX on hand / sold / stores by UPC from our data tab
data = openpyxl.load_workbook(cfg.out_dir() / f"data {wk}.xlsx", read_only=True)
ws = data.worksheets[0]
it = ws.iter_rows(values_only=True)
hdr = [str(h).strip() if h is not None else "" for h in next(it)]
ix = {h: i for i, h in enumerate(hdr)}
oh, sold, stores = defaultdict(float), defaultdict(float), defaultdict(set)
for r in it:
    if str(r[ix["Branch"]]).strip().upper() != "MCX":
        continue
    k = item_key(r[ix["UPC"]])
    oh[k] += float(r[ix["ON HAND"]] or 0)
    sold[k] += float(r[ix["SOLD"]] or 0) if "SOLD" in ix else 0
    if (r[ix["ON HAND"]] or 0) > 0:
        stores[k].add(r[ix["Store"]])

seen, rows = set(), []
for i in items:
    if not i.upc_key or i.upc_key in masters or i.upc_key in seen:
        continue
    seen.add(i.upc_key)
    rows.append([i.upc, i.company, i.brand, i.description, i.mcx_style, i.summary, i.summary_tab, i.season,
                 oh.get(i.upc_key, 0), len(stores.get(i.upc_key, ()))])
rows.sort(key=lambda r: (-r[8], r[1] or "", r[2] or "", r[3] or ""))

out = openpyxl.Workbook()
ws = out.active
ws.title = "Not in Access master"
ws.append(["UPC", "Company", "Brand", "Description", "MCX Style", "Summary", "Tab", "Season",
           "MCX on hand", "MCX stores with stock"])
for c in ws[1]:
    c.font = Font(bold=True)
for r in rows:
    ws.append(r)
ws.freeze_panes = "A2"
for col, w in zip("ABCDEFGHIJ", (15, 22, 22, 50, 14, 32, 10, 12, 12, 12)):
    ws.column_dimensions[col].width = w
path = cfg.out_dir() / f"MCX items not in Access master {wk}.xlsx"
out.save(path)
print(f"{len(rows)} items, {sum(1 for r in rows if r[8] > 0)} with MCX stock ({sum(r[8] for r in rows):,.0f} units)")
print(f"wrote {path}")
