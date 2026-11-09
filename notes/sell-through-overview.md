# Promo Sell-Through Report: how it works today

Synthesized from the Nov 4–5, 2026 walkthroughs with Jennifer Consavage (transcripts + screen frames). Detailed, timestamped evidence lives in `notes/timeline/`. Citations like `[v1 0:47]` point to video + time. "(guess)" = inferred, not confirmed.

---

## 1. What the report is for

- **Output:** `Promo Sell Through by Store 2026-MMDD.xlsx`, where MMDD = the Saturday that ends the retail week. It goes out weekly, ideally on **Wednesday**, by email to the internal team and to the Acosta RBMs (regional beauty managers). A nightly Power Automate flow copies it to the external **MPM Field** SharePoint site. [v1 0:27, 1:16]
- **Scope:** only *promotional* items for the current season: **launches, limited editions, gift sets and special-price sets**. Excluded: AR (auto-replenishment) basics, NC (no-charge) items, testers/POSM, and old/clearance items. [v1 0:21]
- **Metric:** `sell-through % = YTD units sold / (YTD units sold + current on-hand units)`. Sold + on-hand stands in for "units shipped to the store", because MPM gets no vendor shipping data. [v1 0:18]
- **Why it matters:**
  - Launches: decide whether and how much to reorder.
  - One-time buys (gift sets): project the leftover inventory after the holidays, which is the buyers' **liability**, and act to sell it down. Buyers want leftovers returned to the vendor or supported with a markdown.
- **Why it's saved as a dated copy every week:** the numbers are YTD totals with no week column, so the only way to see the sell-through as of some past date is to keep the old files. [v3 0:20]
- **Jennifer's stance:** "You don't have to necessarily map what I'm doing today." She cares about the end report. Users are used to its layout, but it "doesn't have to look exactly like this" as long as it is easy to sort and filter. She warns against scope creep and expects item classification to stay manual at first. [v1 0:29, 0:36; v3 0:29]

## 2. The retailers

| Retailer | Short | How data arrives | Item key | Sales source | On-hand source | Distribution centers to drop |
|---|---|---|---|---|---|---|
| Army & Air Force Exchange Service | AAFES | Download from **1010data** website (saved report "PromoST", an Inventory Trend Report, fiscal YTD, completed weeks only) | **CRC** (AAFES item #; one CRC ↔ many UPCs) | the same export (Units) | the same export (EoP Store On Hand Units) | ECOM locations, picked by eye |
| Navy Exchange | NEXCOM / NEX / Navy | Download from **SPS Commerce** analytics site (export tab "Promo Sell Through"; ProductID = RIN, "TY YTD UNITS SLS", "TY WTD UNITS OH") | **RIN** (one RIN ↔ many UPCs) | export | export | stores 9830/9840/9950/9990/9991, i.e. store ≥ 9000 (confirmed in the files; "OTHER" is not a region) |
| Marine Corps Exchange | MCX | Vendor on-hand files arrive by **email**; a colleague (Kathy Mazzei) saves one file per vendor to SharePoint | UPC (MCX "Style" is usually 00 + UPC, but not always; see `files/raw-inputs.md`) | **MPM's MCX Access DB** (query `Promo by Store Brand Item - MCX`) | the emailed files, combined with Power Query | sites 60001 (RDC MCX East Coast), 70001 |
| Coast Guard Exchange | CGX / CG | **Email** (3 files a week: MPM, EL-1, EL-2), saved to SharePoint by Power Automate | UPC | weekly files accumulated in a YTD workbook | the same files (latest week only) | (none mentioned; CGX-902 is the online store, region ECOM) |
| Veterans Canteen Service | VCS | Spreadsheet, sporadic (still waiting on September data) | ? | — | — | **not in the promo report** (there is no VCS combine file) |

**Where the Access databases fit.** MPM keeps two Access databases, and only one of them feeds this report:
- `2026_MPM Sales_Beauty_Fragrance.accdb` (889 MB) holds AAFES and Navy sales history. It is loaded weekly, from the same kind of downloads, for MPM's *other* reports (vendor sales reports and similar). **The promo report doesn't use it.** For AAFES and Navy, the 1010data and SPS exports already contain YTD sales and current on-hand together, so Jennifer pastes those exports straight into the combine files.
- `2026_MPM Sales_Beauty_Fragrance_MCX.accdb` (83 MB) is a copy of that database with the Navy half removed. Its tables are still named "AAFES" and every row says `Source = "AAFES"`, but the data is MCX. **It's used here because MCX sends no YTD sales.** The emailed on-hand files carry only last week's sales, so the year-to-date figure has to come from the history in Access.
- Not known yet: how MCX weekly sales get *into* the MCX database (a load from the vendor files? a template?) and who does it. Worth asking Jennifer; the `{AAFES,NAVY} Load Template` workbooks in `zDatabases Working` suggest the pattern for the other two.

Order of difficulty, hardest first: CGX → MCX → AAFES → Navy. [v1 1:17; v3 0:11]

## 3. Data-flow map (current state)

```mermaid
flowchart LR
  subgraph Upstream["Once per season (manual)"]
    ALLOC["Allocation sheets<br/>2026 Allocation Files/Allocation Sheets/Fall/<br/>ELC_F26, FAB_Promo_F26_Sell-In, HFC_Prestige_F26,<br/>Shiseido Cosmetics_F26, ... (AR/OTB, Type cols)"]
  end
  ALLOC -- "Jennifer hand-picks promo items<br/>(last review 22-Sep)" --> ITEMS["Items tab in each<br/>F26 Combine File - X"]
  ALLOC -. "same list, maintained separately?" .-> ACCESSPROMO["Access: Current_PromoST_ItemList_Tbl"]

  subgraph CGX["CGX"]
    CGMAIL["CGX emails<br/>(3 files a week)"] -- "Power Automate" --> CGRAW["Retailer_CG/Wk#NN Sales Reports 2026_ *.xlsx"]
    CGRAW -- "paste + type week #" --> CGWORK["CGX YTD 2026 Working<br/>Data tab (~407k rows) + Lookups"]
    CGWORK -- "paste values A–Z" --> CGTEAM["2026 CGX YTD (team copy)"]
    CGWORK -- "re-paste all weeks; blank on-hand<br/>except latest week" --> CGLW["data lw oh only<br/>+ Promo ST List lookup"]
    CGLW -- "pivot (Promo ST tab) → Sheet1<br/>zero negatives, drop 0/0 rows" --> CGC["F26 Combine File - CGX<br/>CGX Data → Result_CGX"]
  end

  subgraph MCX["MCX"]
    MXMAIL["Vendor on-hand files (email)"] -- "Kathy saves" --> MXRAW["2026 On Hands/MCX/10-October/1031/<br/>&lt;Vendor&gt; 2026-1031.xlsx"]
    MXRAW -- "Power Query From Folder" --> MXOH["MCX OH tab"]
    ACCESSMCX["Access: 2026_MPM Sales_Beauty_Fragrance_MCX<br/>Promo by Store Brand Item - MCX"] -- "paste" --> MXS["MCX Sales tab"]
    MXOH --> MXR["Result_MCX<br/>(union of store+UPC, SUMIFS)"]
    MXS --> MXR
  end

  subgraph AAFES["AAFES"]
    TENTEN["1010data 'PromoST' report"] -- "export" --> AFRAW["zField do not publish/data/AAFES 2026-1031.xlsx"]
    AFRAW -- "filter to Items CRCs, drop ECOM,<br/>dedupe store+CRC, zero neg OH" --> AFR["F26 Combine File - AAFES<br/>AAFES Data → Result_AAFES"]
  end

  subgraph NAVY["Navy"]
    SPS["SPS Commerce"] -- "export (prior week if NEX data is flagged bad)" --> NXRAW["data/NEX 2026-1024.xlsx"]
    NXRAW -- "new RINs → Items; drop DCs 98x/99x" --> NXR["F26 Combine File - NAVY<br/>NAVY Data → Result_NAVY"]
  end

  ITEMS --> CGC & MXR & AFR & NXR
  ACCESSPROMO --> ACCESSMCX
  CGC -- "paste values" --> REPORT
  MXR -- "paste values" --> REPORT
  AFR -- "paste values" --> REPORT
  NXR -- "paste values" --> REPORT
  REPORT["Promo Sell Through by Store 2026-MMDD<br/>data tab → SETS / LTD ED / LAUNCH / pivots<br/>variance check vs. last report"] -- "clean up, email,<br/>nightly copy to MPM Field" --> OUT(["RBMs, team, partners"])
```

Every arrow without a tool name is a **manual copy/paste**. The only automated steps today are: Power Automate (email → SharePoint for CGX; nightly copy Corporate → Field), Power Query (MCX folder combine), the Access query (MCX sales), and the formulas inside each workbook.

## 4. The common pattern

Each retailer goes through the same shape of transform. If we automate, this is the spec:

1. **Get** YTD sales and latest-week on-hand, per store × item.
   - Sales are summed over the fiscal year to date. The year starts in February ("FEB FORWARD"; AAFES 02/01/26–10/31/26).
   - On-hand comes from the **latest week only**. Summing weekly on-hand overstates stock. [v1 0:14]
2. **Keep only promo items**, meaning items listed on that retailer's Combine `Items` tab, matched by the retailer's key (UPC for CGX/MCX, CRC for AAFES, RIN for Navy).
3. **Drop non-stores**: distribution centers and e-commerce locations.
4. **Dedupe** on store × key *before* summing. A retailer can change an item's description, and the same UPC then shows up twice for a store and double-counts. [v1 1:11]
5. **Store × item population = union** of rows that have sales and rows that have on-hand, so stores with stock but no sales still appear. [v2 0:06]
6. **Clean (row level: each store × item row, before stacking):** negative on-hand → 0 in the report (never in the raw data); done for AAFES, CGX and MCX but not NAVY. A negative *sales* value on one row (more returns than sales YTD) is left as it is, which gives negative sell-through on that row. This is not a week-over-week check; that's step 11. Drop store × item rows where sold = 0 and on-hand = 0. [v1 1:01; v3 0:11]
7. **Enrich** from `Items` (Company, House, Brand, Type, VSN, description, Summary, Summary Tab) and `Stores` (Branch, Region, ELC Region, store name).
8. **Output** one row per store × item with these columns, the same for every retailer: `Branch | Region | ELC Region | Store | Store Name | Company | House | Brand | Type | VSN | Full Description | UPC | RIN | CRC | MCX Style | Summary | Summary Tab | SOLD | ON HAND | Sold + On Hand | Sell Through % | Store + Summary`
9. **Stack** the 4 retailers into the report's `data` tab, in the order CGX → MCX → AAFES → NAVY.
10. **Roll up** into the grid tabs (SETS / LTD ED / LAUNCH, plus Clinique Sets / Estee Lauder Sets):
    - **Rows:** one per store, from a *fixed* store list (REGION | Branch | Store | Store Name). Below them, SUBTOTALS BY RBM (CENTRAL, EAST, SOUTH, WEST, EUROPE, PAC, ECOM), SUBTOTALS BY BRANCH (AAFES, NAVY, MCX, CGX; no VCS) and GRAND TOTALS.
    - **Columns:** one 3-column group (Sold | On Hand | %) per `Summary` value, e.g. "Kylie Special Price Sets".
    - Cells are `=SUMIFS(data!$R:$R, data!$D:$D, $C3, data!$P:$P, F$1)`, i.e. Store + Summary as two criteria (`$S:$S` for on hand). Because the store list is fixed, a store with no activity still gets a row of zeros here.
11. **Check:**
    - *Internal:* a "from Item Sales for Check" row `=SUMIF(data!$P:$P,SETS!AS1,data!$S:$S)`, a VALIDATE row (TRUE/FALSE), and a variance row (`=E291-E294`). This week, LUXE Brands Sets came out FALSE (−6).
    - *Week over week:* she pastes the previous report's subtotals as values into a "LAST REPORT" block, then reads the "TW vs LW" rows. YTD sales are cumulative, so a subtotal should never go down week over week; on-hand can go up, but only a little. This flagged Kylie Special Price Sets at 873 vs 1,666 "last report", but the 1,666 was a paste error in the LAST REPORT block, not a real drop (finding E1). [v3 0:26]
12. **Clean up for distribution (grid level: the grid tabs of the copy that gets sent):** remove the helper columns, the Summary column groups with no activity, and the store rows that are zero across every group. Those zero rows exist because of the fixed store list in step 10; step 6 only removed empty store × item rows from `data`. Then email the file to the distro list.

## 5. Where it's fragile (what automation would fix)

| Problem | Evidence |
|---|---|
| Formulas use hard-coded column letters, so they break when a retailer changes its file layout (it happened during the session) | MCX SUMIFS changed from `N:N/AF:AF` to `P:P/R:R` [v2 0:10] |
| The same item master is kept in many places: 4 Items tabs, CGX Lookups, 3 Access master tables, the Access promo list | [v1 0:45, 1:30] |
| Promo classification is Jennifer's judgment, because vendor allocation sheets label AR/OTB/Type inconsistently | [v1 0:25, 0:33] |
| Distribution centers and ECOM locations are removed by eye, with no exclusion list | [v3 0:08] |
| Leading-zero mismatches between sources (`01100` vs `1100`, `00810…` vs `810…`) | [v2 0:07] |
| ~407k-row CGX workbook is re-pasted in full every week; files are huge (CGX team file 52 MB) | [v1 0:14] |
| Every hop is a manual paste, so there are many chances for silent errors. She caught a sales drop from 1666 to 873 only through the variance check | [v3 0:26] |
| Access files near the size limit (715 MB of 2 GB), split per retailer with no relationships between them | [v1 1:33] |
| NEXCOM data sometimes flagged bad, so she falls back to the prior week by hand | [v3 0:04] |

## 6. Glossary

- **AAFES / NEXCOM (NEX) / MCX / CGX / VCS**: Army & Air Force, Navy, Marine Corps, Coast Guard exchanges; Veterans Canteen Service.
- **CRC**: AAFES internal item number. **RIN**: Navy item number. **MCX Style**: MCX item number (00 + UPC).
- **UPC / GTIN**: barcode number. One retailer item can have several UPCs (e.g. after a packaging change); AAFES has a "primary UPC".
- **AR**: auto-replenishable (excluded). **OTB**: one-time buy (gift sets; liability risk). **NC**: no charge (excluded).
- **Launch / Set / Ltd Ed**: promo types. They map to the report tabs LAUNCH / SETS / LTD ED via the `Summary Tab` column.
- **Summary**: the report column group an item rolls up into (e.g. `3B SETS W`, `CLINIQUE SETS`, `BBY MU EYE QUAD`).
- **Allocation sheet**: per-vendor-group, per-season workbook. The selling team fills in the item details and door spreads; order flow fills in setup and order status. FAB's sheet is split into a Sell-In file and an Order Flow file.
- **Combine file** (`F26 Combine File - <retailer>`): Jennifer's per-retailer "way station" ("the biggest helper column in the universe").
- **RBM**: Regional Beauty Manager, an Acosta employee (5–6 of them, including 2 in Europe). Regions: CENTRAL, EAST, SOUTH, WEST, EUROPE, PAC, ECOM.
- **Door spread**: the split of an allocation across stores ("doors").
- **F26 / S26**: Fall/Spring 2026. Allocation seasons follow the calendar (S = Jan–Jun, F = Jul–Dec); the retail fiscal year runs Feb–Jan.
- **Retail week**: ends Saturday. Fiscal week 1 of 2026 ended 2/7/2026; week 39 ended 10/31/2026.
- **1010data**: AAFES's POS-data portal (Patrick's notes call it "tenten"). **SPS Commerce**: NEXCOM's (and possibly MCX's) data portal.
- **WinRep**: system holding copies of retailer purchase orders (sell-in). It feeds the separate Field Report, not this report.

## 7. Locations

SharePoint site **MPM Corporate**, `https://militaryprestigemarketing.sharepoint.com/mpmcorp/Shared Documents/SP_BeautyFragrance/2026/` (Jennifer works through a OneDrive-synced copy):
- `2026 Retail Sales/Retailer_CG/`: raw CGX weekly files, `2026 CGX YTD.xlsx`, `Working/` (probably holds the Working file)
- `2026 Retail Sales/z_Databases/`: Access DBs `2026_MPM Sales_Beauty_Fragrance` (AAFES + Navy; 715 MB on the call, 889 MB on 11/6) and `…_MCX` (83 MB). She runs local copies from `OneDrive/My Documents/aaaDatabase`.
- `2026 Retail Sales/`: also `Retailer_VCS`, `Weekly Reports`, `MPM Report Distribution.xlsx` (probably the distro list)
- `2026 On Hands/MCX/<MM-Month>/<MMDD>/`: MCX vendor on-hand files
- `2026 Allocation Files/Allocation Sheets/<Season>/`: allocation sheets
- `2026 Field/zField do not publish/`: dated weekly reports, `Combine/` (the 4 combine files), `data/` (AAFES/NEX exports), `0_Items_Stores.xlsx`
- `2026 Field/Field Reports/Fall/`: published copies of the promo report, plus the WinRep-based `2026 Fall Field Report`

External site **MPM Field**: `https://militaryprestigemarketing.sharepoint.com/sites/MPMField/` (RBMs, store-visit PowerPoints).

## 8. Side opportunities raised (separate jobs)

- **Field Report PDFs:** someone may still make one PDF per store by hand every week from `2026 Fall Field Report`. Jennifer wrote a prompt for it and sent it to Pat and Heather, with no follow-up. [v1 1:41]
- **Store-visit photos:** reps build 14–153 MB PowerPoints of untagged photos, so nobody can search for "all Gucci photos". Jennifer's idea is to email photos to a mailbox and have Power Automate tag them. [v1 1:43]
- **Database consolidation:** one item master and one sales store, either Access rebuilt for 2027 or Power BI. Power BI licences for external users are the cost blocker. [v1 1:28]
