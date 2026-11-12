# Raw weekly inputs, week ending 10/31/2026

What an automated pipeline has to parse. Built from the local copies in `data/snapshot-1031/raw/` (structure dumps in `data/snapshot-1031/_structure/raw.md` and `cgx-working.md`, plus targeted openpyxl reads, Nov 7 2026). Counts are data rows, excluding title, header, total and footer rows.

## Summary of findings

- **CGX week 39 is double-counted for EL-2.** `Wk#39 Sales Reports 2026_ EL-2.xlsx` has the same data as the month-end `Wk#36-39 … EL-2.xlsx`: all 3,867 rows match, 1,095 units, $44,957.68, and LY too. Its title row still says "Wk#39". The Working file's Data tab loaded it as week 39 on top of weeks 36–38, so CGX EL-2 YTD sales are overstated by **805 units / $32,793** (the real week 39 is about 290 units / $12,165). EL-2 = Clinique, Aveda, Bumble, Kilian, Tom Ford, Jo Malone, Origins, Too Faced, 3B. This affects every promo row for those brands at CGX (CLINIQUE SETS etc.).
- **Month-end files match the weekly files exactly (MPM, EL-1).** Weeks 36–39 in the Working Data tab add up to the EOM file to the unit and cent. The EOM on-hand equals the week-39 on-hand. So the EOM file adds nothing, and a pipeline can use it as a cross-check.
- **All 24 MCX vendor files have the same layout** (header row 11, 34 columns, Site = O, Qty on Hand = A, Style = Q, Bar Code ID = R). The 11/5 SUMIFS break did not come from a vendor file. It came from moving to this "Sales by Style" format: the `old MCX OH` tab was a different report, with BOP/EOP columns, Site in J and Style in H.
- **The MCX Parlux file is stale.** Its period is Jun 28 – Jul 4 2026 ("Manual Date Range"), but it was run on 11/3 like the others. Its on-hand is probably current, but its sold-in-period is not.
- **Navy DCs are 4-digit stores 9830/9840/9950/9990/9991.** The "OTHER" value is not a region. It sits in the unnamed latitude/longitude columns and also appears on real stores (Naples 650, Sanno 485, Lisbon 149, Madrid 545). Do not filter on it.
- **Every retailer has negative on-hand.** AAFES 983 rows, NEX 430, MCX 73 (16 of 24 files), CGX 97 in week 39. Every retailer also has negative sales (AAFES 690 rows, NEX 88, CGX 1–4 per file).
- **The ECOM rule is not consistent.** In the Stores tabs, AAFES `ECOMM * RETURNS` (4 locations), CGX-902/992 and Navy 781 (MYNAVYEXCHANGE.COM) are mapped to region **ECOM**. Even so, AAFES ECOMM rows are absent from `AAFES Data`, while CGX-902 rows are kept in `CGX Data`.

---

## 1. AAFES: `raw/aafes-navy/AAFES 2026-1031.xlsx` (1010data "Inventory Trend Report")

**Layout**
- 19 MB, 3 sheets: `Overview` (report parameters), `Inventory Trend Report` (data), `Report Guide` (metric definitions).
- `Overview` gives the run date (`Date: 20261104`) and `Curr: 02/01/26 to 10/31/26 (YTD)`. This is the only machine-readable proof of the week covered. It also lists Suppliers (43 IDs), Summary Levels and Metrics (`Units, EoP Store On Hand Units`).
- Data sheet: row 1 = title "Inventory Trend Report"; **row 2 = header**; data from row 3. No totals row or footer.
- Header cells contain **line breaks** (`"CRC\nChild"`, `"EoP\nStore\nOn Hand\nUnits"`). Normalize whitespace before matching names.

| col | header | type | notes |
|---|---|---|---|
| A | Vendor Master Number | int | 27 vendors |
| B | Vendor Master Name | str | the Combine `AAFES Data` header says "Vendor Master **Description**", so 1010data has renamed a column at least once |
| C/D | Supplier / Supplier Description | int / str | description is padded with state code |
| E | BRAND | str | 82 brands |
| F | Location (FRC) | int | 6–7 digits; **not** the store key |
| G | FAC 7 digit Number | int | **store key** (matches Stores!B, e.g. 1010729) |
| H | Location Description | str | |
| I | VPN | str | vendor part # |
| J | CRC Child | **str**, 7 digits | **item key** |
| K | Item Description | str | |
| L | UPC | str, 12 or 13 digits | 154,691 × 12, 67,706 × 13; text, leading zeros kept |
| M | Units | int | **YTD** units (fiscal 2/1–10/31) |
| N | EoP Store On Hand Units | int | on-hand at end of period (= latest week) |

**Counts:** 222,397 rows; 206 locations; 6,731 CRCs; Units total 910,683; on-hand total 1,188,851.

**Quirks**
- Grain is location × CRC × UPC (unique). **358 CRCs carry more than one UPC**, giving 11,041 location×CRC keys with 2+ rows. A typical case is an old UPC that holds the sales and a new UPC that holds the stock (e.g. Bom Dia Jet Set: 280 sold/0 OH and 2 sold/230 OH). These rows must be **summed** by FAC+CRC, never deduped. Result_AAFES already does this with SUMIFS.
- Negative values: 690 rows with negative units, 983 with negative on-hand. 883 rows have 0/0.
- Non-store locations: 4 `ECOMM … RETURNS` (FAC 1013107/1013112/1013113/1013114), `ECOMM DROP SHIP FULF` (1013105), `ECOMM FREIGHT RETURN` (1013115), `ECOMMERCE DEFAULT` (1013102). All are FAC **10131xx**. Their values are small or negative.
- 31 of the 206 locations are not on the Combine `Stores` tab: ECOMM ones plus small/contingency stores (Erbil, Al Dhafra, Bondsteel, Livorno, …; 0–425 OH each). An inner join to Stores drops them silently.
- `Report Guide` documents metrics we don't pull but could: **Store Units vs Ecomm Units** (ECOM = Theater 8798 or register 01), BoP/EoP DC on-hand, Return Units, Sell Through %.

**Parse spec:** read sheet `Inventory Trend Report`, header row 2 (normalize `\n` → space), data from row 3. Keep G (FAC), J (CRC), L (UPC), M (Units), N (EoP OH), plus H/K for display. Key = FAC + CRC; **sum** M and N across UPCs. Drop FAC 10131xx (or use the Stores tab and log everything it drops). Check that `Overview` says `Curr: 02/01/26 to <week end> (YTD)`.

## 2. Navy: `raw/aafes-navy/NEX 2026-1024.xlsx` (SPS Commerce export)

**Layout**
- 3 MB, one sheet `Promo Sell Through`. Row 1 = title; row 2 blank; **row 3 = header**; data from row 4. No totals row or footer.
- **No date anywhere in the file.** The week is known only from the filename. This copy is week ending 10/24, because NEX flagged 10/31 bad.

| col | header | type | notes |
|---|---|---|---|
| A | Vendor | str | 24 vendors |
| B | ProductID | **str**, 5–8 digits | **RIN, item key** (lengths 8: 42,029; 7: 9,503; 6: 770; 5: 1,241) |
| C | StyleDescription | str | |
| D | VendorPartNumber | str | |
| E | UPC | str, 12/13 digits | 1 UPC per RIN in this file |
| F | StoreNumber | **str** | **store key** |
| G | Store | str | |
| H, I | *(no header)* | float, or the text `OTHER` | latitude / longitude; `OTHER` when the store has no geo (1,626 rows) |
| J | TY WTD UNITS OH | int, or **blank** (9,579 rows) | latest-week on-hand |
| K | TY YTD UNITS SLS | int | YTD units |

**Counts:** 53,543 rows; 70 stores; 4,754 RINs; on-hand total 232,793; YTD sales total 288,770. Store+RIN is unique (no dedupe needed).

**Quirks**
- DCs: **9830 SE REPLENISHMENT, 9840 NE REPLENISHMT, 9950 WC REPLENISHMENT, 9990 YOKO REPLENISHMENT, 9991 YOKO PROMO**. All have OH but 0 sales. None of them is on the Stores tab.
- `OTHER` in H/I is **not** a region flag. It also marks Naples 650 (1,286 rows), Sanno 485, Lisbon 149 and Madrid 545.
- 781 MYNAVYEXCHANGE.COM (2,387 rows, OH 11,202, sales 9,602) is on the Stores tab as region ECOM, so it is kept.
- 15 stores are not on the Stores tab. Besides the DCs: 740 Bahrain Jebel Ali, 741 Souda, 545 Madrid, 461 YOKO NEX DEPOT, 200 Panama, etc. (small).
- Negatives: 430 rows with negative OH, 88 with negative YTD sales.
- Blank OH must be read as 0.

**Parse spec:** read sheet `Promo Sell Through`, header row 3, data from row 4. Keep B (RIN), E (UPC), F (store), J (OH, blank→0) and K (YTD sales). Key = StoreNumber + RIN. Drop StoreNumber ≥ 9000. The week end must come from the filename or be supplied by the run.

## 3. MCX on-hand: `raw/mcx-oh-1031/<Vendor> 2026-1031.xlsx` (24 files, MCX "Sales by Style" report)

**Layout (identical in all 24 files; checked header by header)**
- One sheet `Page1`. Rows 1–10 = report title and parameters: `Sales by Style`, `Parameters selected are as below:`, `Site/Cmd: All Sites`, `Vendor: <DUNS>-<name>`, `Start Date`, `End Date`, `Class`, `Dept`, `Style No`, `Qty on Hand: Yes`, `Incl Clearance: Yes`, `Incl zero Sales: Yes`, `Timeframe: Last Week`. **Row 11 = header**, data from row 12.
- **Footer:** the second-to-last row has `Total Inv. Qty = N … Row Count = N` in A (and repeated in F). The last row has the run date (A), the page `- 1 -` (M) and the run time (X). Total Inv. Qty and Row Count **matched the parsed rows in all 24 files**, so they are a free checksum.
- 34 columns. The ones that matter:

| col (file) | col in Combine `MCX OH` | header | type |
|---|---|---|---|
| A | B | **Qty on Hand** | float |
| I | J | Qty Sold in Period | int (the report week only) |
| O | P | **Site** | **text with leading zeros** (`01100`) |
| P | Q | Site Name | str |
| Q | R | **Style** | text, 14 chars (GTIN-14 style) |
| R | S | **Bar Code ID** | text 12/13 digits, **often blank** |
| S | T | Description | str |
| AE | AF | DUNS | str |

  (In the Combine `MCX OH` tab, Power Query adds `Source.Name` as column A, so every column moves right by one.)

**Counts:** 91,852 rows across 24 files (3B 521 … Clinique 23,569, HFC 20,882); on-hand total 180,430; 58 sites. Run date 11/3/2026 on all files.

**Quirks**
- **Style is not always `00` + UPC.** Seen patterns: `00` + 12-digit UPC (most); `0` + 13-digit EAN (Dior, HFC, Moroccanoil, Shiseido); `0` + UPC + an extra trailing digit (e.g. `08190290128531` for UPC 819029012853; 3B, Bumble, Origins, NEST, Peace Out…); and internal/padded codes (`00000000053513`, `33864600800261`) whose Bar Code ID is a different UPC. Bar Code ID is blank on 13,312 rows (~14%) (HFC 10,285; Dior 959; Landing 840; Moroccanoil 706; Shiseido 416; Killian all 60). A match on Style needs the Items `MCX Style` column filled in, but it is still `TBC` on the Items sample. A match on Bar Code ID misses the blanks.
- Result_MCX SUMIFS matches text `01100` to the number `1100`, and Style `00020714577872` to GTIN `020714577872`, only because Excel compares numeric-looking text as numbers. A pipeline must normalize explicitly (strip leading zeros on site; normalize UPC to 12/13 digits).
- Non-store sites: **60001 RDC MCX EAST COAST** (OH 995) and **70001 RDC MCX WEST COAST** (OH 790), plus warehouses, RTV sites and closed stores with 0 OH. Marine marts with stock (10113, 10343, 10352, 10353, 10362, ~270–285 OH each; 18101 Beaufort 170) are only partly on the Stores tab.
- Negative OH: 73 rows in 16 files. The "Qty on Hand > 0" filter removes them (and the zero rows).
- **Parlux is stale:** `Start Date: Jun 28, 2026 / End Date: Jul 4, 2026`, `Timeframe: Manual Date Range`.
- The files carry **Qty Sold in Period for the last week only**, not YTD, so they cannot replace the Access sales query without accumulating every week since February.

**Parse spec:** for each `*.xlsx` in the week folder: sheet 1; find the header row where A = `Qty on Hand` (row 11 today); read until the row whose A starts with `Total Inv.`; check that the count and the OH sum equal the footer's Row Count and Total Inv. Qty. Parse `Start Date`/`End Date`/`Timeframe` from rows 5–10 and **reject files whose End Date ≠ the week end**. Keep Site, Style, Bar Code ID and Qty on Hand by **header name**, not by position. Key = int(Site) + normalized UPC (Bar Code ID if present, else derived from Style). Drop OH ≤ 0 and sites 60001/70001 (better: anything not on Stores, logged).

## 4. CGX weekly and month-end: `raw/cgx/Wk#39 Sales Reports 2026_ {MPM,EL-1,EL-2}.xlsx` and `Wk#36-39 …`

**Layout (the same for all 6 files)**
- One sheet named like the file, cut to 31 chars (`Wk#39 Sales Reports 2026~ EL-2`, `Wk#36-39 Sales Reports 2026~ EL`; the EL-1 and EL-2 month-end sheets get **the same** truncated name).
- Row 1 = title (`Wk#39 Sales Reports 2026~ MPM`); row 2 blank; **row 3 = header**; **row 4 = Total row** (A = `Total`); data from row 5. No footer.
- The header uses code/description pairs: A `2 - Department` + B (blank header, description), C `6 - Store` + D (store name), E `Vendor` + F, G `SKU` + H (SKU description), I `VSN`, J `UPC`, then K–T: Net Sales Retail / LY, **M Net Sales Units** / N LY, Gross Margin $ / LY, **Q Closing Stock Units** / R LY, Closing Stock Cost / LY.
- All codes are **text**: store `'901'`, dept `'33'`, SKU, UPC (12/13 digits, leading zeros kept; 7 rows have UPC = `NO UPC`).

**What each variant holds**

| file | vendors | depts | stores | wk39 rows / units / OH |
|---|---|---|---|---|
| MPM | 11 non-ELC vendors (HFC P022, Dior, Kylie, Philosophy, Parlux, NEST, LUXE, SDJ, Olaplex, Farmacy, BPI) | 33 Fragrances, 34 Beauty | 31 | 4,644 / 254 / 21,636 |
| EL-1 | Estee Lauder E737 only | 34 (+30 rows of 33) | 9 | 1,795 / 77 / 5,965 |
| EL-2 | other ELC brands (Clinique C518 = 2,924 rows, Too Faced, Tom Ford, Bumble, Jo Malone, Origins, Aveda, Kilian) **plus 3B T315** | 33, 34 | 8 | 3,867 / 1,095* / 13,249 |

\* This is the 4-week figure. See below.

- The weekly file is **one week** of sales plus closing stock (on-hand) as of the week end. The month-end `Wk#36-39` file is **4 weeks** of sales (fiscal October, wk 36–39) plus closing stock as of the last week.
- Locations: **902 CGX ONLINE EXCHANGE** (all 3 files) and **992 Ecommerce Distribution Center** (MPM, EL-1). Both are on the Combine Stores tab as region ECOM. `CGX Data` in the Combine still contains 21 rows for store 902, so CGX online **is kept**.
- Negatives: OH as low as −14 (18 / 29 / 50 rows with negative OH in MPM / EL-1 / EL-2); 1–4 rows with negative units.
- Total row (row 4) = column sums of the data rows in all 6 files, so it works as a checksum.
- MPM has 2 store+UPC duplicates, both `NO UPC` (Hugo items, two SKUs). Store+SKU is unique.

**Weekly vs month-end (open question 12)**
- MPM: Data-tab weeks 36–39 = 1,047 units / $68,255.96 = the EOM file exactly. OH is identical (21,636) for every one of the 4,644 common keys.
- EL-1: 307 units / $17,471.35, exact match. OH identical.
- The EOM file has extra rows (MPM +65, EL-1 +17): store×SKU rows with sales earlier in the month but none in week 39.
- **EL-2: the weekly `Wk#39` file is a copy of the month-end data.** All 3,867 rows have the same measures, LY included (1,242 LY units in both; the other variants' weekly LY is about a quarter of their EOM LY). The file hashes differ and the title says Wk#39, so it is probably CGX's export run with the wrong date range, not a Power Automate copy (guess, ~65%).

**Parse spec:** sheet 1; header row 3; skip row 4 (`Total`, but use it as a checksum); data from row 5 to the last non-empty row. Rename the blank headers (B Dept Description, D Store Description, F Vendor Description, H SKU Description). Keep C (store), G (SKU), J (UPC), M (units), Q (closing stock units). Key = store + UPC (store + SKU when UPC = `NO UPC`). Week number comes from the filename/title (`Wk#39` or `Wk#36-39`). **Validation to add:** a weekly file's LY units should be ~¼ of the prior EOM's; a week's units should not equal a month-end file's; when the EOM file arrives, check that Σ weekly = EOM per variant.

## 5. CGX accumulator: `raw/cgx/CGX YTD 2026 Working.xlsx` (151 MB)

17 sheets: pivots (`Pivot`, `by Week`, `by Store`, `by House`, `by Item`, `Company Check`, 3 × `ELC by …`), `Data old`, **`Data`**, **`Lookups`**, `Sheet1`, `Promo ST`, `Promo ST ELC` (hidden), **`data lw oh only`**, `UPCs data file mismatch`. 11 pivot tables, 3 caches, ~30 slicers.

**`Data` tab (Excel table `Table2`)**: header row 1, 407,156 rows, weeks **1–39**, no duplicate week+store+SKU.
- A–T = the raw file's 20 columns pasted as-is (codes stay text). U/V `DB Local Closing Stock Retail` / LY are **always blank**, because the raw files don't have them.
- **X `Wk (if applicable)` is typed by hand** for each pasted block. It is the only thing that tells the weeks apart.
- Formula columns: W Month = VLOOKUP(Wk, Lookups!O:P); Y Vendor Name / Z House / AA Brand / AB Promo = VLOOKUP(UPC, Lookups!E:I); AC Week-Ending = VLOOKUP(Wk, Lookups!O:Q); AD CGX-Store2 = `"CGX-"&store`. AF holds the note "If entering EOM file, remove the applicable weeks".
- Rows per week: weeks 1–5 have about 3× the rows of later weeks (MPM ~9,400 vs ~3,100–4,600). There are no duplicates, so CGX's early-season files must have included more zero rows (guess).
- On-hand is stored for every week (columns Q/S). Summing it across weeks would overstate stock, which is why the next tab exists.
- **Week 39 EL-2 = 3,867 rows / 1,095 units / $44,957.68**, against 260–285 units in each of weeks 36–38. This is the double count described above.
- Negative-OH rows per week grow from 9 (wk 1) to 97 (wk 39).

**`data lw oh only` tab** (plain range, not a table): row 1 banner "DO NOT DISTRIBUTE", **header row 2**, 407,156 rows (all weeks pasted again as values).
- Closing-stock columns Q–V are blank for weeks 1–38 and filled only for week 39 (10,306 rows), so YTD sales and latest on-hand sit in one range.
- **Question 18, answered: the columns are mislabeled.** The tab has 28 columns (A–AB); Data has 32. W–Z line up (Month, Wk, Vendor Name, House), but **AA is headed "Promo" and holds Data's Brand** (`CL FACE`, `EL FACE`, `NS` …), and AB `Promo ST List` (yes/no lookup against Combine Items) has overwritten the place where Data's real Promo value would have been. Data's AC/AD (Week-Ending, CGX-Store2) are not carried over. C's header is `6`, not `6 - Store`. This doesn't hurt the promo report, which filters on AB (9,173 `yes` / 397,983 `no`). But the Lookups promo label is lost in this tab, and anyone filtering "Promo" here gets brands.

**`Lookups` tab**: header row 1. A–I = item master (Vendor Description, SKU, SKU Description, VSN, **UPC (text)**, Vendor Name, House, Brand, Promo): 10,608 rows, **56 duplicate UPCs** (VLOOKUP takes the first one, silently). Vendor Name has 46 values; a `z` prefix marks discontinued, no-charge or not-MPM lines (`zbareMinerals`, `zELC SMASHBOX`, `zCOTY NS`). The Promo labels are free text with inconsistent spellings (`no charge S24`, `No Charge - S26`, `No Charge F25`, `No Charge`; `Set - F25` vs `Set`), and also `before MPM`, `before S24`, `Basic` and `zNOT MPM`. O–Q = fiscal calendar: Week 1–53 → Month (`01-FEB` … `12-JAN`) → Week-Ending (2/7/2026 … 2/6/2027).

**Other tabs**: `Data old` = 102k rows in an older 33-column layout (with Var% columns). `Sheet1`/`Promo ST` = the pivot output (Store, SKU, VSN, Desc, UPC, Sales Units, OH Units) feeding Combine `CGX Data`. `UPCs data file mismatch` = 50 Lookups rows whose UPC differs from the data file.

**Parse spec (to replace this workbook):** don't parse it. Keep the weekly raw files (52 weeks × 3) as the source of truth and rebuild YTD on each run: union of all weekly files for the fiscal year, with the week from the filename. Leave out `Wk#NN-MM` month-end files (or use them only to reconcile). YTD sales = Σ units by store+UPC; on-hand = the latest week's closing stock. If we must read the Working file instead: sheet `Data`, header row 1, keep C, G, J, M, Q and X (week); drop rows with X = 39 for EL-2 vendors until the file is fixed.

## 6. Questions

Questions this note answered or raised are tracked in `../open-questions.md` (Q7, Q8, Q12, Q18, Q18d, Q21, Q25, Q34–Q37), with the evidence. They are not repeated here.

## 7. Fragility points

1. **CGX file mix-up passes unnoticed.** Nothing checks that a weekly file covers one week. The LY units ratio or a units-vs-EOM check would have caught this week's EL-2 error.
2. **Hand-typed week number** (CGX Data X) and a whole-table re-paste of 407k rows every week.
3. **Stale vendor file** (MCX Parlux, July dates) goes into the folder combine with no date check.
4. **Header renames** by the providers (AAFES "Vendor Master Name" vs "…Description"; headers with line breaks). Map columns by normalized header name, never by letter.
5. **Implicit text↔number coercion** in SUMIFS/MATCH (`01100` vs `1100`; 14-digit Style vs 12-digit GTIN; `TEXT($D#,"#")` in the Stores lookups). This works today by accident.
6. **Silent drops on lookup joins:** 31 AAFES locations and 15 NEX stores are not on Stores; 56 duplicate UPCs in CGX Lookups.
7. **MCX Style ≠ UPC** for a large share of rows, and Bar Code ID is blank on ~14% of rows. Items `MCX Style` = `TBC`.
8. **NEX file has no internal date.** A wrong-week file can't be detected from its content.
9. CGX month-end and weekly files land in the same folder with similar names. The EL-1/EL-2 EOM sheet names truncate to the same `…~ EL`.
