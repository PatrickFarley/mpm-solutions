# Final report: `Promo Sell Through by Store 2026-MMDD.xlsx`

Source files (local copies, read-only): `data/snapshot-1031/report/Promo Sell Through by Store 2026-1031.xlsx` (built on the recorded 11/4–11/5 calls) and `...2026-1010.xlsx` (the previous report). Structure dump: `data/snapshot-1031/_structure/report.md`. Analysis scripts (openpyxl, run with `uv run --with openpyxl python -I`) are in the session scratchpad, `agentB/` (`meta.py`, `data_tab.py`, `recalc.py`, `lastrep.py`, `diffdata.py`, `navy.py`, `navy2.py`, `wow.py`, `piv.py`).

Cell references are to the **1031** file unless marked `[1010]`.

---

## 0. Headline findings

1. **The Kylie Special Price Sets "drop" (1,666 → 873) is a false alarm caused by pasting the wrong tab.** The whole SETS "LAST REPORT" block in 1031 (`SETS!E300:GN314`) is a copy of the **1010 LAUNCH** subtotals (`[1010] LAUNCH!E271:GN285`), not of the 1010 SETS subtotals. All 173 non-zero columns match 1010 LAUNCH column for column; none match 1010 SETS. 1,666 is `[1010] LAUNCH!AR278`, the Sold grand total of the LAUNCH group **CK MISTS** (header `AS1`); 1,272 / 241 / 153 are `[1010] LAUNCH!AR281:AR283`. The real Kylie Special Price Sets numbers are **692 → 873 sold** (AAFES 396 → 577, NAVY 296 → 296, MCX 0 → 0, CGX 0 → 0; `[1010] SETS!AR284:AR291` vs `SETS!AR284:AR291`). Supporting evidence: the 1010 workbook is saved with `activeTab=2` (LAUNCH), so it opened on LAUNCH when she went to copy; the extra width of the LAUNCH block (to column GN) is why 1031 SETS now has a used range `A1:GN333` while its grid ends at CK. LTD ED and LAUNCH LAST REPORT blocks were pasted correctly (41 and 173 columns match their own 1010 tabs).
2. **Real drops that nobody flagged:**
   - **3B Sets W NAVY 547 → 0, 3B Sets M NAVY 676 → 429** (`[1010] SETS!H288` vs `SETS!H288`; `E288`). 167 NAVY 3B rows are gone from the 1031 `data` tab.
   - **K-Beauty BRAYE 503 → 0** (`LAUNCH` column for header "K-Beauty BRAYE"). The Items `Summary` value changed from `K-Beauty BRAYE` to `K-Beauty - BRAYE`, so 468 data rows (589 units sold, 4,240 on hand) no longer match any grid header. VALIDATE stays TRUE because the check row keys on the same header.
3. **NAVY data in the 1031 report is mostly stale.** The NAVY block of the 1031 `data` tab has the same 5,653 rows as 1010, and 5,486 store×UPC rows have *identical* SOLD and ON HAND to the 1010 report (YTD sales can't stand still for 3 weeks). Only the first ~167 rows are new (they match `NEX 2026-1024`), and they replaced the 3B rows instead of being added. Result: 158 duplicate store×UPC keys (e.g. store 437, UPC 810912035645 appears twice: 5/7 from NEX 1024 and 2/10 from the old data). The 1031 NAVY rows equal `F26 Combine File - NAVY › Result_NAVY` rows 2–5654 exactly, so the problem is inside the NAVY combine (its pasted `Y:AB` block), not in the paste into the report. NAVY total sold went *down*, 17,026 → 16,997.
4. **The pivot tabs are stale in both files.** One pivot cache feeds `Pivot_store` and `Pivot_store_item`; it was last refreshed 2026-10-01 17:51 and points at a fixed range `data!A1:V28440` (28,440 records). The `data` tab now has 32,276 rows. Pivot grand total sold = 59,375 (`Pivot_store!C1973`) vs 96,143 in the data tab (1010: 76,100). Even a refresh would drop ~3,800 rows.
5. Grid formulas (open question 18c) are `SUMIFS` on **Store (data!D) + Summary (data!P)**, not on the `Store + Summary` column V. Column V is unused by any formula in the workbook.
6. The workbook is saved with **manual calculation** (`calcMode="manual"` in `xl/workbook.xml`). Cached values in both files are consistent with their own data tabs (I recomputed every store-row SUMIFS; 0 mismatches), but any generator or reader that trusts cached values depends on someone having pressed F9.

---

## 1. Sheets in the 1031 report

Workbook-level facts (both files identical in structure):

- Sheets, in order: `SETS`, `LTD ED`, `LAUNCH`, `Pivot_store`, `Pivot_store_item`, `data`, `Clinique Sets`, `Estee Lauder Sets`. All visible. No hidden rows or columns. No merged cells (group headers are a single cell in the middle column of each 3-column group, center-aligned). No conditional formatting, no data validation.
- Tab colors: grids `FF9BC2E6` (light blue), pivots `FFC6E0B4` (light green), Clinique/EL Sets `FF66CCFF`, data none.
- Defined names: only the hidden `_xlnm._FilterDatabase` autofilter ranges and 16 `Slicer_*` names (value `#N/A`, normal for slicers). No user named ranges.
- **No external links** (`xl/externalLinks/` absent). Every sheet reads only from `data` or from itself.
- One pivot cache (cacheId 4 in 1031, 97 in 1010; identical content, md5 of records equal in both files), 2 pivot tables, 16 slicer caches (8 per pivot: Branch, Region, Store Name, Company, House, Summary, Full Description, UPC). No slicer has anything deselected.
- `calcMode="manual"`. Created 2025-11-20 by Jennifer; 1031 last saved 2026-11-05 13:47 UTC (≈ 8:47 AM local, mid-session).
- Same `workbookView` uid in 1010 and 1031: the 1031 file is a Save-As of the 1010 file.

### 1.1 `data` (the only input to everything else)

- `A1:V32276` (32,275 data rows). Values only, no formulas (pasted from the 4 `Result_*` tabs). Autofilter range is stale: `A1:W44678`.
- Columns: `A Branch | B Region | C ELC Region | D Store | E Store Name | F Company | G House | H Brand | I Type | J VSN | K Full Description | L UPC | M RIN | N CRC | O MCX Style | P Summary | Q Summary Tab | R SOLD | S ON HAND | T Sold + On Hand | U Sell Through % | V Store + Summary`.
- Stacking order and row ranges:

| Branch | 1010 rows | 1010 range | 1031 rows | 1031 range |
|---|---:|---|---:|---|
| AAFES | 20,286 | 2–20287 | 21,971 | 4653–26623 |
| NAVY | 5,653 | 20288–25940 | 5,653 | 26624–32276 |
| CGX | 667 | 25941–26607 | 691 | 2–692 |
| MCX | 4,430 | 26608–31037 | 3,960 | 693–4652 |
| **Total** | 31,036 | | 32,275 | |

  The order changed from AAFES → NAVY → CGX → MCX (1010) to CGX → MCX → AAFES → NAVY (1031). Nothing depends on the order.
- SOLD / ON HAND totals by branch: 1010 AAFES 51,546 / 157,486, NAVY 17,026 / 45,748, CGX 1,168 / 4,811, MCX 6,360 / 30,577. 1031 AAFES 69,292 / 159,488, NAVY 16,997 / 46,666, CGX 1,650 / 4,652, MCX 8,204 / 30,703.
- Summary Tab values: `SETS`, `LAUNCH`, `LTD ED`, `NA, PIVOT ONLY` (1,986 rows in 1031; these feed only the pivots).
- No `#N/A` or blank keys in the data tab. Store is numeric for AAFES/NAVY/MCX and text `CGX-nnn` for CGX.

### 1.2 `SETS`, `LTD ED`, `LAUNCH` (the store × group grids)

All three have the same layout; only the row counts and column groups differ.

| | SETS | LTD ED | LAUNCH |
|---|---|---|---|
| Store rows | 3–273 (271 rows: 264 stores + 2 region `NA` + 3 `blank` + …) | 3–260 (254 stores + blanks) | 3–267 (260 stores + 4 `blank`) |
| Column groups (incl. `SUMMARY`) | 28, `E:CJ` | 16, `E:AY` | 64, `E:GN` |
| Row-total helper | `CK` = `SUM(E:CJ)` | `BA` = `SUM(E:AZ)` | `GO` = `SUM(E:GN)` |
| RBM subtotals | 276 label, 277–283, GT 284 | 263, 264–270, GT 271 | 270, 271–277, GT 278 |
| Branch subtotals | 286 label, 287–290, GT 291 | 273, 274–277, GT 278 | 280, 281–284, GT 285 |
| Check rows | 294 / 295 / 296 | 281 / 282 / 283 | 288 / 289 / 290 |
| LAST REPORT block | date `B298`; 299–314 | date `C285`; 286–301 | date `B292`; 293–308 |
| TW vs LW | 315 / 316 / 317 | 302 / 303 / 304 | 309 / 310 / 311 |
| Per-branch deltas | 320–323 | 307–310 | 314–317 |
| Frozen at | B3 (x=1, y=2) | same | same |
| Autofilter | `A2:CK273` | `A2:AZ271` | `A2:GO267` |

**Header rows.** Row 1 holds the group name in the middle (On Hand) column of each group (`SETS!F1` "3B Sets M", `I1`, `L1`, …, `CI1` "SUMMARY"); bold, centered, medium left border on the Sold column. Row 2: `REGION | Branch | Store | Store Name` in A–D, then `Sold | On Hand | %` per group; row height 30; this is the autofilter row.

**Store rows (A–D).** Hard-typed values, no formulas. `C` (Store) is formatted as text (`@`), e.g. `'1011902'`. Regions in A: CENTRAL, EAST, SOUTH, WEST, EUROPE, PAC, ECOM, `NA` (SETS rows 141–142: 1463565 JO MSAB RED TAIL TS, 1032819 PR SANTIAGO RETAIL), and `blank` filler rows (SETS 271–273). ECOM rows: `CGX-902 CGX Online Exchange`, `781 NAVY WEB` (SETS rows 100–101). The store list is identical in 1010 and 1031, but **differs between tabs**: SETS has 11 stores LTD ED lacks (1010835, 1011222, 1031188, 1032819, 1363536, 1463116, 1463565, 150, 1761059, 1761202, 18101); LAUNCH lacks 5 of them and has 1064101, which SETS lacks.

**Store-row formulas (answers 18c).** For a group whose header sits in column X (row 1), with Sold in X−1 and % in X+1:

```
Sold     (X-1)r : =SUMIFS(data!$R:$R, data!$D:$D, $Cr, data!$P:$P, X$1)
On Hand  (X)r   : =SUMIFS(data!$S:$S, data!$D:$D, $Cr, data!$P:$P, X$1)
%        (X+1)r : =IFERROR((X-1)r/((X-1)r+Xr),0)
```

e.g. `SETS!E3 =SUMIFS(data!$R:$R,data!$D:$D,$C3,data!$P:$P,F$1)`, `SETS!F3 =SUMIFS(data!$S:$S,data!$D:$D,$C3,data!$P:$P,F$1)`, `SETS!G3 =IFERROR(E3/(E3+F3),0)`. Same pattern on all three tabs (6,233 + 6,233 cells on SETS; 4,128 ×2 on LTD ED; 16,960 ×2 on LAUNCH). Matching is SUMIFS-style: case-insensitive, and text `'1011902'` matches numeric 1011902. The filter is on **Summary only**, not Summary Tab (see 5.4).

**"Total" groups (SETS only).** Five groups add two sibling groups instead of SUMIFS: `3B Sets Total` (K/L = E+H / F+I), `COTY SETS - TOTAL` (W/X = Q+T / R+U), `Kylie Sets Total` (AO/AP = AI+AL / AJ+AM), `Parlux Sets Total` (BJ/BK = BD+BG / BE+BH), `Shi Fragrance Sets Total` (BY/BZ = BS+BV / BT+BW). Note `Kylie Sets Total` = Kylie Cosmetics + Kylie Fragrance, *excluding* Kylie Special Price Sets.

**`SUMMARY` group** (`SETS!CH:CJ`, last group on each tab) is a SUMIFS on the literal Summary "SUMMARY" → always 0. Placeholder.

**Row-total helper** `SETS!CK3 =SUM(E3:CJ3)` (outline level 1 on CH:CI). It sums Sold, On Hand, %, and the Total groups together, so it is meaningful only as "non-zero = keep this store row" for cleanup.

**Subtotals.**
- RBM: `SETS!E277 =SUMIF($A$2:$A$273,$A277,E$2:E$273)` for CENTRAL…ECOM (rows 277–283); GT `E284 =SUM(E277:E283)`. Stores with region `NA` or `blank` are not in any RBM row (they are in the branch rows). In 1031 RBM GT = Branch GT in every column.
- Branch: `SETS!E287 =SUMIF($B$2:$B$273,$A287,E$2:E$273)` for AAFES, NAVY, MCX, CGX; GT `E291 =SUM(E287:E290)`.
- % columns use the same `IFERROR(S/(S+OH),0)` on subtotal rows (`G277`, `G284`, `G291`).

**Check rows.**
- `SETS!E294 =SUMIF(data!$P:$P,SETS!F1,data!$R:$R)` (Sold) and `F294 =SUMIF(data!$P:$P,SETS!F1,data!$S:$S)` (On Hand) — "from Item Sales for Check" (on SETS only for the 23 SUMIFS groups, not the Total groups).
- `E295 =E294=E291` VALIDATE; `E296 =E291-E294` variance.
- 1031 failures: only `SETS!AU295:AV295` (LUXE Brands Sets), variance −6 sold / −6 on hand (1010: −5 / −7). Cause: data rows for stores **CGX-101 and CGX-222**, which are not in the SETS store list. LTD ED and LAUNCH: no failures.

**LAST REPORT and week-over-week.**
- Rows 299–314 (SETS) hold the previous report's subtotal rows pasted as values (blue font = indexed color), with the date typed in `B298` (`2026-10-10`, format `d-mmm`). In 1010 that date was `2026-09-24`.
- `E315 =E291-E314` TW vs LW; `E316 =IFERROR(E315/E314,0)`; `E317 =SUM(E315:F315)` (Sold+OH change; only on Sold columns).
- `E320:E323 =E287-E310` … `=E290-E313`: per-branch deltas (labels `aafes/navy/mcx/cgx` in D).
- `LTD ED!D308:F308` (the `navy` delta row) has a yellow fill `FFFFFF00`: Jennifer flagged NAVY deltas of 0 there.

**Formatting that carries meaning.** Numbers `#,##0`, % columns `0%`. GT rows bold. RBM band label and RBM GT fill `FFCCFFCC` (green); Branch band label and GT fill theme 3 +0.9 (light blue). Pasted LAST REPORT values in blue font. Medium left border marks the start of each group. No conditional formatting: zero rows and empty groups are hidden by hand (cleanup step) rather than by rule.

### 1.3 `Clinique Sets` and `Estee Lauder Sets` (per-item drilldowns)

Different layout from the grids: one 2-column group (Sold | On Hand) **per item**, keyed by **UPC**, not by Summary.

- Row 1: `A1` title ("Clinique Gift Set Sell Through as of "), `D1` as-of date (typed, `mm-dd-yy`), `E1` "Total Sets - Summary", then the item VSN per group (`J1` VGKBY6 …). Row 2: `A2` "Weeks to Sell Through by Christmas", `D2 =IF((46381-D1)/7>0,(46381-D1)/7,"na")` (46381 = 2026-12-25), item description per group. Row 3: `A3` "Days to Sell Through by Christmas", `D3 =IF((46381-D1-1)>0,46381-D1-1,"na")`, UPC per group (`J3` 192333320600). Row 4: headers `REGION | Branch | Store | Store Name | Sold | On Hand | Sell Through % | # of Sets Remaining | # of Sets to Sell per wk`, then `Sold | On Hand` per item. Item groups have fill `FFCCFFFF`, center-across-selection headers.
- Store rows 5–138 (Clinique, 134 stores) / 5–139 (EL, 135 stores): `J5 =SUMIFS(data!$R:$R,data!$D:$D,$C5,data!$L:$L,J$3)`, `K5 =SUMIFS(data!$S:$S,data!$D:$D,$C5,data!$L:$L,J$3)`; `E5 =SUMIF($J$4:$CO$4,"sold",$J5:$CO5)`, `F5 =SUMIF($J$4:$CO$4,"on hand",$J5:$CO5)`, `G5 =IFERROR(E5/(E5+F5),0)`, `H5 =F5`, `I5 =IFERROR(H5/$D$2,"na")` (EL uses `$J…$BG`).
- GT row 139/140: `J139 =SUM(J5:J138)` per item column only (no GT for E–I); row 140/141 = item sell-through.
- Rows 145–146 "Last Report" + date + "GRAND TOTALS" label, **empty** (EL's date is `2026-05-23`, i.e. unused since spring).
- Items: Clinique 42 UPCs (`J:CO`), EL 19 UPCs (`J:BG`). Every `CLINIQUE SETS` / `ESTEE LAUDER SETS` UPC in the data tab has a column.
- Totals fall short of the SETS tab because the store lists are shorter: Clinique 13,280 sold vs 13,340 in `SETS!N291`; EL 8,767 vs 8,785 in `SETS!AC291`. No check row catches this.
- **`D1` is still `2026-10-10` in the 1031 file** on both sheets, so "weeks/days to Christmas" are 3 weeks off.

### 1.4 `Pivot_store`, `Pivot_store_item`

- `Pivot_store!A3:E1973`: rows Company › Store › Store Name; values `Units Sold` (sum SOLD, `#,##0`), `Units On Hand` (sum ON HAND), `Sell Through` = calculated field `STcalc = IFERROR(SOLD/'Sold + On Hand',0)` (`0%`). Outline layout. Title `A1` "Fall 2026 Sell Through by Company / Store". 8 slicers on the sheet.
- `Pivot_store_item!A3:G28465`: rows Company › Store › Store Name › Full Description › UPC, same 3 values, 8 slicers.
- Both use the one cache: source `data!A1:V28440` (fixed address, not a Table), 28,440 records, refreshed 2026-10-01 17:51, no refresh-on-open. The cache is byte-identical in the 1010 and 1031 files: **neither report's pivots were refreshed**. Grand totals 59,375 sold / 220,639 on hand in both.
- These are the only place the `NA, PIVOT ONLY` items (Olaplex, CL MS Cleanser, EL Other, Peace Out, Dior Sets, … 1,986 rows, ~5,000 units sold in 1031) appear, so those items have been invisible since 10/1.

---

## 2. Output spec for a generator

Inputs: the stacked `data` rows (22 columns above), plus three fixed lists that live only inside the workbook today: the store list per tab, the column-group list per tab, and the Clinique/EL item lists.

### 2.1 `data`
- One row per Branch × Store × UPC, columns A–V exactly as above. T = R+S; U = `IFERROR(R/T,0)`; V = Store & Summary.
- Stack order is irrelevant to formulas; keep CGX → MCX → AAFES → NAVY to match the current file.
- Must be unique on Branch × Store × UPC (1031 violates this: 158 NAVY duplicates).
- Autofilter on row 1.

### 2.2 Grid tabs (SETS / LTD ED / LAUNCH)
- **Rows:** the tab's fixed store list in its current order (sorted alphabetically by REGION, so ECOM sits between EAST and EUROPE and NA between EUROPE and PAC, then by Branch; `blank` filler rows last), A–D = REGION, Branch, Store (text), Store Name. Then the bands, with blank rows exactly as in the table in 1.2: SUBTOTALS BY RBM (CENTRAL, EAST, SOUTH, WEST, EUROPE, PAC, ECOM, GRAND TOTALS), SUBTOTALS BY BRANCH (AAFES, NAVY, MCX, CGX, GRAND TOTALS), check rows, LAST REPORT block, TW vs LW rows, per-branch delta rows.
- **Columns:** one 3-column group per header, in the current order (lists in 2.4). Header text goes in the middle column of row 1; `Sold | On Hand | %` in row 2.
- **Cell values:** Sold = Σ data.SOLD where data.Store = row store and data.Summary = header (case-insensitive); On Hand likewise from ON HAND; % = Sold/(Sold+On Hand), 0 when the denominator is 0. Total groups = sum of the two named sibling groups.
- **Subtotals:** by column A (REGION) and by column B (Branch) over the store rows. GT = sum of the subtotal rows.
- **Check:** Σ data over the header across all stores; VALIDATE = (Branch GT == check). A generator should instead check against the data tab by Summary Tab (see 5.4) and list unmatched Summary values and unmatched stores.
- **LAST REPORT:** the previous report's 13 subtotal rows for the **same tab and same header name** (match by header, not position), plus its date.
- **Distribution cleanup** (manual today): drop the CK/BA/GO helper column, drop groups whose GT Sold+On Hand = 0, drop store rows whose row total = 0. Keep autofilter on row 2 and the freeze at B3.

### 2.3 Clinique Sets / Estee Lauder Sets
- One 2-column group per item (VSN / description / UPC in rows 1–3), store rows keyed on data.Store × data.UPC, row totals E/F, % G, H = On Hand, I = H / weeks-to-Christmas. As-of date in D1 must be the report's week-ending date; Christmas = 2026-12-25.

### 2.4 Column-group lists (1031, unchanged from 1010)

- **SETS (28):** 3B Sets M, 3B Sets W, *3B Sets Total*, Clinique Sets, Coty Sets M, Coty Sets W, *COTY SETS - TOTAL*, Coty Special Price Sets, Estee Lauder Sets, Farmacy Sets, Kylie Cosmetics Sets, Kylie Fragrance Sets, *Kylie Sets Total*, Kylie Special Price Sets, LUXE Brands Sets, Moroccanoil Sets, Olaplex Sets, Parlux Sets M, Parlux Sets W, *Parlux Sets Total*, philosophy sets, philosophy special price sets, Shiseido Fragrance Sets M, Shiseido Fragrance Sets W, *Shi Fragrance Sets Total*, Shiseido Sets, Sol de Janeiro Sets, SUMMARY. (*italic* = sum of siblings.)
- **LTD ED (16):** CLINIQUE LTD ED, EL LTD ED, ELLIS BROOKLYN LTD ED, MARC JACOBS DAISY MURAKAMI, MARC JACOBS DAISY VIOLET, NEST AUTUMN PLUM, NEST BIRCHWOOD PINE, NEST BLUE CYPRESS & SNOW, NEST HOLIDAY, NEST HOLIDAY DECORATIVE, NEST PUMPKIN CHAI, NEST WINTER CHAI, PHILOSOPHY LTD ED, SDJ GLOWMOTIONS, SDJ LE LEITE, SUMMARY.
- **LAUNCH (64):** AG CLOUD AURORA, BBY GODDESS AMBER VANILLA, BBY MU BRIT SHINE L/S, BBY MU BW PERF CONCEALER, BBY MU BW PERF FOUNDATION, BBY MU EYE QUAD, BBY MU OTHER, BBY MU OUTDOOR BLUSH, BBY MU SETTING PDR, CHLOE LE NECTAR, CK ETM SUEDE ESSENCE, CK ETW SUEDE ESSENCE, CK EUPHORIA ELIXIR, CK MISTS, CL AS CLINICAL, CL BAR SOAP, CL CHUBBY STICK SHADOW TINT, CL DAILY CALM LIP + CHEEK, CL DAILY CALM MU, CL DAILY CALM SKIN, CL EVEN BETTER VIT CNCLR STICK, CL EYES, CL MS INTENSE HYD RICH CREAM, CLOUDAR, EL GLIMMER EDP, EL PURE COLOR MELT, EL RE-NUTRIVE SERUM FDN, EL THE ESSENTIAL ES STICK, ELLIS BROOKLYN MISTS, ELLIS BROOKLYN QUEENS CARAMEL, ESCADA YUM ME MISTS, GUCCI FLORA GO INTENSE, GUCCI GUILTY PH INTENSE, GUERLAIN, HB BOSS BOTTLED BEYOND INTENSE, HERMES TRAVEL SIZES, K-Beauty BRAYE, K-Beauty COSNORI, K-Beauty COSRX, K-Beauty DR. MELAXIN, K-Beauty HANSKIN, K-Beauty NUMBUZIN, K-Beauty ODD TYPE, K-Beauty SUNGBOON EDITOR, K-Beauty UNLEASHIA, KYLIE LIP BUTTER, KYLIE MATTE LIP KIT, KYLIE PRECISION POUT LIP LINER, KYLIE SKIN TINT, MARC JACOBS DAISY MISTS, MARC JACOBS JUST PERFECT, MOROCCANOIL L'ORIGINALE, MOROCCANOIL SETS, NEST CARDAMOM LATTE, PHI FRESH CREAM WARM CASHMERE, PHILOSOPHY SCENT-SATIONAL S/G, SDJ BODY BADALADA, SDJ CHEIROSA 39, SDJ INTENSE MISTS, SDJ MEN'S MISTS, SHISEIDO BNF WS CREAM, SHISEIDO VPN SCULPTDEFINE, VERB, SUMMARY.

Group headers are matched case-insensitively to data `Summary` values (e.g. header "Clinique Sets" ↔ Summary `CLINIQUE SETS`). A generator should derive the group list from the Items `Summary` + `Summary Tab` columns instead of a hand-kept header row.

### 2.5 Pivots
Two outline pivots over the whole `data` tab (must be a Table or dynamic range): Company › Store › Store Name (› Full Description › UPC), values Sum SOLD, Sum ON HAND, sell-through = SOLD / Sold+On Hand; slicers on Branch, Region, Store Name, Company, House, Summary, Full Description, UPC. Refresh on every build.

---

## 3. Diff 1010 → 1031

- **Sheets:** same 8 sheets, same order. Nothing added or removed.
- **Column groups:** identical on all three grids (same names, same order, same columns). Store lists identical.
- **Used range:** SETS grew from `A1:CK333` to `A1:GN333` (the mis-pasted LAUNCH-width LAST REPORT block, `SETS!CL300:GN314`).
- **LAST REPORT dates:** SETS `B298` 9/24 → 10/10; LAUNCH `B292` → 10/10; LTD ED `C285` → 10/10. Clinique/EL `D1` unchanged at 10/10.
- **Pivots:** unchanged (stale in both).
- **data tab rows per Branch:** see 1.1. Row-level (Branch × Store × UPC key):

| Branch | Only in 1010 | Only in 1031 | Common | Common with identical SOLD & OH | Common with SOLD down |
|---|---:|---:|---:|---:|---:|
| AAFES | 8 | 1,693 (98 stores, 17 new UPCs, 1,028 units) | 20,278 | 12,333 | 29 |
| NAVY | 167 (all 3B Sets M/W) | 9 (SDJ) + 158 duplicates | 5,486 | **5,486 (all)** | 0 |
| MCX | 492 (430 were 0/0 rows) | 22 | 3,938 | 2,477 | 12 |
| CGX | 0 | 24 | 667 | 461 | 0 |

  - MCX: the 1010 file still had 580 rows with SOLD = 0 and ON HAND = 0; the 1031 file has none, so the MCX count dropped for a benign reason (the 0/0 cleanup was applied this time).
  - AAFES: 1031 has 120 rows with 0/0 (cleanup not applied to AAFES this time) and 18 rows with negative SOLD (1010: 5).
  - **Summary relabel:** `K-Beauty BRAYE` → `K-Beauty - BRAYE` on 468 rows across AAFES (324), NAVY (90), MCX (54). Nothing else was relabelled, and no Summary Tab changed.
- **Correct week-over-week, same tab and same header (grid GTs):** total Sold SETS 31,234 → 42,707, LTD ED 5,478 → 6,843, LAUNCH 35,806 → 41,758. Groups where sold went down: 3B Sets M 1,485 → 1,428, 3B Sets W 1,333 → 1,087 (NAVY 547 → 0), K-Beauty BRAYE 503 → 0, BBY MU OTHER MCX 7 → 6. Kylie Special Price Sets went **up** 692 → 873.

### 3.1 Kylie Special Price Sets (open question 18b)

Data rows with Summary `KYLIE SPECIAL PRICE SETS` (all Type `Z_2SET-SPECIAL PRICE`):

| | 1010 rows | 1010 sold / OH | 1031 rows | 1031 sold / OH |
|---|---:|---:|---:|---:|
| AAFES | 230 | 396 / 1,726 | 235 | 577 / 1,603 |
| NAVY | 31 | 296 / 129 | 31 | 296 / 129 |
| MCX | 0 | — | 0 | — |
| CGX | 0 | — | 0 | — |

Six items, all Kylie Cosmic duos/sets (UPCs 4064941175056, …184836, …185628, …185666, …190677, …195207; CRCs 4987864, 5081814–5081818). AAFES gained 5 store rows and every item's sales rose. The grid matches the data exactly (`SETS!AR287:AS291`, VALIDATE TRUE). **So nothing is missing: no missing stores, no missing items, no key mismatch.** The 1,666 / 1,272 / 241 / 153 figures are the 1010 LAUNCH tab's column AR, pasted into SETS by mistake. The 1031 SETS TW vs LW rows 315–323 are wrong for **every** SETS group, not just Kylie; for example 3B Sets M shows +755 when the real change is −57.

Two things that are real but separate from the false alarm:
- NAVY's 296 is unchanged because the NAVY data is stale (finding 3).
- MCX has no Kylie Special Price Sets rows in either week, while MCX does carry other Kylie items (Skin Tint, Lip Butter, …). Either MCX doesn't carry the Cosmic sets, or the MCX key (UPC / MCX Style, all `TBC` for these items) fails to match. Not answerable from the report.

---

## 4. Questions

Questions this note answered or raised are tracked in `../open-questions.md` (Q11, Q16, Q17, Q18b, Q18c, Q22, Q26, Q28–Q31, Q33, Q59, Q61, Q64), with the evidence. They are not repeated here.

## 5. Fragility points

1. **Positional copy of LAST REPORT.** Previous values are pasted as a block by position, from whatever tab the old file opens on. Caught nothing this week and created a false alarm. If the column groups ever differ between weeks, even the right tab would be misaligned. A generator should match by tab + header name.
2. **Silent loss on Summary renames.** Grids and check rows both key on the header text, so a renamed Summary (`K-Beauty - BRAYE`) drops out of the grid while VALIDATE stays TRUE. 589 units are missing from LAUNCH in 1031 with no warning.
3. **Silent loss on stores not in the fixed list.** Only the SETS check catches it (LUXE −6 for CGX-101/CGX-222). LTD ED and LAUNCH would catch it too, but the Clinique/EL drilldowns have no check row and are already short by 60 and 18 units.
4. **Grids filter on Summary, not Summary Tab.** `MOROCCANOIL SETS` rows with Summary Tab `LAUNCH` (22 rows) and `SETS` (132 rows) are all counted in **both** `SETS!AX:AZ` (Moroccanoil Sets) and `LAUNCH` MOROCCANOIL SETS (`FF`): 2,971 on hand appears on both tabs. 83 more rows have Summary Tab `NA, PIVOT ONLY` but are still pulled into both grids by name.
5. **Stale pivots on a fixed range** (finding 4). Users who use the slicers see 10/1 numbers.
6. **Manual calculation mode.** Values are only as fresh as the last F9. In manual mode, a pasted `data` tab doesn't update the grids until recalculated. Best guess (40%) the same app-wide manual mode is what left `Result_NAVY` stale in the NAVY combine.
7. **Duplicates aren't checked.** 158 duplicate NAVY store × UPC rows passed through; SUMIFS adds them without complaint.
8. **Stale typed dates.** Clinique/EL `D1` drives the "weeks to Christmas" math and was not updated.
9. **Cleanup steps are applied unevenly**: 0/0 rows removed for MCX but left for AAFES (120 rows) this week.
10. **Hard-coded ranges.** Subtotal SUMIFs stop at row 273/260/267; checks use whole columns. Adding a store below the `blank` rows puts it outside the subtotals. The `CK` helper range `E:CJ` must be extended by hand when groups are added.
11. **Store keys are text in the grid (`@` format) and numbers in the data tab.** SUMIFS hides this, but a strict join (pandas, Power Query) would not match without normalising, and leading zeros would break it.
