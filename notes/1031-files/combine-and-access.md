# Combine files and the MCX Access DB (snapshot 10/31)

Source: local copies in `data/snapshot-1031/combine/` (4 workbooks) and `data/snapshot-1031/access/` (`2026_MPM Sales_Beauty_Fragrance_MCX.accdb`). The structure dumps are in `data/snapshot-1031/_structure/combine.md` and `access-mcx.md`. The numbers below come from cached cell values, read with openpyxl, and from read-only DAO queries on the Access copy. Cross-checks against `raw/` and `report/` are marked as such. Scripts: `scratchpad/agentA/*.py` (session scratch, not kept in the repo).

**Most important findings**

1. **NAVY in the 10/31 report is stale.** `Result_NAVY!Y:AB` (and so the NAVY block of the report's `data` tab, which matches it row for row) holds 167 rows of 10/24 data (rows 2–168) on top of 5,486 rows copied unchanged from the **10/10** report (rows 169–5654). This also creates 158 duplicate RIN × store keys. Report NAVY SOLD = 16,997. The 10/24 NEX export gives **22,660**, and the 10/10 report gave 17,026, so YTD NAVY sales *went down* by 29 units over three weeks. This fits the "navy delta ≈ 0 / negative" row she highlighted on SETS [v3 0:23].
2. **The MCX SOLD figure includes January 2026 sales.** `Date Select Table AAFES` has all 43 weeks selected, starting 01/04/2026. The fiscal year starts in February ("FEB FORWARD" note in `MCX Sales!N1`). January adds 152 units of the 8,204 (1.9%).
3. **The Access promo list is the same list as the Items tab:** 639 GTINs = 639 Items UPCs, and Summary = Promo Liability Description for all 639 rows. But **178 of the 639 GTINs have no `Master Items Table AAFES` record**, so the INNER JOIN can never return sales for them. 52 of these have MCX on-hand stock (812 units). They show SOLD = 0, whatever was actually sold. All 6 Kylie Special Price Sets GTINs are among the 178.
4. **Each Result sheet has stale formula rows below the real data.** CGX has 450 of them, MCX 486 and NAVY 3,141. They are left over from a previous week's longer key list and evaluate to `#N/A`. Jennifer pastes only the keyed rows into the report (691 + 3,960 + 21,971 + 5,653 = 32,275 = the report's `data` rows), so nothing is double-counted today. The danger is that the "real" range has to be judged by eye every week.
5. **The four Items tabs are forks of one list, and so are the four Stores tabs.** They hold the same 639 UPCs, but AAFES has 1 CRC and NAVY 16 RINs filled in that the other copies still show as TBC. Each Stores tab has its own retailer's new stores added (279 rows are common to all four).

---

## 1. Per-retailer combine files

Every workbook has the same front half: `Items`, `Stores`, then raw tab(s), then `Result_<X>`. Every `Result_*` has the same 22 output columns A:V (Branch … Store + Summary), with helper columns from W onward. **No formula column in any Result sheet contains a hard-coded constant, and every column follows exactly one formula pattern.** So there are no manual overrides hidden in the formula cells. The overrides happen upstream, in the raw tabs (zeroed negatives, deleted rows) and in the pasted key/value blocks.

### Shared: `Items` (all four files)
- Row 1: title "Fall 2026 Allocation Sheet Launches, Li…". Row 2: `A2 Last Review`, `B2 2026-09-22`. Header in **row 4**, data in **rows 5–643 (639 items)**. AAFES `R2` holds a stray `46381` (Excel date 2026-12-25?). Dimensions run past row 643 (AAFES to 860, CGX to 1948), but those rows are empty (formatting only).
- Columns: A Company, B House, C Brand, D Type, E VSN, F Full Description, **G UPC**, **H RIN**, **I CRC**, J MCX Style, **K Summary**, **L Summary Tab**, M Match (always 1), N UPC Values (=G, as a value), O Comments, P season, Q "F26"/"S26" (header reads F26 in AAFES, S26 in the others), R "on file (for data lookups)" (always `yes`). Values only, no formulas.
- Content: Type = LAUNCH 414, SET 179, LTD ED 30, Z_2SET-SPECIAL PRICE 16. Summary Tab = LAUNCH 375, SETS 190, LTD ED 44, **"NA, PIVOT ONLY" 30**. There are 113 distinct Summary values. 636 rows are Fall 2026 and 3 are Spring 2026.
- Key coverage: UPC is unique and complete (639). RIN is TBC on 157 rows (141 in the NAVY copy), CRC on 54 (AAFES) or 55 (others), and MCX Style on 631 (the column is effectively unused).

### Shared: `Stores`
- A Branch, **B Store (text key)**, C Store Name, D REGION, E REGION (ELC), F MATCH, G Old Match, H Comment, I MAC Door. CGX, MCX and NAVY also carry two side blocks: N:T (RBM ELC group roster) and V:Z (an older store list). AAFES has only A:I.
- Lookups use `MATCH(TEXT($D#,"#"),Stores!$B:$B,0)`, so **Stores!B must be text**. Two AAFES stores are stored as numbers in the CGX, MCX and NAVY copies (1424873 BH SARAJEVO EMBASSY, 1721110 HIC-AMER SAMOA). Those two could never match there. It doesn't matter today, because only the AAFES file looks up AAFES stores.
- ECOM rows in Stores: AAFES 1013107, 1013112, 1013113, 1013114 (all Region ECOM); NAVY 781 NAVY WEB (ECOM); CGX-902 online (ECOM); CGX-992 "Ecommerce Distribution Cente#992" (only in the CGX copy). No MCX 60001/70001 rows and no Navy 98xx/99xx rows.

### AAFES (`F26 Combine File - AAFES.xlsx`)

| Sheet | Role |
|---|---|
| `AAFES Data` | 1010data export filtered to the Items CRCs, ECOM rows deleted, negative OH set to 0. A:N = export columns (G FAC 7-digit store, J CRC Child, L UPC, M Units, N EoP Store On Hand Units). **S:T** = the deduped FAC × CRC key list (21,971 rows), values. Data rows 2–22,359. |
| `Result_AAFES` | Rows 2–21,972 (21,971), one per FAC × CRC. |

`Result_AAFES` formulas (every row 2–21,972):

| Col | Formula | Notes |
|---|---|---|
| Y, Z | values | FAC, CRC, pasted from `AAFES Data!S:T` (identical list) |
| AA | `=SUMIFS('AAFES Data'!M:M,'AAFES Data'!$G:$G,$Y#,'AAFES Data'!$J:$J,$Z#)` | Units, YTD |
| AB | `=SUMIFS('AAFES Data'!N:N,'AAFES Data'!$G:$G,$Y#,'AAFES Data'!$J:$J,$Z#)` | EoP on-hand |
| D | `=Y#` | store |
| N | `=Z#` | CRC (join key) |
| A, B, C, E | `=INDEX(Stores!{A,D,E,C}:…,MATCH(TEXT($D#,"#"),Stores!$B:$B,0))` | Branch, Region, ELC Region, Store Name |
| F–M, O–Q | `=INDEX(Items!{A..H,J,K,L}:…,MATCH($N#,Items!$I:$I,0))` | all item attributes by **CRC** (L UPC = the Items "primary" UPC, not the raw UPC) |
| R / S | `=AA#` / `=AB#` | SOLD / ON HAND |
| T, U, V | `=R#+S#`, `=IFERROR(R#/T#,0)`, `=D#&P#` | common to all four files |

Checks (cached values): SOLD 69,292, ON HAND 159,488. The SUMIFS correctly merges multiple UPCs per CRC: 376 FAC × CRC pairs have 2 export rows, and 16 CRCs carry more than one UPC. 18 rows have negative SOLD (sum −20; 5 rows with negative sell-through). There are no negative OH rows. **120 rows with SOLD = 0 and OH = 0 are kept** (CGX drops these). 120 stores, no ECOM region rows, no `#N/A`. Cross-check against `raw/AAFES 2026-1031.xlsx`: 22,385 rows match Items CRCs. She deleted 27 rows (units −25, OH −10) at 1013107 ECOMM HQ RETURNS (15), 1013112 (6), 1013114 (3), 1013113 (2) and **1013115 ECOMM FREIGHT RETURN (1), which is not in the Stores tab**. She zeroed 41 negative OH rows (sum −78). No export row with a promo UPC has a CRC missing from Items, so this week nothing was lost to the 54 TBC CRCs.

### CGX (`F26 Combine File - CGX.xlsx`)

| Sheet | Role |
|---|---|
| `CGX Data` | A Store, B SKU, C VSN, D SKU Description, E UPC (text), F Sales Units, G OH Units. 704 rows = `CGX YTD 2026 Working!Sheet1` after zeroing negatives and dropping 0/0 rows (768 → 704). |
| `Result_CGX` | Keyed rows 2–692 (691); formulas run on to row 1,142. |

| Col | Formula / content |
|---|---|
| AE, AF | values: Store, UPC from `CGX Data` after Remove Duplicates (704 → 691; the 13 duplicates are description changes, e.g. store 391 UPC 020714653651 "*ACNE SOL…" vs ".ACNE SOL…") |
| AG / AH | `=SUMIFS('CGX Data'!F:F / G:G,'CGX Data'!$A:$A,$AE#,'CGX Data'!$E:$E,$AF#)` (rows 2–1,142) |
| AI | `=COUNTIFS(AE:AE,AE#,AF:AF,AF#)` dedupe check (rows 2–692, all 1) |
| Y:AB | **values**: a paste of AE:AH (verified identical on all 691 rows) |
| AC | `=COUNTIFS(Y:Y,Y#,Z:Z,Z#)` (rows 2–1,025; 1 on rows 2–692, 0 below) |
| D | `="CGX-"&Y#` (hard-coded prefix) |
| L | `=Z#` (UPC, the join key) |
| F–K, M, N | `=INDEX(Items!…,MATCH($L#,Items!$G:$G,0))` by **UPC** |
| **O, P, Q** | `=INDEX(Items!{J,K,L},MATCH($N#,Items!$I:$I,0))` — **by CRC, not UPC** (see fragility) |
| R / S | `=AA#` / `=AB#`, i.e. they read the **pasted values**, not the AG:AH formulas |

Checks: SOLD 1,650, OH 4,652. No negatives and no 0/0 rows. 21 rows are CGX-902 online (Region ECOM) and are kept. 11 stores. **Rows 693–1,142 (450 rows) are stale:** formulas with blank keys, giving `#N/A` and `D = "CGX-"`.

### MCX (`F26 Combine File - MCX.xlsx`)

| Sheet | Role |
|---|---|
| `1031` | Power Query "From Folder" output (queries `Query - 1031`, Transform File, Parameter1/2…): 92,140 rows from 24 vendor files, including each file's preamble rows ("Parameters selected are as below:", "Start Date: Oct 25, 2026"…). 35 columns, Site is text (`01100`), Style is 14-digit text (`00`+UPC or `0`+EAN). |
| `MCX OH` | Same 35 columns. 3,783 rows = `1031` filtered to promo UPCs, sites ≠ 60001/70001, and **OH ≠ 0** (523 zero rows and 1 negative row dropped). Verified exact. 16 vendor files contribute. |
| `old MCX OH` | 3,876 rows from the 05/02 week in an older 28-column layout. Not referenced by any formula. |
| `MCX Sales` | Paste of the Access query output: 2,095 rows = query rows; units 8,204 = query total (A GTIN text, B Fac Number numeric, J Units TY). `N1` "FEB FORWARD", `P1` 1. |
| `Result_MCX` | Keyed rows 2–3,961 (3,960); formulas run on to row 4,447. |

| Col | Formula / content |
|---|---|
| AE, AF | values: UPC, Site as **numbers** (leading zeros gone): GTIN+Fac from Sales plus Style+Site from OH, deduped (1,918 removed, matching the 1,918 keys present in both sources) |
| AG | `=COUNTIFS(AE:AE,AE#,AF:AF,AF#)` (rows 2–4,447) |
| Y, Z | values: UPC as **text** with leading zero (12 or 13 digits), Site as a number. The same keys as AE:AF, re-typed |
| X | `=COUNTIFS(L:L,L#,D:D,D#)` (rows 2–4,000 only; 486 on rows 3,962–4,000) |
| AA | `=SUMIFS('MCX OH'!B:B,'MCX OH'!P:P,Z#,'MCX OH'!R:R,Y#)`: on-hand by Site × Style |
| AB | `=SUMIFS('MCX Sales'!J:J,'MCX Sales'!A:A,Y#,'MCX Sales'!B:B,Z#)`: YTD units by GTIN × Fac |
| D / L | `=Z#` / `=Y#` |
| F–Q | `=INDEX(Items!…,MATCH($L#,Items!$G:$G,0))`: all attributes by **UPC** (O, P and Q too, unlike CGX and NAVY) |
| R / S | `=AB#` / `=AA#` (note: the order is reversed against AAFES and CGX) |

The joins work only because **SUMIFS coerces number-like text**. `Y` "3346130012726" matches Style "03346130012726", and Z 1100 matches Site "01100". An exact-string join gives 2,127 wrong rows. A coerced recompute reproduces AA and AB on all 3,960 rows. Checks: SOLD 8,204, OH 30,703, 15 stores, no negatives, no 0/0 rows. 1,865 keys have OH only, 177 sales only, 1,918 both. Every OH and Sales key appears in the Result (the union is complete). **Rows 3,962–4,447 (486) are stale `#N/A` rows.**

### NAVY (`F26 Combine File - NAVY.xlsx`)

| Sheet | Role |
|---|---|
| `NAVY Data` | A:K = the SPS "Promo Sell Through" export filtered to Items RINs, with the DC rows deleted (B ProductID = RIN, E UPC, F StoreNumber, J TY WTD UNITS OH, K TY YTD UNITS SLS). Rows 2–5,820 (5,819). P:Q = keys, **R/S = `=SUMIFS(J:J / K:K,$B:$B,$P#,$F:$F,$Q#)`** (5,819 rows; an identity sum, since there are no duplicate keys). 35 negative OH rows and 8 negative sales rows **are not zeroed**. |
| `Result_NAVY` | Y:AB values on rows 2–5,654 (5,653); formulas run on to row 8,795. |

| Col | Formula / content |
|---|---|
| Y:AB | **values** (ProductID, StoreNumber, OH, YTD sales), meant to be a paste of `NAVY Data!P:S` |
| D | `=(Z#)*1` (store as a number) |
| M | `=Y#` (RIN, the join key) |
| F–L, N | `=INDEX(Items!…,MATCH($M#,Items!$H:$H,0))` by **RIN** |
| **O, P, Q** | `=INDEX(Items!{J,K,L},MATCH($N#,Items!$I:$I,0))`: **by CRC** |
| R / S | `=AB#` / `=AA#` |
| W | header literal `1`, column empty |

**Stale data (cross-checked against `raw/NEX 2026-1024.xlsx` and both reports):** `NAVY Data` equals the 10/24 NEX export exactly (5,819 of 5,819 keys; DC rows removed). `Result_NAVY!Y:AB` does **not** equal it:
- rows 2–168 (167 rows) = 10/24 values;
- rows 169–5,654 (5,486 rows) = identical, row for row, to the NAVY block of **`Promo Sell Through by Store 2026-1010.xlsx`**;
- 158 RIN × store keys appear twice (e.g. RIN 19113508 store 437 on row 2 *and* row 5,497);
- 326 promo RIN × store pairs with activity in `NAVY Data` (1,033 sold, 3,923 OH) are missing.

Best guess (75%): this week she pasted only a 167-row block (perhaps the new RINs) over the top of last period's Y:AB, instead of replacing the whole block. Report NAVY SOLD 16,997 / OH 46,666, against 22,660 / 45,408 from `NAVY Data`. **Rows 5,655–8,795 (3,141) are stale `#N/A` rows.**

---

## 2. Side by side

| | AAFES | CGX | MCX | NAVY |
|---|---|---|---|---|
| Item key | CRC (`N=Z`) | UPC (`L=Z`) | UPC (`L=Y`, text) | RIN (`M=Y`) |
| Key used for O:Q (MCX Style, Summary, Summary Tab) | CRC | **CRC** | UPC | **CRC** |
| Store key | `D=Y` (FAC) | `D="CGX-"&Y` | `D=Z` | `D=(Z)*1` |
| SOLD / OH from | live SUMIFS (AA/AB) | **pasted values** Y:AB | live SUMIFS (AB/AA) | **pasted values** Y:AB |
| R ← / S ← | AA / AB | AA / AB | AB / AA | AB / AA |
| Raw sources | 1 tab | 1 tab | 2 tabs + PQ tab | 1 tab with SUMIFS helper |
| Dedupe | S:T key list | Remove Duplicates AE:AF | Remove Duplicates AE:AF | (none needed; keys already unique) |
| Negative OH | zeroed in raw tab | zeroed in Sheet1 upstream | rows dropped (OH ≠ 0 filter) | **left in raw tab** |
| 0/0 rows | kept (120) | dropped | dropped (OH-only filter + sales ≠ 0 in query) | kept (2) |
| Non-store rows | ECOM returns centers deleted | CGX-902 online kept (ECOM) | 60001/70001 dropped | DCs 98xx/99xx deleted; 781 NAVY WEB kept (ECOM, 332 rows) |
| Stale tail rows | 0 | 450 | 486 | 3,141 |

**Common (spec-worthy):** the A:V output schema; Stores enrichment by `TEXT(store)`; Items enrichment by `INDEX/MATCH` on the retailer key; T/U/V formulas; and "union of store × item keys, then SUMIFS" (explicit in CGX and MCX; in AAFES and NAVY the raw tab already has one row per key). **Retailer-specific:** key column, store-key format, which columns R and S point at, where negatives are handled, and which locations are non-stores.

**Items identical?** Same 639 UPCs in the same order in all four. CGX = MCX exactly. AAFES differs from them on 1 row (UPC 192333309834: CRC 5117604 vs TBC). NAVY differs on 16 rows (RINs filled in, e.g. 840732136901 → 20292025). Summary, Type and Summary Tab are identical everywhere. **Stores identical?** No. 279 A:I rows are common to all four. Only in AAFES: 1446724. Only in CGX: CGX-101, CGX-222, CGX-331, CGX-992. Only in MCX: 18101 (BEAUFORT). Only in NAVY: 149, 434, 57. Each file is a fork with its own branch's additions.

## 3. Access promo list vs Items

- `Current_PromoST_ItemList_Tbl` (GTIN, Factory, Description, Promo Liability Description, Season): 639 rows, all `2026-Fall`. **Exact match with the Items UPCs, 639/639 in both directions, and `Promo Liability Description` = Items `Summary` for every row.** The table's "updated 11/29/2024" date is its design date, not a content date. The contents are current. (Items marks 3 rows Spring 2026; Access says Fall for all.)
- The query: `Promo by Store Brand Item - MCX` = promo list ⋈ `Master Items Table AAFES` (GTIN = **MasterEAN**) ⋈ `Sales table AAFES` (ProductCode = UPC Code) ⋈ Brand/Date/Store select tables (all `Sel = -1`). It sums `Qty Sold Period 1` per GTIN × store, then applies `HAVING Factory Not Like "*ns"/"*deleted"/"other" AND Sum(Qty) <> 0`. Output: 2,095 rows, 8,204 units, $359,496.
- **178 promo GTINs have no Master Items row on MasterEAN.** By factory: Clinique 43, Burberry 42, Estee Lauder 23, Coty 21, Kylie 8, Guerlain 7, Philosophy 7, Verb 6, Parlux 5 and others. Only 1 of them matches on EAN, UPC Code or MCX Style, and only 1 has sales under an alternative code. `Sales table AAFES` has 0 rows without a master record, so sales seem to load only for mastered items (the "MCX Master Data Exceptions" menu button suggests the rest go to an exception list). **52 of the 178 have MCX on-hand (812 units)** and appear in the report as SOLD 0, e.g. Burberry Beyond Wear foundations and concealers, CL Daily Calm, EL Pure Color Melt. Either they really sold nothing, or their sales never loaded. We can't tell from the files.
- 14 GTINs map to 2–9 master UPC Codes (e.g. 819029018183 ×9; 020714577872 → `20714577872` and `207145778721`). The query sums them, which is correct.
- Meaning: Items and the Access list are kept in step today (probably the same paste), so there is effectively one promo list. For MCX sales, though, the Access **master** is a second, hidden filter, and it silently drops 28% of the promo GTINs.

## 4. Questions

Questions this note answered or raised are tracked in `../open-questions.md` (Q3, Q5, Q7, Q8, Q10, Q13, Q14, Q15, Q18, Q18b, Q18d, Q22–Q27, Q32), with the evidence. They are not repeated here.

## 5. New fragility points

1. **Partial paste into a values block (NAVY).** The SOLD/OH of CGX and NAVY come from pasted values, not formulas, so a short paste leaves old data in place with no error. NAVY 10/31 is mostly 10/10 data. The week-over-week check flagged it (navy deltas ≈ 0), but it went out anyway.
2. **Stale formula tails** (CGX 450, MCX 486, NAVY 3,141 rows of `#N/A`). The copy range is picked by eye.
3. **The CRC-keyed O:Q lookups in CGX and NAVY.** Where an item's CRC is TBC, `MATCH("TBC",Items!I:I,0)` returns the *first* TBC row (UPC 192333309834, "CLINIQUE SETS") and silently assigns the wrong Summary / Summary Tab. It hits 0 rows today, but it will bite on the first CGX or NAVY item that AAFES doesn't carry.
4. **The January weeks in the Access date selection**, plus the selection tables being shared global state.
5. **The Access master as a hidden filter:** 178 of 639 promo GTINs can't return MCX sales.
6. **Implicit SUMIFS type coercion** is what makes the MCX joins work (text vs number, 12/13/14-digit GTINs, `01100` vs `1100`). Any change to MATCH, XLOOKUP or Power Query that compares exactly will break it.
7. **The Parlux file in the MCX 1031 folder is the wrong week:** its header says *Start Date Jun 28, 2026 – End Jul 4, 2026* (the other 23 files say Oct 25–31). If Qty on Hand is as of the end date, MCX Parlux on-hand (64 OH rows) is four months old.
8. **Retailer AR flag:** `MCX OH!I` "AR Y/N" = Y on 2,225 of 3,783 promo rows (59%), so MCX treats many "promo" items as auto-replenished.
9. **Policy differences between retailers:** AAFES keeps 0/0 rows and CGX/MCX drop them. NAVY doesn't zero negative OH. NAVY WEB and CGX online are kept as ECOM, while the AAFES ECOM rows (returns centers) are deleted.
10. **The forked Items/Stores tabs** (§2). A key fixed in one file stays TBC in the others.
