# Reference files and allocation sheets: where the promo item list comes from

Source: local snapshot `data/snapshot-1031/` (reference/, allocation/, combine/). Checked with Python (openpyxl, values only) on 2026-11-07. Scripts: agent scratchpad `agentC/` (items2.py, items3.py, alloc.py, cover.py, union.py, dates.py, distro.py, vcs.py). Video citations as in the overview: `[v1 0:25]`.

UPC comparison rule used throughout: digits only, leading zeros stripped (so `03616…` = `3616…`).

---

## TL;DR

- **`0_Items_Stores.xlsx` is a stale Spring-2026 master**, not the live list. Its Items tab holds 1,072 S26/F25 items; only 42 of the 639 current F26 Items UPCs are in it. Its Stores tab is the same store list as the combine files minus 4 CGX stores.
- **The four combine `Items` tabs are copies of one list (639 UPCs, same Summary/Summary Tab), but they have drifted:** NAVY has 16 RINs that the other copies still show as `TBC`, and AAFES has 1 CRC the others lack. The `Stores` tabs differ too.
- **Items is a hand-picked subset of the allocation sheets.** 629 of 639 Items UPCs (98%) are on an allocation sheet's F26 tab. Going the other way, only 619 of 866 promo-typed allocation UPCs (71%) are on Items, and 629 of 1,246 allocation UPCs overall (50%).
- **The Items `Type` is the allocation sheet's `Type`, uppercased**, for 94% of matched rows. `Summary Tab` follows the allocation sheet's **"Include in Liability?"** flag (No→LAUNCH, Set/Special Price→SETS, Limited→LTD ED) for about 93% of rows. `Summary` (113 values) is Jennifer's own free text; no allocation column holds it.
- **Distribution list:** the promo report goes to **no vendor contacts**, only to a "secondary distro" of 24 internal MPM staff and field people (probably the RBMs). A separate **"Promo Sell Through_ELC Sets"** cut exists, sent to 5 internal people.

---

## 1. `0_Items_Stores.xlsx` (reference/)

File modified **2026-04-30**. Two tabs, values only (no formulas).

| Tab | What it holds |
|---|---|
| `Items` | A1 "Spring 2026 Allocation Sheet Launches, …". A2 `Last Review 2026-02-28`, C2 `ELC 3/17`. Header on **row 4**, same 18 columns as the combine Items tabs (`Company … on file (for data lookups)`). **1,072 rows**: 593 `season = Spring 2026`, 478 `Fall 2025` (Comments like "Carry Forward - Fall 25 & Spring 2026"); column Q = `S26`. |
| `Stores` | 279 stores in A:I (`Branch, Store, Store Name, REGION, REGION (ELC), MATCH, Old Match, Comment, MAC Door`), plus two side tables: N:T an AAFES "RBM ELC Group" list (region, RBM name, CONUS/OCONUS) and V:Z another Branch/Store/Region list. |

**How it relates to the combine files:**

- **Items: stale predecessor, not a superset.** The F26 combine Items tab (639 UPCs) shares only **42 UPCs** with it (39 of 636 Fall-2026 rows, plus the 3 Spring-2026 Daisy Murakami rows that were carried into F26). 1,030 ref UPCs are not in F26 Items. So this is the **S26 version of the Items tab**, kept beside the reports and never updated for Fall.
- The S26 list labels `Summary Tab` in mixed case (`Launch`, `Sets`, `Ltd Ed`, `NA, Pivot only` **and** `NA, Pivot Only`, `not added`). The F26 list is all caps (`LAUNCH`, `SETS`, `LTD ED`, `NA, PIVOT ONLY`). S26 had 200 distinct Summary values against 113 for F26. The S26 list also had `MCX Style` filled in. In F26 it is `TBC` on 631 of 639 rows (MCX matches on UPC, so nothing breaks).
- **Stores: same list, slightly older.** Its 279 (Branch, Store) pairs are all in the CGX combine Stores tab with identical name/region values. CGX's copy adds 4 CGX stores: CGX-101, CGX-222, CGX-331 and **CGX-992 "Ecommerce Distribution Center" (region ECOM)**.
- `reference/pull retailer files.txt` (Mar 2026) is a 5-line checklist: *pull retailer files → xref to items_stores file → export each branch separately → create formulas → copy and paste as values.* At that point `0_Items_Stores` was the one cross-reference. The F26 process copies Items/Stores into each combine file instead (guess, 75%: the move to per-retailer combine files happened for Fall).

### Combine-file Items/Stores copies compared (all four F26 combine files)

| | AAFES | CGX | MCX | NAVY |
|---|---|---|---|---|
| Items rows / distinct UPCs | 639 / 639 | 639 / 639 | 639 / 639 | 639 / 639 |
| Same UPC set as CGX | yes | — | yes | yes |
| Field differences vs CGX | 1 CRC filled (CGX `TBC`) | — | identical | **16 RINs filled** (CGX `TBC`) |
| Stores rows | 280 | 283 | 280 | 282 |
| Stores not in CGX copy | AAFES 1446724 | — | MCX 18101 | NAVY 57, 149, 434 |
| Stores in CGX only | the 4 new CGX stores | | same | same |

Store attributes (name, region, ELC region) agree wherever two copies overlap. **No Stores tab has a VCS branch** (CGX copy: AAFES 197, NAVY 55, MCX 18, CGX 13; regions WEST 57, SOUTH 51, CENTRAL 49, EAST 49, EUROPE 44, PAC 26, ECOM 7).

What the drift shows: Jennifer's "check for new RINs / CRCs" step is done in whichever retailer's file she is working in, and is not copied back to the others. Today nothing breaks, because each retailer matches on its own key (NAVY on RIN, AAFES on CRC). Still, there is no single current master.

---

## 2. The allocation sheets (allocation/, Fall 2026)

Six workbooks, one main tab `F26` each, plus per-retailer `… Spreads` tabs (door spreads), `CRC Retrieval`, `Primary UPC`, `Clearance Locs`, `Lookups`, and in some files `Deletes`/`DELETES`/`Rejected`.

### Layout per workbook (F26 tab)

| Workbook | Header row | Vendor / House / Brand | Item # | **Type** | **UPC** | **AR / OTB** | **Include in Liability?** | RIN / CRC | F26 rows with a UPC |
|---|---|---|---|---|---|---|---|---|---|
| `ELC_F26` | 5 (row 4 = owner: SELL-IN/SIL/OFS/Formula) | A VENDOR (Clinique / Estee Lauder), D HOUSE, E BRAND | F | **I** | **Y** "UPC Values (do not omit leading zeros)" | Z | J | AE / AF | 166 |
| `FAB_Promo_F26_Sell-In` | 6 (row 5 = column owner: a staff name / SIL / Formula) | A VENDOR, B HOUSE, C BRAND | G | **D** | **K** | **BN** (far right) | E | X / Z | 506 (503 distinct) |
| `Order Flow_FAB Promo_F26` | 3 (rows 1–2 notes) | K VENDOR, L HOUSE, M BRAND | Q | **N** | **U** (+ AF AAFES PRIMARY UPC) | AB | O | AD / AE | 389 |
| `HFC_Prestige_F26` | 5 | B VENDOR (HFC Fragrance / BBY Makeup / HFC Kylie / HFC philosophy), C HOUSE, D BRAND | L | **E** | **T** | U | F | Y / Z | 391 |
| `Shiseido Cosmetics_F26` | 4 (row 3 = owner) | none; A `TYPE` holds a collection code, E COLLECTION | J | **A** (misused, see below) | **S** | T | B | X / Y | 88 |
| `Shiseido Fragrance_F26` | 4 | A HOUSE, B BRAND (no vendor column) | J | **C** | **Q** | R (values padded `"AR  "`) | D | V / W | 56 (55 distinct) |

The same field sits in a different column in every workbook, and the header row varies from 3 to 6. A generator would need a per-workbook column map keyed on header text, not on column letters. Even header text varies (`UPC` / `UPC Values …`; `Type` / `TYPE`).

### How the labeling varies (Type column values, F26 rows with a UPC)

| Workbook | Type values seen |
|---|---|
| ELC | `Launch` 94, `Set` 65, `Ltd Ed` 4, blank 3. Clean. AR/OTB lines up (Launch=AR, Set=OTB, except 2 Set=AR). |
| FAB Sell-In | `Launch` 287, `Set` 71, `Ltd Ed` 38, `LTD` 2, `Limited Edition` 1, `SET` 1, `Tester - Launch` 38, `Tester - Go Fwd` 44, `zVial` 10, `GWP` 4, `zGWP` 2, blank 8. **AR/OTB blank on 98 rows**, incl. 32 of the Ltd Ed rows. |
| FAB Order Flow | `Launch` 201 + `LAUNCH` 8, `Set` 64 + `SET` 4, `LTD` 6 + `Ltd Ed` 5 + `LTD EDITION` 3 + `Limited Edition` 1, testers, `zVial`, `GWP`/`zGWP`. AR/OTB blank on 52. **Four spellings of limited edition in one file.** |
| HFC | `Launch` 154, `Set` 62, `Ltd Ed` 4, `z_2Set-Special Price` 25, `z_1Basic-Special Price` 2, `Tester - Launch` 74, `zGWP` 26, `zVial` 24, `zPOSM` 20. The `z…` prefix marks non-saleable lines. AR/OTB blank on 75. |
| Shiseido Cosmetics | Column A `TYPE` holds `VPN`/`BNF`/`SKB` (product-line codes), `PROMO` (= gift sets) and `POSM`. The real grouping lives in **section-label rows** with no UPC ("VPN", "BNF", "Gift Sets", "AAFES OCONUS NO COST G…", "NEX POSM - NO COST GOO…"). Gift sets show only through `Include in Liability? = Set`. |
| Shiseido Fragrance | `Type` is **blank for the gift sets** (the `Set` sits in the liability column). Other rows use `Basic`, `TESTER`/`Tester`, `SAMPLE`/`Samples`, `GWP`, `BLOTTER`, `COLLATERAL`. Sections are again label rows ("Gift Sets", "Hermes Travel Sprays", "POSM"). |

Within FAB, Sell-In and Order Flow share 346 UPCs. 157 are only in Sell-In (mostly not yet submitted to order flow) and 43 only in Order Flow. Where both have the same UPC, the Type agrees except in 3 cases.

This confirms what Jennifer said [v1 0:25, 0:33]: each vendor group uses its own vocabulary and the AR/OTB field is often blank. On the other hand, **ELC and HFC are close to machine-readable**, and **"Include in Liability?" is filled much more consistently than Type or AR/OTB** (values `No`, `Set`, `Limited`, `Special Price`; blank on only 7–8 rows per file).

### Coverage: Items tab vs allocation sheets

**Items → allocation:** 629 of 639 Items UPCs (98.4%) are on some F26 allocation tab.

| Company on Items | on an allocation sheet |
|---|---|
| ELC Clinique 98/98, ELC Estee Lauder 56/56, Burberry Makeup 75/75, NEST 26/26, Sol de Janeiro 26/26, HFC philosophy 23/23, LUXE 14/14, Shiseido 14/14, Shiseido Fragrance 13/13, 3B 11/11, Ellis Brooklyn 10/10, Moroccanoil 10/10, Parlux 9/9, Olaplex 8/8, Guerlain 7/7, Verb 6/6, Farmacy 5/5, Peace Out 3/3, Dior 2/2 | all |
| COTY 91/97 | 6 missing: Marc Jacobs Daisy Violet / Daisy Murakami Ltd Eds. 3 of these are the Spring-2026 carry-overs. |
| Landing International 94/96 | 2 BRAYE launches missing |
| HFC Kylie 28/30 | 2 Kylie Lip Butter launches missing |

"COTY" on Items is the vendor that the HFC workbook calls `HFC Fragrance` (Burberry, Gucci, CK, Marc Jacobs, …). Some of the 10 missing UPCs show up on the `Deletes` tabs (HFC Deletes 5, FAB Sell-In Deletes 2, Order Flow DELETES 2). So **Items still carries a few items that the vendor group deleted or swapped**, maybe old UPCs that still sell.

**Allocation → Items:**

| Scope | On Items |
|---|---|
| All distinct allocation UPCs (incl. testers, POSM, GWP, vials, basics) | 629 / 1,246 (50%) |
| Promo-typed allocation UPCs (Launch/Set/Ltd Ed/2Set-Special Price in any spelling, plus Shiseido liability=Set) | **619 / 866 (71%)** |

Promo-typed rows left off Items, by vendor: **Aramara Beauty 0/63**, VERB 6/44, 3B 11/49, Parlux 9/19, NEST 26/43, Dior 2/10, Farmacy 5/11, HFC Fragrance 91/116 (mostly sets and special-price sets), Landing 94/106, Clinique 98/104, Estee Lauder 56/59. **No item typed tester/POSM/GWP/vial/z… is on Items.** That exclusion rule holds without exception.

Timing explains part of the gap. The Items list was last reviewed **22-Sep**, and the allocation files were saved Nov 5–6:
- FAB Order Flow: 68 promo rows missing, **55 of them dated before 9/22**, 12 after.
- HFC: 28 missing, 19 before 9/22, 9 after.
- FAB Sell-In: 189 missing. 74 were submitted to order flow after 9/22 and 98 have no submission date (not yet committed).
- ELC: 9 missing; no dates filled.

So a list built by rule from the allocation sheets would hold **about 250 more UPCs** than Jennifer's list. Most of the extras are FAB launches (Aramara, VERB, 3B) that she leaves out on purpose, or items added after her last review. The reason for the deliberate exclusions isn't in the files (see Q38 in `../open-questions.md`).

**Do the IDs agree?** Of the Items rows that have an allocation match: CRC agrees on 568. On **41 rows Items says `TBC` but the allocation sheet already has the CRC**, and on 20 the allocation sheet is blank. RIN agrees on 474. On 11 Items says `TBC` while the allocation sheet has the RIN, and on 144 the allocation sheet is blank. So the allocation sheets are **more current** for retailer item numbers than the Items tab.

### Could Items be generated from the allocation sheets?

**Mostly yes for the item list and Type/Summary Tab. No for Summary.** (Confidence ~75%.)

- **Keys and descriptors** (UPC, RIN, CRC, house, brand, description): yes. All are present, with a per-workbook column map. Generating them would also fill the `TBC` gaps.
- **Type:** 592 of 629 matched rows (94%) agree after uppercasing and folding spellings (`LTD`/`LTD EDITION`/`Limited Edition` → `LTD ED`). The 37 mismatches: Shiseido (Type column misused, 14 rows → use the liability flag or section rows), 7 items that are Ltd Ed on Items but Launch on the sheet, 13 with a blank Type on the sheet, and 3 one-offs.
- **Summary Tab:** the **"Include in Liability?"** flag predicts it on 586 of 629 rows (93%): `No`→LAUNCH, `Set`/`Special Price`→SETS, `Limited`→LTD ED. The rest are mostly the 30 `NA, PIVOT ONLY` items, a judgment call (see §3).
- **Summary** (the report column group): not derivable. It is a hand-made grouping (e.g. `CL EVEN BETTER VIT CNCLR STICK`, `K-Beauty UNLEASHIA`, `COTY SETS W` vs `COTY SETS M`, which needs the gender column). A lookup table keyed on house/brand/type (+gender) could hold it and carry forward season to season.
- **Inclusion:** a rule (promo-typed, not tester/z…) plus a manual **exclude list** (Aramara, most VERB/3B launches, …) gets there. Jennifer said classification would stay manual at first [v3 0:29]. The realistic design: generate candidates from the sheets, show the diff against the current Items, and have her approve.
- Workbooks needed but not in the snapshot: **none for F26**. Every Items company maps to one of the 6 files.

---

## 3. Summary / Summary Tab classification (F26 Items, CGX copy, 639 rows)

**Type × Summary Tab:**

| Items Type | Summary Tab | rows |
|---|---|---|
| LAUNCH | LAUNCH | 375 |
| LAUNCH | NA, PIVOT ONLY | 25 |
| LAUNCH | LTD ED | 14 (all NEST holiday scents) |
| SET | SETS | 174 |
| SET | NA, PIVOT ONLY | 5 |
| LTD ED | LTD ED | 30 |
| Z_2SET-SPECIAL PRICE | SETS | 16 |

Summary Tab totals: **LAUNCH 375, SETS 190, LTD ED 44, NA, PIVOT ONLY 30.** `NA, PIVOT ONLY` items stay in the data/pivots but get no column in the grid tabs. They are mostly small brands or leftovers: Olaplex 5, Moroccanoil 5, EL OTHER 4, Clinique 3, Farmacy 2, Peace Out 3, Dior 2.

**113 distinct Summary values.** Each belongs to exactly one Company. Only one Summary value maps to more than one Summary Tab: `MOROCCANOIL SETS` (LAUNCH 1, SETS 2, NA PIVOT ONLY 2), which looks like a mistake.

Summary values with item counts (count in brackets):

- **SETS (21):** 3B SETS M (5), 3B SETS W (6), CLINIQUE SETS (42), COTY SETS M (14), COTY SETS W (30), COTY SPECIAL PRICE SETS (4), ESTEE LAUDER SETS (19), FARMACY SETS (3), KYLIE COSMETICS SETS (1), KYLIE SPECIAL PRICE SETS (6), LUXE BRANDS SETS (11), MOROCCANOIL SETS (2), OLAPLEX SETS (3), PARLUX SETS M (2), PARLUX SETS W (4), PHILOSOPHY SETS (6), PHILOSOPHY SPECIAL PRICE SETS (6), SHISEIDO FRAGRANCE SETS M (2), SHISEIDO FRAGRANCE SETS W (5), SHISEIDO SETS (10), SOL DE JANEIRO SETS (9)
- **LTD ED (15):** CLINIQUE LTD ED (1), EL LTD ED (3), ELLIS BROOKLYN LTD ED (3), MARC JACOBS DAISY MURAKAMI (4), MARC JACOBS DAISY VIOLET (3), NEST AUTUMN PLUM (3), NEST BIRCHWOOD PINE (4), NEST BLUE CYPRESS & SNOW (2), NEST HOLIDAY (5), NEST HOLIDAY DECORATIVE (2), NEST PUMPKIN CHAI (4), NEST WINTER CHAI (3), PHILOSOPHY LTD ED (3), SDJ GLOWMOTIONS (2), SDJ LE LEITE (2)
- **LAUNCH (61):** AG CLOUD AURORA (2), BBY GODDESS AMBER VANILLA (4), BBY MU BRIT SHINE L/S (16), BBY MU BW PERF CONCEALER (19), BBY MU BW PERF FOUNDATION (19), BBY MU EYE QUAD (6), BBY MU OTHER (2), BBY MU OUTDOOR BLUSH (6), BBY MU SETTING PDR (7), CHLOE LE NECTAR (2), CK ETM SUEDE ESSENCE (2), CK ETW SUEDE ESSENCE (2), CK EUPHORIA ELIXIR (3), CK MISTS (8), CL AS CLINICAL (2), CL BAR SOAP (2), CL CHUBBY STICK SHADOW TINT (6), CL DAILY CALM LIP + CHEEK (6), CL DAILY CALM MU (8), CL DAILY CALM SKIN (3), CL EVEN BETTER VIT CNCLR STICK (20), CL EYES (2), CL MS INTENSE HYD RICH CREAM (3), CLOUDAR (3), EL GLIMMER EDP (6), EL PURE COLOR MELT (4), EL RE-NUTRIVE SERUM FDN (12), EL THE ESSENTIAL ES STICK (8), ELLIS BROOKLYN MISTS (4), ELLIS BROOKLYN QUEENS CARAMEL (2), ESCADA YUM ME MISTS (3), GUCCI FLORA GO INTENSE (4), GUCCI GUILTY PH INTENSE (2), GUERLAIN (7), HB BOSS BOTTLED BEYOND INTENSE (2), HERMES TRAVEL SIZES (6), K-Beauty - BRAYE (18), K-Beauty COSNORI (12), K-Beauty COSRX (9), K-Beauty DR. MELAXIN (6), K-Beauty HANSKIN (5), K-Beauty NUMBUZIN (8), K-Beauty ODD TYPE (10), K-Beauty SUNGBOON EDITOR (6), K-Beauty UNLEASHIA (22), KYLIE LIP BUTTER (3), KYLIE MATTE LIP KIT (2), KYLIE PRECISION POUT LIP LINER (4), KYLIE SKIN TINT (13), MARC JACOBS DAISY MISTS (4), MARC JACOBS JUST PERFECT (4), MOROCCANOIL L'ORIGINALE (2), MOROCCANOIL SETS (1), NEST CARDAMOM LATTE (2), PHI FRESH CREAM WARM CASHMERE (4), PHILOSOPHY SCENT-SATIONAL S/G (4), SDJ BODY BADALADA (6), SDJ CHEIROSA 39 (2), SDJ INTENSE MISTS (3), SDJ MEN'S MISTS (2), SHISEIDO BNF WS CREAM (2), SHISEIDO VPN SCULPTDEFINE (2), VERB (6)
- **NA, PIVOT ONLY (16):** CL CFM DAILY HYDRATOR (1), CL MS CLEANSER (1), CL SMART CLINICAL REPAIR (1), DIOR SETS (1), EL OTHER (4), ELLIS BROOKLYN SETS (1), ESCADA BUTTER ME (2), FARMACY (2), KHLOE XO BLUE (1), KYLIE LIP + CHEEK (1), MOROCCANOIL (3), MOROCCANOIL SETS (2), NEST FRAGRANCES SETS (1), OLAPLEX (5), PEACE OUT (3), SAUVAGE EXTRAIT (1)

(`MOROCCANOIL SETS` appears under three tabs, so the tab lists add up to 113 + 2.)

Patterns: Sets are grouped per vendor (split M/W for fragrance houses). Launches are grouped per franchise or product line. Naming conventions are mixed (`K-Beauty - BRAYE` vs `K-Beauty COSRX`; `CL …`/`EL …` vs `CLINIQUE …`/`ESTEE LAUDER …`). These names become the report's column headers, so a change in spelling creates a new column.

Items `Type` uses the HFC spelling `Z_2SET-SPECIAL PRICE` (from `z_2Set-Special Price`). Here, too, the value is copied from the allocation sheet.

---

## 4. `MPM Report Distribution.xlsx` (reference/)

File modified 2026-11-05. Tabs: `Distro`, `Changes`, `Retired`, `temp`. **It is MPM's master distribution list for every recurring report, not only this one.** (Names and addresses are in the file; deliberately not copied here.)

- **`Distro`** (~70 report rows). One row per report: `Report`, `Vendor`, sender-change notes, `Sender` (the MPM staffer who sends it).
  - Columns E–O: vendor contacts (the "Vendor Distribution"). Columns P–AE: internal MPM staff who are cc'd on vendor emails. AF = `TEXTJOIN` of E:AE, the ready-to-paste vendor To/CC line.
  - Columns AH–BH: a **"secondary distro Internal MPM + RBMs"**. AH–AW are the same internal staff, AX "MPM Sales Ops", and AY–BH are 10 more people. One of them matches an RBM name on the Stores tab, so AY–BH are probably the RBMs/field team (guess, 80%). BI = `TEXTJOIN` of AH:BH.
  - Notes in the header: send all reports from the shared "MPM Reports" mailbox and save the sent email; **"DO NOT INCLUDE RBMs ON EMAILS TO VENDORs"**; ELC, HFC, Shiseido and Sol de Janeiro files get priority.
  - Sections: weekly retail files per vendor, other weekly files, weekly raw data files, monthly files, other.
- **`Changes`**: a log of adds and removals per report (date, who asked, who entered), 2024 onward.
- **`Retired`**: retired reports, e.g. "Gift Set Sell-Through (replaced S23 with Allocation Sheet updates)".
- **`temp`**: one staff member temporarily removed from several distros, including Promo Sell Through by Store ("resume in June 2026").

**Rows relevant to this project:**

| Report | Vendor | Sender | Vendor recipients | Secondary (internal + field) recipients |
|---|---|---|---|---|
| **Promo Sell Through by Store** | Multiple | Jennifer | **none** ("See Second Dist") | **24**: 15 internal MPM staff + 9 of the 10 AY–BH (field/RBM) people |
| **Promo Sell Through_ELC Sets** | ELC | `TBC` | none | 5 internal staff |
| Gift Set Liability Summary | All | another staffer | — | 3 internal (row note: Jennifer built the F25 file and handed it over in Oct 2025) |
| Field Reports (ELC/FAB/HFC) | Multiple | another staffer | — | 18 |
| "YTD Sales, On Hand, On Order, In Transit added to allocation sheets" | All | another staffer | — | — (note dated 10/28/25) |

The `Changes` log has two promo entries: "Promo Sell-Through by Store", sender transfer dated 2025-02-26, and "Promo Sell Through_ELC Sets", added 2025-11-19 with Jennifer as the sender at the time.

---

## 5. Questions

Questions this note answered or raised are tracked in `../open-questions.md` (Q5, Q6, Q9, Q17, Q38–Q41), with the evidence. They are not repeated here.

## 6. Fragility points

1. **Four copies of Items and Stores drift apart.** RIN/CRC fixes land in one copy only. A new store added to one Stores tab doesn't reach the others.
2. **Items lags the allocation sheets.** It was last reviewed 22-Sep. Promo rows were added to the sheets after that (FAB OF 12, HFC 9, FAB Sell-In 74 submitted after 9/22), and 41 CRCs / 11 RINs are filled on the sheets but still `TBC` on Items. An item stays out of the report until she re-reviews.
3. **Items carries some deleted/replaced UPCs.** 10 UPCs are on no F26 allocation tab, and several sit on `Deletes` tabs.
4. **No fixed columns or header row across allocation workbooks** (header rows 3–6; Type in A/C/D/E/I/N). Shiseido encodes type in section-label rows. Labels have 4+ spellings (`Ltd Ed`/`LTD`/`LTD EDITION`/`Limited Edition`), there is a trailing-space value (`"AR  "`), and a free-text owner row sits above the headers.
5. **Summary names are free text and become report columns.** Any spelling change makes a new column group. One inconsistency already exists (`MOROCCANOIL SETS` under 3 tabs).
6. **`0_Items_Stores.xlsx` sits next to the reports but is stale.** Anyone who takes it for the master gets the Spring list.
7. **Stores ECOM flag lives in the region column** (7 ECOM stores incl. CGX-992). That could become the exclusion list for open question 7, but only the CGX copy has CGX-992.
8. **The distro list holds vendor and field recipients in one sheet**, separated only by column position, with a written "do not include RBMs on vendor emails" rule. If the report email is ever automated, it must read only the secondary-distro columns.
