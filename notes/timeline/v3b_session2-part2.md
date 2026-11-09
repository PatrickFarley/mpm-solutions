# Video 3, part B (00:12:00 – 00:35:46) — NAVY combine, final report, variance check, wrap-up

Source: `meetings/transcripts/v3.md` + `meetings/frames/v3/`. Wall-clock in the frames runs 8:35 AM → 8:55 AM, 11/5/2026. Frames 00:18:30–00:21:10 do not exist (screen unchanged: she was talking about history/linking). Frames ~00:22:55–00:24:10 are the stretch when Patrick stepped away; Jennifer kept working (not idle). Frames 00:30:15–00:32:00 and 00:32:30–00:35:40 are unchanged screens (talk only).

---

## 1. Timeline

### 00:12:00 – 00:13:05 — NAVY: Items tab, looking up new RINs from the NEX query
- **On screen:** `NEX 2026-1024` (raw SPS export, one tab `Promo Sell Through`) and `F26 Combine File - NAVY`, tab **Items**.
- In Items she filters column **RIN** (dropdown open, `v3_00-12-25.jpg`). Several rows show `TBC` in RIN (new items without a RIN yet). She explains a RIN can map to many UPCs ("you could have one RIN with multiple UPCs").
- She starts typing an INDEX/MATCH into the RIN cell of Items (row 8) to pull the RIN from the NEX file by UPC. Formula bar, verbatim (`v3_00-13-00.jpg`): `=iferror(index('[NEX 2026-1024.xlsx]Promo Sell Through'!$B:$B,match(g8,'[NEX 2026-1024.xlsx]Promo Sell Through'!$E:$E,0))` → Excel error "The formula is missing an opening or closing parenthesis" (she forgot the IFERROR fallback/closing paren). i.e. RIN = NEX `ProductID` (col B) looked up by Items `UPC` (col G) against NEX `UPC` (col E).
- Status bar: "142 of 639 records found" — Items has ~639 item rows, filtered.
- Frames: `v3_00-12-05.jpg` (NEX raw layout), `v3_00-12-25.jpg`, `v3_00-12-45.jpg` (typing `=iferror(index(` in NEX L4), `v3_00-13-00.jpg`.

### 00:13:05 – 00:16:05 — Fumbling ("everything goes wrong"), Excel backstage, retry
- She jokes about the "everything goes wrong" play. Opens Excel Home/backstage (`v3_00-14-15.jpg`) — this frame gives the **full SharePoint/OneDrive paths** of every working file (see Artifacts).
- Back in Items she starts `=vlookup(B4,` (`v3_00-14-55.jpg`). Patrick: "When there's new RINs, you have to put them into the item sheet?" — Jennifer: "Yes, and I did that already… now I'm just trying to pull in the RIN."
- In NEX she adds a helper column L with a lookup, gets `#N/A` (`v3_00-15-55.jpg`), then values (ProductIDs like 20265783) appear in col L (`v3_00-16-10.jpg`). Best guess (60%): column L in the NEX file is a match-back against Items to flag which NEX rows are promo items.
- Frames: `v3_00-14-15.jpg`, `v3_00-14-55.jpg`, `v3_00-15-55.jpg`, `v3_00-16-10.jpg`.

### 00:16:05 – 00:17:15 — Remove distribution centers from NAVY data
- NEX file, header filters on row 3 (`v3_00-16-10.jpg`), filter on StoreNumber. Result "27 of 53543 records found" (`v3_00-16-40.jpg`): stores 9830 (SE REPLENISHMENT), 9840 (NE REPLENISHMT), 9950 (WC REPLENISHMENT), Store/region = OTHER.
- She says DCs are location numbers starting 98/99, four digits instead of 2–3: "983, 984, 995, and 998. If you see any of those, they're distribution centers." **Note the screen shows 9830/9840/9950** — the "983/984/995/998" she says are prefixes (best guess 85%), so the list on screen is 9830, 9840, 9950, (9980 not visible in the 27 rows).
- She deletes those rows, then selects the whole data block (rows 4–51251, ~53.5k rows) and copies (`v3_00-17-05.jpg`).
- Frames: `v3_00-16-40.jpg`, `v3_00-17-05.jpg`.

### 00:17:15 – 00:18:25 — Paste into NAVY combine, then into final report's `data` tab
- `F26 Combine File - NAVY`, tab **NAVY Data** (yellow tab): pasted raw NEX columns A–K; formula/helper columns P–S (`ProductID`, `StoreNumt`, `TY WTD UNITS OH`, `TY YTD UNITS SLS`) to the right (`v3_00-17-20.jpg`). Headers highlighted yellow.
- Tab **Result_NAVY** (`v3_00-17-55.jpg`): columns `Branch | Company | House | Brand | Type | VSN | Full Description | UPC | RIN | CRC | MCX Style | Summary | Summary Tab | SOLD | ON HAND | Sold + On Hand | Sell Through % | Store + Summary`, plus pasted block Y–AB (`ProductID, StoreNumt, TY WTD UNITS OH, TY YTD UNITS SLS`). Cell Y2 = `19113508`. RIN/SOLD/ON HAND headers yellow.
- She copies Result_NAVY and pastes below the AAFES rows in `Promo Sell Through by Store 2026-1031` → tab **data** (`v3_00-18-25.jpg`: NAVY rows start at row 26624 right after AAFES ending row 26623). "Now, that's my data tab done."
- Frames: `v3_00-17-20.jpg`, `v3_00-17-55.jpg`, `v3_00-18-15.jpg`, `v3_00-18-25.jpg`.

### 00:18:25 – 00:21:10 — Discussion: linking files, why a new dated file each week
- Patrick asks whether SharePoint Excel files can reference other files. Jennifer: yes; she sometimes links Excel to the MS Access DB (MCX retail sales export) and refreshes. Risk: "if anybody else is touching the files and then they mess up the formulas… we can protect the sheets, but then… if they're not able to sort… filter, becomes less useful."
- **Why a dated copy every week:** the report is YTD and not broken out by week, so overwriting would lose point-in-time sell-through. "You couldn't go back today and know what the sell-through was… in August… it comes up rarely, but it comes up enough… that's why I don't just overwrite."
- No new frames (screen static on data tab).

### 00:21:10 – 00:22:30 — SETS tab: the built-in check block
- `Promo Sell Through by Store 2026-1031`, tab **SETS** (`v3_00-21-15.jpg`). "Now this is where these formulas come in."
- Below the grid (rows 290–317), see the check/variance layout in Artifacts. Row 296 "variance, this tab vs. item sales for check" = `=E291-E294` → all 0.
- Brief Outlook detour (a Coty email "RE: Military Daily Load – 11.03.26", `v3_00-21-40.jpg`; unrelated).
- "This actually I didn't copy and paste like I should have before I updated the data. So I'm going to go get… the last report." She opens Explorer `...\2026 Field\zField do not publish\Combine` (`v3_00-22-20.jpg`) and then the prior report; status bar: `Opening: Promo%20Sell%20Through%20by%20Store%202026-1010.xlsx` (`v3_00-22-30.jpg`).
- Frames: `v3_00-21-15.jpg`, `v3_00-21-45.jpg`, `v3_00-22-20.jpg`, `v3_00-22-30.jpg`.

### 00:22:30 – 00:26:05 — Pasting "LAST REPORT" values into SETS / LTD ED / LAUNCH (Patrick away)
- She copies the prior report's region and branch subtotal blocks and pastes them (as values, blue font) into the "LAST REPORT" section of each grid tab:
  - SETS rows 298–314 (`v3_00-22-45.jpg`); after paste the rows 315–317 (TW vs LW) and 320–323 (per-branch deltas) recalc.
  - LTD ED rows 285–310 (`v3_00-23-15.jpg`); the `navy` delta row 308 is **highlighted yellow** (navy deltas ≈ 0 / negative).
  - LAUNCH rows 292–311 (`v3_00-23-35.jpg`).
- She scrolls across SETS brands (`v3_00-24-20.jpg`, `v3_00-25-10.jpg`), then opens `AAFES 2026-1031` (tab Inventory Trend Report, and a **Sheet1** tab she pasted into) to investigate (`v3_00-25-40.jpg`, `v3_00-26-00.jpg`, `v3_00-26-10.jpg`).
- Frames listed inline.

### 00:26:05 – 00:27:30 — Variance found: 873 vs 1,666
- "I'm seeing a variance between… the last report and this report… I'm expecting that sales go up. On hands can go up too… but if sales go down from one week to the next, it doesn't make any sense."
- On SETS, **Kylie Special Price Sets** (cols AR/AS/AT): this report Grand Total Sold **873** (row 291) vs LAST REPORT Grand Total **1,666** (row 307). Branch breakdown this report: AAFES 577 / NAVY 296 / MCX 0 / CGX 0; last report: AAFES 1,272 / NAVY 241 / MCX 153 / CGX 0 (`v3_00-27-05.jpg`). Best guess (70%): MCX Kylie rows missing from this week's data plus an AAFES drop — i.e., a combine/paste error, which matches her "I'm sure it's because I've been talking through."
- Also visible: **LUXE Brands Sets** check row 295 = `FALSE`, variance row 296 = `-6` (sold & on hand) — this tab ≠ data (`v3_00-27-30.jpg`).
- Frames: `v3_00-26-30.jpg`, `v3_00-27-05.jpg`, `v3_00-27-30.jpg`, `v3_00-27-35.jpg`.

### 00:27:30 – 00:28:05 — Cleanup plan for distribution
- "I'll remove all of these columns" (helper column CK at the far right, `=SUM(E3:CJ3)`, `v3_00-27-55.jpg`), and she selected columns CA:CG (`v3_00-29-40.jpg`) — best guess: deleting brand groups with no data / helper columns.
- Remove brand columns with no sales or on-hand yet ("the items maybe haven't arrived yet"), and remove store rows with no sales and no on-hand. Grid is static (every store listed) "to avoid having to add stores week after week."
- "Ideally… this would be built as a pivot and I wouldn't have to do all this cleanup."
- Frames: `v3_00-27-50.jpg`, `v3_00-27-55.jpg`, `v3_00-28-05.jpg`.

### 00:28:05 – 00:29:58 — Patrick's FILTER-formula suggestion
- Patrick: in a new sheet, reference everything here and use a couple of complex FILTERs to get only needed rows/columns — "one formula basically." Jennifer: "No, I'm amenable to that… this is the output that people are familiar with, but as long as it's easy to use and sort and filter, it doesn't have to look exactly like this… I'm hoping that your build [is] not just replicating."
- Frame: `v3_00-29-40.jpg`.

### 00:30:00 – 00:31:26 — LTD ED / LAUNCH same; gift sets explained
- LAUNCH tab shows LAST REPORT dated **10-Oct** (`v3_00-30-00.jpg`). "Limited editions and launches, same thing… different data, different headers."
- Gift sets: boxed fragrance + ancillaries (lotion, aftershave, rollerball), "pack-on pricing", better value than the spray alone, seasonally built → one-time buys → sell-through matters "because we're trying to get it all sold before Christmas."
- Frames: `v3_00-30-00.jpg`, `v3_00-30-10.jpg`.

### 00:31:26 – 00:35:46 — Distribution and wrap-up
- "Then I'm just going to e-mail it out to a distro list."
- She opens `Contacts 2026-0202` (tabs BLANK, Logins, MCTMT notes, Working Genius, Coded Principal Names, Computers, Hosting Info, Computer Setup, Jennifer Setup, Active Users Feb2022) to get Patrick's mailbox password (`v3_00-32-25.jpg`). (Credentials workbook — sensitive.)
- To-dos for Jennifer: send Patrick links to where all files are saved, the meeting recordings (in her OneDrive), the glossary link (already emailed to the PDF mailbox), and links to the "field site" (photos).
- Patrick says he will iterate with AI and feed it the recordings; Jennifer OK with it.
- Frames: `v3_00-32-25.jpg`, `v3_00-32-30.jpg`.

---

## 2. Artifacts seen

### Folder paths (SharePoint library synced via OneDrive) — `v3_00-14-15.jpg`, `v3_00-22-20.jpg`
- Root: `OneDrive - Military Prestige Marketing » MPM Corporate - SP_BeautyFragrance » 2026 » 2026 Field » zField do not publish` (Explorer shows it under `OneDrive > Jennifer - Military Prestige Marketing > MPM Corporate - SP_BeautyFragrance > 2026 > 2026 Field > zField do not publish`).
  - `...\zField do not publish\` → `Promo Sell Through by Store 2026-1031` (final report; prior `...2026-1010.xlsx`)
  - `...\zField do not publish\data\` → `AAFES 2026-1031`, `NEX 2026-1024` (raw retailer exports)
  - `...\zField do not publish\Combine\` → `F26 Combine File - AAFES` (10,164 KB), `- CGX` (637 KB), `- MCX` (16,138 KB), `- NAVY` (3,087 KB, last modified 10/16/2026), folder `Old`.
- Explorer quick-access pins also include `Fall`, `Combine`, `data`, `2026-11`, `aaaWorking`, `aaaTemp`.

### `NEX 2026-1024` (raw SPS Commerce export) — `v3_00-12-05.jpg`
- One tab `Promo Sell Through`. A1 title "Promo Sell Through". Header row 3: `Vendor | ProductID | StyleDescr | VendorPar[t] | UPC | StoreNumt | Store | (H: lat) | (I: long) | TY WTD UNITS OH | TY YTD UNITS SLS`. H/I unlabeled numeric columns look like latitude/longitude (36.8, -76.3 ...) — best guess 90%.
- ProductID = RIN (e.g. 20265783). Wrapped text, one row per item×store, ~53,543 rows.
- Note: on-hand column is "TY **WTD** UNITS OH", sales is "TY **YTD** UNITS SLS".

### `F26 Combine File - NAVY`
- Tabs: **Items** (green), **Stores** (green), **NAVY Data** (yellow), **Result_NAVY** (plain).
- Items: A1 "Fall 2026 Allocation Sheet Launches, Limited Editions, Gift Sets, Special Price Sets"; A2 "Last Review" B2 "22-Sep". Header row 4: `Company | House | Brand | Type | VSN | Full Description | UPC | RIN | CRC | MCX Style | Summary | Summa[ry Tab] | M…`. Type values: SET, LAUNCH, LTD ED, Z_2SET-SPECI[AL PRICE]. Summary examples: "3B SETS W", "COTY SPECIAL PRICE SETS", "BBY MU EYE QUAD", "K-Beauty - BRAYE". Summary Tab: SETS / LAUNCH / LTD ED / "NA, PIVOT ONL[Y]". RIN/CRC/MCX Style = `TBC` when not yet known. ~639 rows.
- NAVY Data: raw NEX columns A–K (headers yellow on ProductID, StoreNumt, TY WTD UNITS OH, TY YTD UNITS SLS) + P–S re-keyed copies.
- Result_NAVY: see 00:17:15 section for headers.

### `AAFES 2026-1031` (1010data export) — `v3_00-25-40.jpg`, `v3_00-26-10.jpg`
- Tabs: Overview, Inventory Trend Report, (Sheet1 she created), Report Guide. Headers seen on Sheet1: `VendorMa… | VendorMa… | Supplier | SupplierD… | BRAND | Location ( | FAC7 digit | LocationD | VPN | CRCChild | ItemDesc | UPC | Units | EoPStoreOn HandUnits`, and a lookup column with `#N/A`s. ~222,400 rows.

### `Promo Sell Through by Store 2026-1031` (final report)
- Tabs (colors): **SETS** (light blue), **LTD ED** (light blue), **LAUNCH** (light blue), **Pivot_store** (light green), **Pivot_store_item** (light green), **data** (no color), **Clinique Sets** (blue/teal), **Estee Lauder Sets** (blue/teal).
- **data tab** (`v3_00-18-25.jpg`), row 1 headers with filters: `Branch | … | Full Description | UPC | RIN | CRC | MCX Style | Summary | Summary Ta[b] | SOLD | ON HAN[D] | Sold + On Hand | Sell Through % | Store + Summary`. Column letters: A Branch, K Full Description, L UPC, M RIN, N CRC, O MCX Style, P Summary, Q Summary Tab, R SOLD, S ON HAND, T Sold+On Hand, U Sell Through %, V Store + Summary (e.g. `1047004EL GLIMMER EDP` = store number concatenated with Summary). Columns B–J hidden/scrolled. AAFES rows end at 26623, NAVY appended after. Negative SOLD values appear (returns), and Sell Through % can be negative (-8%, -50%).
- **SETS / LTD ED / LAUNCH grid layout:**
  - Row 1: brand-group header merged across 3 cols (e.g. "3B Sets M", "3B Sets W", "3B Sets Total", "Clinique Sets", "Coty Sets M", "Coty Sets W", "COTY SETS - TOTAL", "Coty Special Price Sets", "Estee Lauder Sets", "Farmacy Sets", "Kylie Cosmetics Sets", "Kylie Fragrance Sets", "Kylie Sets Total", "Kylie Special Price Sets", "LUXE Brands Sets", "Moroccanoil Sets", "Olaplex Sets", "Parlux Sets M", "Parlux Sets W", "Parlux Sets Total", "philosophy sets", "philosophy special price sets", "Shiseido Fragrance Sets M", "Shiseido Fragrance Sets W", "Shi Fragrance Sets Total", "Shiseido Sets", "Sol de Janeiro Sets", "SUMMARY"). These match the Items `Summary` values.
  - Row 2: `REGION | Branch | Store | Store Name` (A–D), then per group `Sold | On Hand | %`, with filter dropdowns (row 2 is the autofilter row).
  - LTD ED groups: CLINIQUE LTD ED, EL LTD ED, ELLIS BROOKLYN LTD ED, MARC JACOBS DAISY MURAKAMI, MARC JACOBS DAISY VIOLET, NEST AUTUMN PLUM, NEST BIRCHWOOD PINE, NEST BLU… (`v3_00-23-15.jpg`).
  - LAUNCH groups: AG CLOUD AURORA, BBY GODDESS AMBER VANILLA, BBY MU BRIT SHINE L/S, BBY MU BW PERF CONCEALER, BBY MU BW PERF FOUNDATION, BBY MU EYE QUAD, BBY MU OTHER, … (`v3_00-23-35.jpg`).
  - Rows 3–~283: one row per store (static list, REGION in col A, e.g. CENTRAL), col CK helper `=SUM(E3:CJ3)` (row total, used to find empty rows).
  - Then **SUBTOTALS BY RBM** (green band): CENTRAL, EAST, SOUTH, WEST, EUROPE, PAC, ECOM, GRAND TOTALS (green).
  - Then **SUBTOTALS BY BRANCH** (blue band): AAFES, NAVY, MCX, CGX, GRAND TOTALS (blue). Branch GT e.g. `=SUM(AL287:AL290)`.
  - VCS does not appear as a branch.
- **Check / variance block** (SETS rows 294–296; LAUNCH 288–290):
  - Row 294 "from Item Sales for Check": `=SUMIF(data!$P:$P,SETS!AS1,data!$S:$S)` (AS294; the group header in row 1 matched against data `Summary`, summing ON HAND col S; Sold column presumably sums col R).
  - Row 295 "VALIDATE": TRUE/FALSE (grand total = check value).
  - Row 296 "variance, this tab vs. item sales for check": `=E291-E294`, `=R291-R294`.
- **Week-over-week block** (SETS rows 298–323):
  - Row 298 "LAST REPORT" + date in B (SETS showed `24-Sep` before update; LAUNCH showed `10-Oct` after).
  - Rows 299–314: prior report's RBM and Branch subtotals pasted as values (blue font).
  - Row 315 "TW vs LW" = this GT − last GT (`=AR291-AR314`); row 316 "TW vs LW %"; row 317 "Sold+OH TW vs LW".
  - Rows 320–323 labels `aafes / navy / mcx / cgx`: per-branch this-week − last-week differences (formula not seen).
- **Store-row grid cell formulas (the SUMIFS that fill each store × brand cell) were never shown in the formula bar.** Best guess (75%): `=SUMIFS(data!$R:$R, data!$V:$V, $C3&E$1)` style, keyed on the data tab's `Store + Summary` concatenation (col V), since that column exists for no other visible reason.

### Others
- `Contacts 2026-0202` — Jennifer's internal workbook with logins (sensitive; not for our notes).
- Outlook email from Coty (unrelated to report).

---

## 3. Process steps (this segment)

1. **Identify new NAVY items** — Items tab (Combine NAVY): rows with RIN = `TBC` → look up RIN from `NEX <date>` by UPC (`INDEX(NEX!B:B, MATCH(UPC, NEX!E:E, 0))`). *Formula, manual per new item; she had already done most of it.*
2. **Clean NEX export** — filter StoreNumber for DC locations (9830, 9840, 9950, 98xx/99xx four-digit "REPLENISHMENT"/"OTHER" stores) → delete rows. *Manual filter + delete.*
3. **Copy NEX data block** → paste into `F26 Combine File - NAVY` › `NAVY Data`. *Manual copy/paste.*
4. **Result_NAVY recalcs** (lookups against Items/Stores, adds Branch=NAVY, Summary, Summary Tab, SOLD, ON HAND, Sell Through %, Store+Summary). *Formula.*
5. **Copy Result_NAVY** → paste values under AAFES rows in `Promo Sell Through by Store <date>` › `data`. *Manual copy/paste.* (Repeat for each retailer.)
6. **SETS / LTD ED / LAUNCH grids recalc** from `data`. *Formula (SUMIFS-style, not seen).*
7. **Check row** — compare each brand group's grand total against `SUMIF(data Summary = group header)`; must be TRUE / variance 0. *Formula.*
8. **Paste last report's subtotals** (open previous dated file, copy RBM + Branch subtotal blocks, paste as values into LAST REPORT section; update date). *Manual copy/paste* — she said she should do this **before** updating data.
9. **Review TW vs LW** — sales must not go down; investigate any drop (e.g. Kylie Special Price Sets 873 vs 1,666) by going back to the retailer files. *Manual review.*
10. **Cleanup for distribution** — delete helper columns (e.g. CK), brand groups with no sales/on hand, store rows with no sales and no on hand. *Manual delete.*
11. **Save as new dated file** (`Promo Sell Through by Store YYYY-MMDD`) — never overwrite. *Manual.*
12. **Email to distro list.** *Manual (Outlook).*

---

## 4. Business rules / decisions / requirements

- One RIN can map to many UPCs (NAVY), like CRC for AAFES.
- NAVY distribution centers must be excluded: four-digit location numbers starting 98/99 (she said 983, 984, 995, 998; screen showed 9830, 9840, 9950).
- Sales YTD should never decrease week over week; on-hand may rise but not by a large amount. A decrease means a processing error.
- Each brand-group total must equal the SUMIF of `data` for that Summary (VALIDATE = TRUE, variance 0).
- Report is YTD, not weekly, so each week is saved as a new dated file to keep point-in-time history ("comes up rarely, but enough").
- Distributed output omits brand groups with no activity and store rows with no sales and no on-hand.
- The store list in the grids is static on purpose (all stores always listed) to avoid adding stores weekly; hence cleanup.
- Jennifer is open to a different output (FILTER-based tab, pivot) as long as it is easy to sort and filter; field users are used to the current look; "not just replicating."
- Shared-file risk: others editing can break formulas; protecting sheets blocks sort/filter, which users need.
- Gift sets are seasonal one-time buys; sell-through matters to sell out before Christmas.
- Subtotals: by RBM region (CENTRAL, EAST, SOUTH, WEST, EUROPE, PAC, ECOM) and by branch (AAFES, NAVY, MCX, CGX).

---

## 5. Questions

Questions this note answered or raised are tracked in `../open-questions.md` (Q5, Q8, Q9, Q17, Q18b, Q18c, Q18d, Q29, Q31, Q59–Q61), with the evidence. They are not repeated here.

### Could not read / not seen
- Grid cell formulas (store rows) — never selected. Best evidence for structure: `v3_00-27-30.jpg` (check-row SUMIF only).
- NEX columns H/I headers are blank (`v3_00-12-05.jpg`); assumed lat/long.
- NEX helper column L formula — only the start `=iferror(index(` (`v3_00-12-45.jpg`) and `#N/A` result (`v3_00-15-55.jpg`).
- Items lookup at `v3_00-14-55.jpg` only shows `=vlookup(B4,` (incomplete).
- data tab columns B–J were scrolled off (`v3_00-18-25.jpg`).
- Rows 320–323 delta formulas and row 316/317 formulas not shown.
- What exactly she deleted when selecting CA:CG (`v3_00-29-40.jpg`).
