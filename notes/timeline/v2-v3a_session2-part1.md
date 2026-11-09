# Session 2, part 1 — v2 (00:00–15:24) + v3 (00:00–12:00)

Recorded 2026-11-05, ~8:07–8:35 AM on Jennifer's clock. Covers: finishing the MCX (Marine Corps) combine file, then the AAFES web export (1010data) and AAFES combine file. NEXCOM (SPS) is only opened, not processed, before 12:00.

Frame naming: `v2_HH-MM-SS.jpg` in `meetings/frames/v2/`, `v3_HH-MM-SS.jpg` in `meetings/frames/v3/`. "(guess)" marks inference from frames, not something she said or showed explicitly.

---

## 1. Timeline

### v2 00:00–00:30 — Refreshing the MCX on-hand Power Query (Combine folder)
- Screen: **F26 Combine File - MCX** (Last Modified: October 16), Data tab of the ribbon, Queries & Connections pane open. Excel shows "SECURITY WARNING External Data Connections have been disabled" → she enables content.
- A Power Query folder-source preview dialog is open, path `D:\Military Prestige Marketing\OneDrive - Military Prestige Marketing\MPM Corporate - SP_Bea...` (truncated). It lists one file per vendor, all named `<Vendor> 2026-1031.xlsx`: 3B, Dior, ELC Aveda, ELC Bumble & Bumble, ELC Clinique, ELC Estee Lauder, ELC Jo Malone, ELC Killians, ELC Origins, ELC Tom Ford, ELC Too Faced, Ellis Brooklyn, Farmacy, HFC, Landing International, LUXE Brands, Moroccanoil, NEST, Olaplex, Parlux ... ("preview truncated"). Buttons: Combine / Load / Transform Data. → These are the **per-vendor MCX on-hand files for week 1031**, combined via "Get Data > From Folder".
- Then tab **1031** is blank with `ExternalData_1: Getting Data ...`, status bar "Running background query"; query `1031` "Loading data...".
- Frames: `v2_00-00-15.jpg` (folder dialog), `v2_00-00-30.jpg` (1031 loading).

### v2 00:40–01:30 — The 1031 query output
- Tab **1031** is an Excel table named `_1031` (Table Design → Table Name). Query `1031`: **92,140 rows loaded**.
- Columns (from Sheet1 copy, `v2_00-01-30.jpg`): Source.Name, Qty on Hand, Qty on Order, Qty in Transit, Qty in Pick, Qty In Pick..., Qty Available, Place & Loc. Avail To Se.., AR Y/N, Qty Sold in Period, Sold Amt in Period, Last Rcvd Date, First Sale Date, Current Primary Vendor Cost, Retail, Site, Site Name, Style, Bar Code ID, Description, Vendor Style, Availability Status, Size, Color ID, Color, Dim, Dept, Class, Class Desc., Subclass, Subclass Desc., DUNS, Primary Vendor, Replacement ID, Replaced ID.
- Cell C8 of a source header shows `Qty on Hand:  Yes` (a report-parameter line from the MCX file header, guess).
- She opened the **Site** filter dropdown (values 01100, 02100, 03100, 04100, 05100, 05102, 08100, 09100 ...) — Site Names include "HHM MCX MAIN STORE", "PNM MCX PACIFIC VIEWS EXCHANGE", "RDC MCX EAST COAST" (RDC = distribution center rows with 0 on hand).
- Frames: `v2_00-01-05.jpg`.

### v2 01:30–04:20 — "Sheet1": filter on-hands to promo items (Items tab)
- Transcript: "This is gonna be just my on-hands … I'm just including the items that are on the items tab." She also says yesterday's attempt failed because "the Row headers were out of alignment … if they've changed their structure, that messes … me up."
- She copies the 1031 table to a new **Sheet1** (Source.Name in col A, data to AI), adds header `incl`/`Include` in **AJ1**.
- Formula started (seen typed): `=countif(Items!G:G,Result_MCX!` (cell D4418 context) and `=countif(Items!` with tooltip `COUNTIF(range, criteria)` (`v2_00-02-55.jpg`). Items!G = UPC column on Items (guess, Items G header = "UPC"). Result: column **Include** = 1 when UPC is on Items.
- Filters Include = 1; ~117,593-count selection copied (`v2_00-03-30.jpg`, rows 25235+ SOL de Janeiro rows with Include=1).
- She pastes filtered rows into **MCX OH** tab, then deletes Sheet1 ("Need this anymore? Get rid of that … I might keep that consolidated file for something else").
- Brief look at Result_MCX row 4445: col G (House) formula `=INDEX(Items!B:B,MATCH($L4445,Items!$G:$G,0))` (`v2_00-03-45.jpg`).
- Frames: `v2_00-01-30.jpg`, `v2_00-02-55.jpg`, `v2_00-03-30.jpg`, `v2_00-03-45.jpg`.

### v2 04:20–04:45 — MCX Sales tab cleared
- Tab **MCX Sales** (yellow). Headers: GTIN (yellow), Fac Number (yellow), Fac Name, Description, Fact, House, Brand, Type, Sales TY, Units TY (pink/magenta), Branch. Note in N1/P1: **"FEB FORWARD"** with a `1` (meaning: sales are Feb-forward YTD, guess — fiscal year starts Feb).
- Old data (to row 1754) is cleared ("Now for sales, clear out the old").
- Frame: `v2_00-04-25.jpg`.

### v2 04:45–05:35 — Access: "Promo S/T Report by Store_Item - MCX"
- File Explorer: `OneDrive > Jennifer - Military Prestige Marketing > My Documents > aaaDatabase`. Files incl. **2026_MPM Sales_Beauty_Fragrance_MCX** (Access, 80,608 KB, modified 11/3/2026 9:13 PM; tooltip 78.7 MB), **2026_MPM Sales_Beauty_Fragrance** (Access, 714,960 KB), **On Hands** (Access, 160,172 KB, 2023), **Database** (Access), **Master Items Table_database**, AAFES Load Template - NEW 2025, NAVY Load Template - NEW 2025, By Week by Company for Check 2024/2025/2026, 2025_FlashReport_MPM - fixed navy ecom ytd sales trend formula errors, etc. 31 items.
- Transcript: "I don't open the databases from SharePoint, I download them and just keep them. It's the same version."
- Access opens to form **MainMenu**: title "2026 MCX Database - Beauty_Fragrance". Buttons: MCX Master Data Exceptions, Load MCX Data,
  1) Select Stores / 2) Select Brands / 3) Select Weeks, MCX By Store/Totals, MCX By Store/Company, MCX By Store/Brand, MCX By Store/Brand/Item (Qry, NEST), MCX Company Summary, MCX Brand Summary, MCX By Item Detail, MASTER ITEM LIST, Export to Quota Project (XLS) MCX, **ADDITIONAL QUERIES**, EXIT.
- **AdditionalQueriesFrm**: "Queries with Week-Ending Dates" (MCX By Company/Brand/Item/Type Style Cat with Weeks; MCX Store/Company, Store/Brand, Store/Brand/Item with Weeks) and "Other Queries": Coty Qry - MCX, EWOS Qry - MCX, Item Pivot Qry - MCX, **Promo S/T Report by Store_Item - MCX**, Sol de Janeiro Item Qry - MCX, Vendor Item Qry - MCX, Vendor Store Item Qry - MCX.
- She clicks Promo S/T Report by Store_Item - MCX. Transcript: "There's a table that's in this database that's got a relationship with the sales table that has all of the promo items … so I don't have to do any filtering."
- After the run the .laccdb lock file appears (`2026_MPM Sales_Beauty_Fragrance_MCX` 1 KB, 11/5/2026 8:12 AM).
- Query result grid / SQL / table names were **not visible** (frame gap 05:10→05:35).
- Frames: `v2_00-04-55.jpg`, `v2_00-05-05.jpg`, `v2_00-05-10.jpg`, `v2_00-05-40.jpg`.

### v2 05:35–06:45 — Paste query output into MCX Sales
- Pasted under row 1 of MCX Sales; the query output carries its own header row (row 2 duplicates GTIN … Branch) and wrapped text; she deletes the duplicate header and un-wraps. First row: GTIN 020714577872, Fac 5100 MCX CAMP LEJEUNE, CHBY STK SHDW TNT BGE 250, ELC CLINIQUE, CL COLOR, CL EYE, BASIC, $26.00, 1, MCX.
- So the Access query output columns = **GTIN, Fac Number, Fac Name, Description, Fact, House, Brand, Type, Sales TY, Units TY, Branch**.
- Frames: `v2_00-05-55.jpg`.

### v2 06:45–08:20 — Build Store+item key list on Result_MCX; Remove Duplicates
- Glances at **MCX OH** (header row: Source.Name, Site, Site Name, Style, Bar Code ID, Description, Vendor Style, Availability Status, Size, Color ID, Color, Dim, Dept, Class, Class Desc., Subclass, Subclass Desc., DUNS, Primary Vendor, Replacement ID, Replaced ID) — `v2_00-06-45.jpg`.
- On **Result_MCX** helper columns **AE = UPC**, **AF = Site** (yellow headers), **AG = "remove duplicates"** (COUNTIFS check). She pastes MCX Sales GTIN+Fac Number, then appends MCX OH Style(UPC)+Site underneath (row 2097 onward: 00810044123098 / 01100). Transcript: "take the item information and the site number from the on-hand file, just in case there are stores that have had no sales but do have on-hands. And then I'm going to remove the duplicates."
- Formula in AG: `=COUNTIFS(AE:AE,AE3961,AF:AF,AF3961)` (count of each UPC+Site pair).
- Format mismatch: on-hand rows have leading zeros (`00810044123098`, site `01100`) vs sales (`20714577872`, `1100`) — she converts/normalises (frames show AF2097 edited from `01100`; Y-column values shown both as `020714577872` and `20714577872`).
- Data > Remove Duplicates: **"1918 duplicate values found and removed; 3960 unique values remain."** (`v2_00-08-10.jpg`).
- Frames: `v2_00-07-20.jpg`, `v2_00-08-10.jpg`.

### v2 08:20–11:40 — Result_MCX rebuilt; on-hand formula broken by column change
- Unique AE/AF copied into **Y = ProductID** and **Z = StoreNumber** (yellow), **AA = TY WTD UNITS OH**, **AB = TY YTD UNITS SLS** (pink). Rows 3962+ of the visible block show `#N/A` in all lookup columns (formulas run past the data → she trims, guess) — `v2_00-09-40.jpg` (count 3961).
- She converted something to values and the OH numbers were wrong: "That's not possible. And I messed that up … I converted it to values." Then: "Oh, I know, because I changed the columns. This is the structure changed, so I got to change this formula."
- **Old** AA2 formula: `=SUMIFS('MCX OH'!B:B,'MCX OH'!N:N,Result_MCX!Z2,'MCX OH'!AF:AF,Result_MCX!Y2)` **New** AA2 formula: `=SUMIFS('MCX OH'!B:B,'MCX OH'!P:P,Z2,'MCX OH'!R:R,Y2)`  (B = Qty on Hand, P = Site, R = Style). i.e. the MCX on-hand file layout moved Site/Style columns; the formula had hard-coded column letters.
- Check: "307038204. OK, that matches." (a total she reconciled; what it was compared to was not shown).
- Frames: `v2_00-08-55.jpg`, `v2_00-11-20.jpg` (AA2 new formula), `v2_00-11-40.jpg`.

### v2 11:40–12:25 — Result_MCX final columns, copy into report
- Result_MCX headers (row 1): Branch (cyan), Region, ELC Region, Store (yellow), Store Name, Company, House, Brand, Type, VSN, Full Description, UPC (yellow), RIN, CRC, MCX Style, Summary, Summary Tab, SOLD (yellow), ON HAND (yellow), Sold + On Hand (grey), Sell Through % (grey), Store + Summary (grey/olive), then helper ProductID/StoreNumber, TY WTD UNITS OH, TY YTD UNITS SLS, UPC, Site, remove duplicates.
- Example: CLINIQUE SETS 192333268087 store 1100: SOLD 23, ON HAND 10, Sold+OH 33, 70%.
- Store + Summary formula: `=D3961&P3961` (Store & Summary) — `v3_00-01-15.jpg`.
- She copies the Result_MCX block (A:V) and pastes into the final report's `data` tab "into the remaining … next set of rows."
- Frames: `v2_00-11-50.jpg`, `v2_00-12-25.jpg`.

### v2 12:25–15:24 — Final report `data` tab; AAFES/Navy explanation
- **Promo Sell Through by Store 2026-1031** (Last Modified: Yesterday at 2:28 PM). Tabs: SETS, LTD ED, LAUNCH (blue), Pivot_store, Pivot_store_item (green), **data** (white), Clinique Sets, Estee Lauder Sets (blue).
- data headers: Branch, Region, ELC Region, Store, Store Name, Company, House, Brand, Type, VSN, Full Description, UPC, RIN, CRC, ... CGX rows end at 692 (stores CGX-901 Chesapeake, CGX-902 "CGX ONLINE EXCHANGE #902" with Region **ECOM**); MCX pasted from row 693.
- Transcript: AAFES and Navy data are exported from websites ("you can't do like a connection to those … we have to go to a website and download").
- Frames: `v2_00-12-40.jpg`, `v3_00-02-10.jpg` (same tab after MCX paste).

### v3 00:00–03:10 — Export files and saving MCX
- File Explorer path: **OneDrive > Jennifer - Military Prestige Marketing > MPM Corporate - SP_BeautyFragrance > 2026 > 2026 Field > zField do not publish > data**. Contains **AAFES 2026-1031** (Excel, 18,784 KB, 11/4/2026 12:59 PM) and **NEX 2026-1024** (Excel, 3,027 KB, 11/4/2026 12:55 PM). Note NEX is week **1024**, not 1031 (see Navy data issue below).
- Saves F26 Combine File - MCX.xlsx (dialog `v3_00-01-15.jpg`).
- Transcript: "Coast Guard and the Marine Corps … they email to us. AAFES and Navy, we go download." The data folder holds the raw exports ("it's just a data tab. I just saved them separately").
- Frames: `v3_00-00-10.jpg`, `v3_00-01-50.jpg`.

### v3 03:10–04:40 — 1010data (AAFES)
- Edge bookmarks bar: WinRep Cloud, MPM Home, MPM Corporate, 2026, 2027, 2028, Alloc Sheets, F26, MyDocs, Working, Admin, My Sign-Ins, **AAFES** (folder), **MCX** (folder), **NAVY** (folder), Coty POP, WinRep Login, Landing.
- URL: `https://aafes-launcher-sai.azure.1010data.com/?uid=aafes_militaryprestigemarketing_1&ver=prime-21.75`
- Library → My Reports, search "pr" → saved report **PromoST** (Report type: **Inventory Trend Report**, Owner: aafes_militaryprestigemarketing_1).
- Report settings visible: Calendar = **Fiscal Calendar**; Data Availability 02/10/24 – 11/04/26; Select by = **Year to Date**; Comp unchecked; **Completed Weeks Only** checked; Curr: **02/01/26 to 10/31/26**. Other filter panes collapsed: Product, Store, Supplier, Vendor-Item, Summarization, Metrics. Selections in effect: Products All, Stores All, Suppliers (Cnt: 43) = 3144002, 46…, 43461500, 43461502, 44492302 … (truncated).
- Result after Analyze: "Inventory Trend Report — Cols 1 to 11 of 14, Rows 1 to 22 of **222,399**." Export menu at top (File / Export / View / Guide); export options themselves not shown.
- Transcript: "This is not the fastest site in the universe … I'll usually be doing something else while these are running." Reports can be subscribed and emailed; "SPS Commerce is better than AAFES at it … the AAFES site sometimes just stops running."
- Frames: `v3_00-03-25.jpg`, `v3_00-03-35.jpg`, `v3_00-04-15.jpg`, `v3_00-05-05.jpg`.

### v3 04:40–05:15 — SPS Commerce (NEXCOM) data-issue banner
- NAVY bookmark folder: "OpenText :: Active Intelligence", "SPS Commerce | Customer Sign In - An...", "Log in | Commerce Platform Prod".
- `https://analytics.spscommerce.com/Home` — Collaboration Analytics with tiles **MARINE CORPS EXCHANGE** and **NEXCOM**.
- Banner: "*Nexcom is experiencing reporting issues for week-ending 10/31/2026. Nexcom is working diligently to resolve outstanding discrepancies that require correction. Once the retailer is comfortable that sales are sufficiently complete, updated reporting will be published.*"
- Transcript: "Every once in a while this happens, the data is inaccurate. So I'm not using last week's data, I'm using the prior week for the Navy report."
- Note: SPS also has an MCX tile (MCX data may be available there too).
- Frames: `v3_00-04-40.jpg`, `v3_00-04-45.jpg`.

### v3 05:15–08:30 — AAFES export → check for new CRCs on Items
- **AAFES 2026-1031.xlsx** tabs: Overview, **Inventory Trend Report**, Report Guide. Row 1 title "Inventory Trend Report"; headers row 2 (tan): Vendor Master Number, Vendor Master Name, Supplier, Supplier Description, BRAND, Location (FRC), FAC 7 digit Number, Location Description, VPN, CRC Child, Item Description, UPC, Units, EoP Store On Hand Units. Sorted by Units desc (436, 394, ...).
- Opens **F26 Combine File - AAFES** (Last Modified: Tue at 8:39 PM). Tabs: **Items** (green), **Stores** (green), **AAFES Data** (white), **Result_AAFES** (white).
- Stores tab columns: Branch, Store, REGION, ELC REGION, MATCH, Old Match, Comments, MAC Do... ; mixed branches AAFES/MCX/NAVY; some MATCH = "by item".
- Items tab: title "Fall 2026 Allocation Sheet Launches, Limited Editions, Gift Sets, Special Price Sets", "Last Review 22-Sep". Headers row 4: Company, House, Brand, Type, VSN, Full Description, UPC, RIN, **CRC**, MCX Style, Summary, Summary Tab, Match, UPC V(alues). She filters CRC = "TBC" (unknown CRCs) and enters: `=IFERROR(INDEX('[AAFES 2026-1031.xlsx]Inventory Trend Report'!$J:$J,MATCH(G199,'[AAFES 2026-1031.xlsx]Inventory Trend Report'!$L:$L,0)),"TBC")` (look up CRC by UPC in the export). Cell is Text-formatted so she changes Format Cells (dialog `v3_00-06-50.jpg`). Found one: 5117604. Transcript: "just to see if there are any more CRCs available. Just that one."
- Back in the export, column O: `=VLOOKUP(J3,'[F26 Combine File - AAFES.xlsx]Items'!$I:$I,1,FALSE)` — flags rows whose CRC is on Items. Filtered to non-#N/A: status bar "**22385 of 222397 records found**".
- Frames: `v3_00-05-30.jpg`, `v3_00-06-10.jpg`, `v3_00-06-35.jpg`, `v3_00-06-50.jpg`, `v3_00-08-05.jpg`, `v3_00-08-25.jpg`.

### v3 08:15–10:45 — Remove ECOM, paste to AAFES Data, dedupe by CRC, zero negatives
- She opens the **Location Description** filter in the export to remove ECOM locations (list starts ALTUS TROOP STORE, AVIANO MAIN STORE ...; which ECOM entries she unticked is not visible). Transcript: "I eyeball this … I don't have any kind of cross-reference … yesterday when I removed locations 60001 and 70001 for the Marine Corps, I'm going to remove the ECOM locations for AAFES." (`v3_00-08-25.jpg`)
- Copies filtered rows (count 313,012 cells) into **AAFES Data** (headers A:N same as export; G FAC 7 digit Number & J CRC Child yellow, M Units & N EoP Store On Hand Units pink). (`v3_00-09-00.jpg`, `v3_00-09-15.jpg`)
- AAFES Data helper columns **S = FAC 7 digit Number, T = CRC Child** (yellow): copies G and J there, Data > Remove Duplicates. Transcript: "the reason I'm removing duplicates and I'm not working off of the UPC is … multiple UPCs for the same item … but the same CRC … there should only be a record for one CRC per store." (`v3_00-09-25.jpg`, `v3_00-10-25.jpg`, list ends ~row 21972)
- Filters **EoP Store On Hand Units** (N) for negatives, overwrites with 0 (N20 = 0; filter list shows 0,1,2,...). "Removing the negatives and making them zero." (`v3_00-10-40.jpg`)
- Frames: as above.

### v3 10:00–12:00 — Result_AAFES
- **Result_AAFES** headers: Branch (cyan), Region, ELC Region, Store (yellow), Store Name, Company, House, Brand, Type, VSN, Full Description, UPC, RIN, CRC (yellow), MCX Style, Summary, Summary Tab, SOLD (yellow), ON HAND (yellow), Sold + On Hand, Sell Through %, Store + Summary, helpers Y = FAC 7 digit Number, Z = CRC Child (yellow), AA = Units, AB = EoP Store On Hand Units (pink).
- Formulas:
  - A2 Branch: `=INDEX(Stores!A:A,MATCH(TEXT($D2,"#"),Stores!$B:$B,0))`
  - AA (Units): `=SUMIFS('AAFES Data'!M:M,'AAFES Data'!$G:$G,$Y2,'AAFES Data'!$J:$J,$Z2)`
  - AB (On hand): `=SUMIFS('AAFES Data'!N:N,'AAFES Data'!$G:$G,$Y20422,'AAFES Data'!$J:$J,$Z20422)`
- Pastes deduped FAC/CRC list into Y:Z, fills formulas down to row ~21972. Rows with negative SOLD exist (e.g. -1, -2 → Sell Through -8%, -33%, -50%) (`v3_00-11-55.jpg`) — negative *sales* (returns) are not zeroed.
- Transcript: "And that's AFIS done. Now I can copy and paste … the AFIS report can be built and the Navy report … with little user intervention needed afterwards."
- Closes AAFES combine (save prompt) and moves to Navy (11:50: "If there are any new RINs, I'm going to pull them").
- Frames: `v3_00-10-00.jpg`, `v3_00-11-05.jpg`, `v3_00-11-55.jpg`.

---

## 2. Artifacts seen

| Artifact | Location | Details |
|---|---|---|
| **F26 Combine File - MCX.xlsx** | SharePoint/OneDrive (exact folder not shown; "Combine" Explorer window) | Tabs: Items (green), Stores (green), old MCX OH (yellow), MCX OH (yellow), MCX Sales (yellow), 1031 (white, PQ output), [Sheet1 temp, deleted], Result_MCX (white). PQ: 10 queries — groups "Transform File from 0926 [2]" (Helper Queries [3]: Parameter1 (Sample File), Sample File, Transform File, Transform Sample File), "Transform File from 1031 [2]" (Parameter2 (Sample File (2)), Sample File (2), Transform File (2), Transform Sample File (2)), "Other Queries [2]": `0926` (connection only), `1031` (92,140 rows). Table `_1031`. |
| MCX on-hand vendor files | `D:\Military Prestige Marketing\OneDrive - Military Prestige Marketing\MPM Corporate - SP_Bea...` (truncated) | `<Vendor> 2026-1031.xlsx`, one per vendor (3B, Dior, ELC Aveda, ... Parlux ...). |
| MCX OH columns | | Source.Name, Qty on Hand (B), ..., Site (P), Site Name (Q), Style (R, = UPC with leading zeros), Bar Code ID, Description, Vendor Style, Availability Status, Size, Color ID, Color, Dim, Dept, Class, Class Desc., Subclass, Subclass Desc., DUNS, Primary Vendor, Replacement ID, Replaced ID. |
| MCX Sales columns | | GTIN, Fac Number (yellow), Fac Name, Description, Fact, House, Brand, Type, Sales TY, Units TY (pink), Branch; note "FEB FORWARD". |
| Result_MCX | | See timeline v2 11:40. Formulas: `=INDEX(Items!B:B,MATCH($L4445,Items!$G:$G,0))` (House); `=INDEX(Items!I:I,MATCH($L4429,Items!...` (CRC, truncated, `v2_00-00-15.jpg`); `=SUMIFS('MCX OH'!B:B,'MCX OH'!P:P,Z2,'MCX OH'!R:R,Y2)` (on-hand); `=COUNTIFS(AE:AE,AE3961,AF:AF,AF3961)`; `=D3961&P3961` (Store+Summary). |
| **2026_MPM Sales_Beauty_Fragrance_MCX.accdb** | `OneDrive > Jennifer - Military Prestige Marketing > My Documents > aaaDatabase` (local copy downloaded from SharePoint) | 78.7 MB. Forms: MainMenu ("2026 MCX Database - Beauty_Fragrance"), AdditionalQueriesFrm. Button/query used: **Promo S/T Report by Store_Item - MCX**. |
| Other aaaDatabase files | same | 2026_MPM Sales_Beauty_Fragrance (715 MB Access), On Hands (Access), Database (Access), Master Items Table_database, AAFES/NAVY Load Template - NEW 2025, By Week by Company for Check 2024/25/26, etc. |
| **Promo Sell Through by Store 2026-1031.xlsx** | (folder "zField do not publish" guess) | Tabs: SETS, LTD ED, LAUNCH, Pivot_store, Pivot_store_item, data, Clinique Sets, Estee Lauder Sets. |
| Raw export folder | `OneDrive > Jennifer - Military Prestige Marketing > MPM Corporate - SP_BeautyFragrance > 2026 > 2026 Field > zField do not publish > data` | AAFES 2026-1031.xlsx, NEX 2026-1024.xlsx. |
| **1010data** | `https://aafes-launcher-sai.azure.1010data.com/?uid=aafes_militaryprestigemarketing_1&ver=prime-21.75` | Saved report "PromoST" (Inventory Trend Report), YTD fiscal, completed weeks only, 43 suppliers. |
| **AAFES 2026-1031.xlsx** | data folder | Tabs Overview, Inventory Trend Report, Report Guide. 222,397 data rows. Columns A–N listed above (J = CRC Child, L = UPC, M = Units, N = EoP Store On Hand Units). |
| **F26 Combine File - AAFES.xlsx** | "Combine" folder (guess) | Tabs Items, Stores (green), AAFES Data, Result_AAFES. Formulas in timeline v3 05:15 and 10:00. |
| **SPS Commerce Analytics** | `https://analytics.spscommerce.com/Home` | Collaboration Analytics: MARINE CORPS EXCHANGE, NEXCOM. |

---

## 3. Process steps (MCX then AAFES)

**MCX**
1. Drop the week's per-vendor MCX on-hand files (`<Vendor> 2026-1031.xlsx`) in a folder → **Power Query From Folder** (new query per week: `0926`, `1031`), load to a tab named for the week. *(Power Query; a new query is built each week, guess — old one `0926` kept as connection only)*
2. Copy the PQ table to a temp sheet; add `Include` = `COUNTIF(Items!G:G, <UPC>)`; filter =1; paste into **MCX OH**; delete temp sheet. *(manual + formula)*
3. Clear **MCX Sales**. Open local copy of `2026_MPM Sales_Beauty_Fragrance_MCX` Access DB → MainMenu → ADDITIONAL QUERIES → **Promo S/T Report by Store_Item - MCX** (pre-filtered to promo items via a related promo-item table). Copy output → paste to MCX Sales; delete duplicated header row, unwrap. *(Access query + manual copy/paste)*
4. On Result_MCX helper cols AE:AF, paste GTIN+Fac from MCX Sales, append Style+Site from MCX OH; normalise leading zeros; **Remove Duplicates** (1918 removed / 3960 kept). *(manual)*
5. Paste the unique UPC/Store list into Y:Z; fill formulas: AA on-hand via SUMIFS on MCX OH, AB YTD sales (from MCX Sales, formula not seen), A:V descriptive columns via INDEX/MATCH to Items & Stores, SOLD/ON HAND/Sold+OH/Sell Through/Store+Summary. Fix column refs if MCX file layout changed. Trim #N/A tail rows. *(formula)*
6. Reconcile a total (307,038,204 "matches"). Copy A:V → paste into the final report's `data` tab below existing rows (after CGX). *(manual)*

**AAFES**
7. 1010data → Library → PromoST → Analyze → Export to Excel; save as `AAFES 2026-1031.xlsx` in the data folder. *(web export)*
8. In F26 Combine File - AAFES › Items, filter CRC = TBC; IFERROR(INDEX/MATCH) by UPC against the export to fill new CRCs. *(formula, manual paste-as-value presumably)*
9. In the export, add VLOOKUP of CRC Child to Items!I:I; filter non-#N/A (22,385 of 222,397 rows); remove ECOM locations by eye via Location Description filter. *(formula + manual filter)*
10. Paste filtered rows into **AAFES Data**; copy FAC + CRC Child to S:T; Remove Duplicates (key = store + CRC). *(manual)*
11. Filter EoP Store On Hand Units < 0 → set to 0. *(manual)*
12. Paste unique FAC/CRC into Result_AAFES Y:Z; fill formulas (Branch via Stores, Units/On hand via SUMIFS on AAFES Data); then copy to report `data` tab. *(formula + manual)*

---

## 4. Business rules / decisions / requirements
- Only items listed on the **Items** tab (Fall 2026 Allocation Sheet: Launches, Limited Editions, Gift Sets, Special Price Sets) are reported. Filtering key: UPC for MCX on-hands, CRC for AAFES.
- Store/item population = **union** of stores with sales and stores with on-hand ("stores that have had no sales but do have on-hands").
- AAFES key is **store + CRC**, not UPC (one CRC can have several UPCs; one record per CRC per store). Navy analogous with RIN ("one RIN with multiple UPCs").
- **Negative on-hands → 0** (AAFES). Negative sales are left as is (seen in Result_AAFES).
- Exclude e-commerce locations: AAFES ECOM locations; MCX locations **60001 and 70001** (done in session 1). Done by eye — no cross-reference list.
- If NEXCOM's latest week is flagged as bad on SPS, use the **prior week** (this week: NEX 2026-1024 instead of 1031).
- Sales are YTD from the fiscal-year start (AAFES 02/01/26–10/31/26; "FEB FORWARD" on MCX Sales). Completed weeks only.
- Databases are used from a **local downloaded copy**, not opened from SharePoint.
- MCX on-hand file structure can change without notice and breaks hard-coded column formulas — needs checking each week.
- AAFES and NEXCOM have no direct data connection; manual web download (subscriptions/email delivery possible on both sites).

---

## 5. Questions

Questions this note answered or raised are tracked in `../open-questions.md` (Q3, Q5, Q7, Q8, Q10, Q14, Q21, Q57, Q58), with the evidence. They are not repeated here.

### Couldn't read / not shown
- Access query grid, SQL, table names: not on screen (gap between `v2_00-05-10.jpg` and `v2_00-05-35.jpg`).
- Final form of the COUNTIF Include formula on Sheet1 (only partial `=countif(Items!G:G,Result_MCX!` / `=countif(Items!` seen, `v2_00-02-55.jpg`).
- Full folder path in PQ dialog truncated (`v2_00-00-15.jpg`); Power Query steps not opened.
- 1010data Export menu options (only the Export button, `v3_00-05-05.jpg`); supplier list truncated.
- Which ECOM locations were unticked (`v3_00-08-25.jpg` shows only the top of the list).
- Result_MCX AB formula and SOLD/ON HAND column formulas (R:U) not displayed in the formula bar.
