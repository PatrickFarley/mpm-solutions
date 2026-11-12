# Findings from the real files: week of 10/31/2026

Summary of `notes/1031-files/{combine-and-access, final-report, reference-and-allocation, raw-inputs}.md`, which hold the evidence and cell references. Built from the local snapshot `data/snapshot-1031/` on 2026-11-07. Items marked ✔ were re-checked independently in the main session, not just reported by an agent.

## Errors in the published 10/31 report

| # | What | Effect | Where it happens |
|---|---|---|---|
| E1 ✔ | The SETS tab's **LAST REPORT block was pasted from the 10/10 LAUNCH tab**, not 10/10 SETS (13/15 rows match LAUNCH exactly, 0 match SETS) | Every SETS "TW vs LW" comparison is wrong. The Kylie "drop" 1,666 → 873 is this error; the real figure rose, 692 → 873 | Manual copy of last week's block |
| E2 ✔ | **NAVY data is mostly from the 10/10 report.** All 5,486 NAVY store×item rows the two reports share have identical SOLD/ON HAND. Only 167 rows are new (10/24), and they overwrote rows instead of being added | NAVY YTD sold shows 16,997, but NEX 10/24 says 22,660. 158 duplicate keys; 3B NAVY sets fall to 0; 326 store×item pairs missing | `F26 Combine File - NAVY` › `Result_NAVY!Y:AB` (pasted key/value block) |
| E3 ✔ (file) | **CGX EL-2 week 39 file holds the whole month (Wk#36-39).** It is identical to the month-end file except the title. Loaded as week 39 on top of weeks 36–38 | CGX EL-2 brands (Clinique, Too Faced, Tom Ford, Jo Malone, Origins, Aveda, Bumble, Kilian, 3B) YTD overstated ~805 units / ~$33k (agent figure) | CGX's emailed file, then `CGX YTD 2026 Working` Data tab. Probably a CGX export mistake |
| E4 | **K-Beauty BRAYE renamed** to "K-Beauty - BRAYE" in Items, but the LAUNCH column header wasn't changed | 468 rows / 589 units sold count nowhere. VALIDATE still shows TRUE because it keys on the same header | Grids filter on exact Summary text |
| E5 | **MCX sales can't come back for 178 of the 639 promo items**, because they have no Access master-item record on MasterEAN (INNER JOIN). 52 of them have MCX on-hand (812 units) and show SOLD 0. All 6 Kylie Special Price Sets GTINs are among the 178 | MCX sell-through understated for the 52 stocked items. Kylie's MCX 0 is probably real: those items have no MCX on-hand either | Access `Master Items Table AAFES` |
| E6 | MCX "SOLD" includes January (all 43 weeks selected), though `MCX Sales!N1` says "FEB FORWARD" | +152 of 8,204 units | Access `Date Select Table AAFES` |
| E7 | MCX Parlux on-hand file is for Jun 28 – Jul 4 | Parlux MCX on-hand is 4 months stale | Vendor file in `On Hands\MCX\…\1031` |
| E8 | Clinique / Estee Lauder Sets tabs: as-of date left at 10/10, and store lists are shorter than SETS | Weeks-to-Christmas off by 3. Totals 60 / 18 units short | Typed constants |
| E9 | Pivot tabs last refreshed 10/1, on a fixed range `data!A1:V28440` | Pivots show 59k units sold against 96k in the data tab. "NA, PIVOT ONLY" items are effectively unreported | Pivot cache |
| E10 ✔ | **Promo items with a `TBC` CRC or RIN on Items lose their AAFES / NAVY rows**, though the allocation sheets already have the number (40 CRCs in `ELC_F26`, 4 RINs in `FAB_Promo_F26_Sell-In`) | 48 AAFES rows (160 sold, 55 OH) and 28 NAVY rows (198 sold, 232 OH) missing. Found by the builder: with keys filled in `promo_items.xlsx`, AAFES and NAVY otherwise match the combine files exactly (Q66) | Items tab key columns |
| E11 | **A store row's Total-group cells are typed `0` instead of the formula**: `Promo Sell Through by Store 2026-1031.xlsx › SETS!W236:X236` (COTY SETS - TOTAL, store 1066101) hold 0 where Coty Sets M + W give 3 sold | COTY SETS - TOTAL, AAFES: 2,774 sold instead of 2,777. Found 2026-11-12 by comparing with the generated report; `check` doesn't look for overwritten formulas | Grid formulas overwritten by hand |

Jennifer's week-over-week check caught the symptom of E1 (Kylie) and probably E2 ("navy delta ≈0"). It can't catch E3–E7, because those change last week and this week the same way, or hit columns the check doesn't key on.

## How it actually works (what the files settled)
- **Grid formulas:** `=SUMIFS(data!$R:$R, data!$D:$D, $C3, data!$P:$P, F$1)`, i.e. Store + **Summary** (not Summary Tab).
  - So a Summary that appears on two tabs (MOROCCANOIL SETS) is counted on both.
  - Store lists are typed and differ by tab: 264 / 254 / 260 stores.
- **Report workbook is saved in manual calc mode.** The values were correct this week only because someone recalculated.
- **Promo list:** the combine `Items` tabs (639 UPCs, four drifting copies) and the Access `Current_PromoST_ItemList_Tbl` are the same list.
  - `0_Items_Stores.xlsx` is the stale Spring list.
  - Items is a hand-picked subset of the allocation sheets: 98% of Items appear there; 71% of promo-typed allocation items made it into Items.
  - Summary Tab could be derived (~93%); Summary (113 hand-made group names) could not.
- **The Result_* tabs have no hand overrides.** Each formula column follows one pattern. All manual risk is in pasting raw tabs and the pasted key/value blocks.
- **MCX vendor files share one layout** (header row 11; Qty on Hand = A, Site = O, Style = Q, Bar Code ID = R).
  - Each has a footer with row count and total quantity, usable as a checksum.
  - The 11/5 SUMIFS break came from the switch away from the old report format, not from a vendor changing a file.
- **Keys rely on Excel's loose matching:** number-as-text (`01100` = `1100`), and MCX Style not always `00`+UPC. A rebuild must normalize keys explicitly.
- **DCs / ECOM:**
  - NAVY DCs are stores ≥ 9000 (9830, 9840, 9950, 9990, 9991). "OTHER" is a lat/long filler, not a region.
  - AAFES ECOM is FAC 10131xx. MCX DCs are 60001 / 70001.
  - CGX-902 and NAVY 781 (online) are kept, labeled ECOM.
- **Negative on-hand exists for every retailer.** It is zeroed for AAFES and CGX, but not for NAVY (35 rows).
- **Silent drops:** 31 AAFES locations and 15 NEX stores are missing from the Stores tabs, and 24 MCX stores are hard-listed in Access. A store missing from these lists disappears without warning.
- **Distribution:** the full report goes to 24 internal MPM/field people, no vendors. A separate "ELC Sets" report goes to 5 people.
- **VCS** is not in the report. Allocation sheets show VCS allocations on 29 promo items.

## What this means for the build
1. The highest-value automation is the **checks**, not only the assembly. Every error above could be caught mechanically:
   - reconcile each branch's totals to the raw file
   - compare a weekly file against its month-end file
   - flag stale dates (file date vs content date)
   - flag duplicate keys
   - flag Summary values with no grid column
   - flag promo items missing from the Access master list
   - flag "last report" values that don't come from the same tab
2. Parse by header name, never by column letter; each source has a built-in checksum (MCX footer, CGX Total row 4, AAFES Overview date range).
3. Generate the LAST REPORT columns from last week's stored output, not by copy-paste.
4. One promo master list, with Summary as a maintained mapping; candidates from the allocation sheets, approved by Jennifer.
5. One store master for all retailers, keyed on Branch + Store (today each combine file has its own forked `Stores` copy, and lookups match on store number alone, which is safe only because the retailers' store-number formats don't overlap: AAFES 7 digits, NAVY 2–3, MCX 4–5, CGX `CGX-` prefix). A store added once is then known everywhere. The grid tabs' store rows should come from this master plus the stores that actually appear in `data`, not from typed lists (today 264 / 254 / 260 rows per tab, missing CGX-101 and CGX-222).
