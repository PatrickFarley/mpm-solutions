# Findings: week of 11/14/2026 (pilot)

Our build of the 11/14 `data` tab and generated report, compared with Jennifer's `Promo Sell Through by Store 2026-1114_MCX Update.xlsx` (saved 11/23, the corrected version of `Promo Sell Through by Store 2026-1114.xlsx` from 11/19). Done 2026-12-03 from `data/snapshot-1114/` with `sellthrough-1114.toml`. Questions raised here are Q77–Q81 in `open-questions.md`.

## Inputs

- Copied 2026-11-18 and 2026-12-03 into `data/snapshot-1114/` (list in `plan.md` › Phases). `AAFES 2026-1114.xlsx` was re-saved on SharePoint 11/18 23:51 (+92 bytes); the 11/17 copy is in `raw/aafes-navy/superseded/`. Rebuilt with the new one: AAFES totals unchanged (23,037 rows / 84,436 sold / 160,596 OH).
- `2026_MPM Sales_Beauty_Fragrance_MCX.accdb` copied again 2026-12-03 (saved 12/03 09:01, weeks after 11/14 now loaded; the tool counts sales only through the week end, `sources/mcx.py`). The 11/17 copy is in `access/superseded/`. MCX totals unchanged (10,249 sold / 30,162 OH); promo items missing from the Access master fell from 171 to 152.
- New file on SharePoint: `zField do not publish\data\MCX On Hands 2026-1114.xlsx` (11/18 23:49). It is a Power Query combine of the 24 MCX vendor files (tab `1114`, 92,308 rows, columns as in the vendor files plus `Source.Name`). Its rows and Qty on Hand match our copies of the vendor files exactly, file by file (92,019 data rows, 179,334 on hand). Structure dump: `data/snapshot-1114/_structure/mcx-onhands-1114.md`.
- NEX: still only `NEX 2026-1024.xlsx` (3 weeks behind) in both her report and ours.

## Her two versions

The "MCX Update" (11/23) differs from the 11/19 original only by: 4 AAFES rows that were `#N/A` in Branch are now AAFES (4 sold / 6 OH, stores 1011957 and 1363207, which our build flags as not on `stores.xlsx`), and 76 more MCX rows with no sold or on hand. Totals otherwise identical. What the "MCX Update" was meant to fix: Q80.

## Totals: her `data` tab vs our build

| Retailer | Hers rows / sold / OH | Ours rows / sold / OH | Ours − hers |
|---|---|---|---|
| AAFES | 23,293 / 86,748 / 162,213 | 23,037 / 84,436 / 160,596 | −2,312 / −1,617 |
| CGX | 775 / 1,944 / 4,960 | 723 / 1,927 / 4,651 | −17 / −309 |
| MCX | 4,219 / 10,097 / 17,203 | 4,013 / 10,249 / 30,162 | +152 / +12,959 |
| NAVY | 5,819 / 22,660 / 45,408 | 5,847 / 22,858 / 45,640 | +198 / +232 |

Source: `data/out/1114/check Update.xlsx` › Reconcile by branch, Row differences. (That file name was a tool bug, fixed 2026-12-03: `check` now writes `check 2026-1114_MCX Update.xlsx`.)

## Why they differ

1. **MCX on-hand missing in her report for five vendors (her error).** On every row from the HFC, Landing International, Moroccanoil, Shiseido and Dior vendor files, her ON HAND is 0 where the 11/14 vendor file has stock: HFC 1,466 rows / 9,418 units, Landing International 515 / 3,828, Moroccanoil 109 / 992, Shiseido 54 / 335, Dior 17 / 106. About 14,700 units, which is the MCX on-hand gap. Checked row by row against the vendor files (our value = the file's Qty on Hand, keyed on Style). Her own `MCX On Hands 2026-1114.xlsx` has these rows, so they are lost between that combine and her `data` tab. Affects most Coty, K-Beauty, Kylie, Philosophy, Moroccanoil and Gucci/Marc Jacobs/CK columns on SETS, LTD ED and LAUNCH. Q77.
2. **Promo items she added after 10/31 (gap in our master).** Most AAFES and all CGX rows that are only in her report are UPCs not on `data/master/promo_items.xlsx`: new Coty Special Price Sets UPCs (AAFES −1,498 sold / −1,127 OH), 3B Sets M/W (−772 sold), Peace Out, Kylie Cosmetics Sets (−448 OH), an Estee Lauder set (887167793866, −106 sold), and on CGX several Clinique and Parlux sets. Our master is frozen at 10/31; her Items list is not. Q78.
3. **Known errors on her side, fixed in ours:** NAVY +198 / +232 and AAFES CL BAR SOAP +164 / +54 are the rows her Items `TBC` keys miss (E10, Q66). NAVY is otherwise identical to `NEX 2026-1024.xlsx`, so E2 (stale NAVY) is fixed in her 11/14 report.
4. **Smaller:** MCX sold +152 in ours (Clinique Sets +67, Marc Jacobs Daisy Murakami +35, NEST and Parlux), probably sales loaded into Access after she ran her report; 208 MCX rows only in hers (1,434 OH, mostly new items as in 2, plus 69 rows whose key we can't find in the 11/14 vendor files); Kylie 17 sold under Kylie Fragrance Sets in hers vs Kylie Cosmetics Sets in ours (a Summary change on her Items); `NEST Sets` column only in hers.

## Her report's own checks (`check` on her file)

- **LAST REPORT block not updated (E1 again).** On LTD ED and LAUNCH it is identical to the block in the 10/31 report, still dated 10/10. On SETS it still holds LAUNCH numbers (e.g. "3B Sets M" shows 673 / 1,061, which is AG Cloud Aurora on 10/10 LAUNCH). So every "TW vs LW" row in her 11/14 report compares with 10/10, and on SETS with the wrong tab. Q79.
- VALIDATE FALSE for Clinique Sets, Estee Lauder Sets, LUXE Brands Sets, Sol de Janeiro Sets (SETS) and SDJ Men's Mists (LAUNCH): stores with data but no row on the tab (1011957, 1363207, 20, CGX-101, CGX-222). Q31.
- Clinique Sets / Estee Lauder Sets tabs still dated 10/10, and short by 85 / 131 sold (stores not listed). Q31.
- Summaries `SHI FRAGRANCE SETS M/W` no longer match the SETS headers `Shiseido Fragrance Sets M/W` (0 units today); `ESCADA YUM ME` has no column (0 units). BRAYE: her header is now `K-Beauty BRAYE` again and matches (E4 fixed).
- Pivots read `data!A1:V34100`, 7 rows short of the data tab (Q29).

## After updating our master lists (2026-12-03)

Patrick asked to bring `promo_items.xlsx` and `stores.xlsx` in line with hers: 61 new items and 19 Summary changes from `F26 Combine Items - All.xlsx` (Q78), the Issey Miyake sets filed under `SHISEIDO FRAGRANCE SETS M/W` (Q82), and AAFES stores 1011957 and 1363207. Rebuilt, regenerated and re-checked (`data/out/1114/check 2026-1114_MCX Update.xlsx`):

| Retailer | Ours rows / sold / OH | Ours − hers |
|---|---|---|
| AAFES | 23,477 / 86,912 / 162,392 | +164 / +179 |
| CGX | 788 / 2,061 / 5,013 | +117 / +53 |
| MCX | 4,179 / 10,510 / 31,154 | +413 / +13,951 |
| NAVY | 5,862 / 22,879 / 45,679 | +219 / +271 |

- AAFES: no rows left that only she has. What remains is CL BAR SOAP (E10, +164 sold) and 57 rows with +125 on hand.
- CGX: now **higher** in ours, all on the new items (Sol de Janeiro Cheirosa Cuties set 810196848306 +39 sold, Escada Yum Me +29, Coty Special Price sets, 3B, Parlux). Her `data` tab has these rows but with fewer units sold, and the same on hand. Cause not known yet (her CGX combine not opened).
- NAVY: E10 (Sol de Janeiro set, +198 / +232) plus 15 rows of new NEST items that her report doesn't have.
- MCX: still cause 1 (five vendors' on-hand missing in hers). Sold +413: new items plus the later Access load.
- Promo items with no record in the MCX Access master rose from 152 to 192 (the new items).

## Our generated report vs hers, by grid

`data/out/1114/Promo Sell Through by Store 2026-1114.xlsx` (LAST REPORT from the 10/31 report) vs hers, group by group (Branch subtotals): SETS 2 of 28 groups equal, LTD ED 8 of 15, LAUNCH 20 of 64. Every difference traces to causes 1–4 above. Script: compares `report_io.read_grid` Branch bands (scratch, not kept).

## Reviewed with Jennifer (2026-12-04), and what we found after

On the call Patrick walked her through `data/out/1114/build findings 2026-1114.xlsx`; what she said, row by row, is in `timeline/v4_2026-12-04.md`. What it means, checked afterwards (2026-12-11):

**CGX: moving the month-end files to a subfolder doesn't fix E3, and turns off the checks that find it.**
- E3 is in the weekly file itself: `Wk#39 Sales Reports 2026_ EL-2.xlsx` holds weeks 36–39 (1,095 units, not about 290). It is still in `Retailer_CG\`, and `CGX YTD 2026 Working.xlsx` still carries it as week 39. Moving the month-end files changes neither (Q34).
- On 12/09 she moved them to `Retailer_CG\Month-End\` (30 files, `Wk1-4 … Sales by Store 2026.xlsx` through `WK#40-43 SALES REPORT 2026- … .xlsx`). The `do not use` file and an old `Wk21 EL-2 Sales by Store 2026.xlsx` went to `Retailer_CG\Old\`.
- The tool reads only the top of `cgx_weekly_dir` (`scan_folder`, `os.listdir`). In `weekly` mode YTD doesn't change, since month-end files are never summed (`lines_from_weekly`). But `cgx.eom_copy`, `cgx.ly_ratio` and `cgx.eom_reconcile` compare weeks against the month-end files, so against SharePoint they'd now find nothing to compare, and E3 would go unflagged. The local snapshots keep all files in one folder, so tests are unaffected. Proposed (code change, needs Patrick's OK): also read `Month-End\` for those checks.
- Her rule for a month-end that differs from its weeks (add the difference to the month's last week, Q74) also needs the month-end files if `weekly` mode is to reproduce it.

**MCX: Parlux's sales in the MCX Access database have been the same week since July (Q88).**
- In our 12/03 copy of `2026_MPM Sales_Beauty_Fragrance_MCX.accdb`, Parlux (Factory `PARLUX`) has exactly 39 units sold in every week from 7/12–7/18 through 11/22–11/28. That is 20 weeks, each the same 32 store × item rows with the same units as 6/28–7/04, which is the date range saved in every `Parlux <date>.xlsx` (E7). Earlier weeks vary (31–108 units). Check: per-week units, rows with sales, and units weighted by store number and by item code all match 6/28–7/04 exactly (scratch query through `sources/mcx.py` `_run_dao`, not kept).
- So the vendor files are what gets loaded into Access (Q65), and Parlux's MCX sales since July are a copy of one June week, not real. On the call Jennifer spoke of it as one bad 11/14 file; Patrick believes she knows it goes back to July (Q88). On-hand is fine (run date current).
- In the 11/14 build, MCX Parlux promo shows Cloudar 0 sold against 148 on hand (AAFES: 390 sold), Parlux Sets M 44 and Sets W 38 sold. Those MCX sold figures can't be trusted until the weeks are reloaded.
- A replacement `Parlux 2026-1114.xlsx` hadn't come by 12/11. The later files (`11-November\1121\`, `1128\`, `12-December\1205\`) were each saved on a Tuesday at about 12:20, which looks automated, so each week's file arrives on schedule, probably with the same saved range.

**Row 10, RIN 20228645:** both UPCs are the same item, the Sol de Janeiro Cheirosa Cuties travel set (VSNs SJ99081700 / SJ99091300), both in `SOL DE JANEIRO SETS` on `promo_items.xlsx`. NAVY sales all land on `810196847385`; the SETS grid is right. Since 12/15 (`build.py` `_index_items`, Patrick's OK) `build.duplicate_item_key` is an INFO that says so when every item on the key shares a Summary, and stays a WARN otherwise. 11/14 rebuilt into a scratch folder: `data 2026-1114.xlsx` identical, findings unchanged apart from this line.

**Row 12, NAVY lag:** she knows; NEXCOM is having reporting problems. Still no NEX file newer than `NEX 2026-1024.xlsx` on SharePoint (12/11).
