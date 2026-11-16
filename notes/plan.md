# Automation plan: Promo Sell-Through

What we're building, in what order, and where it stands. Questions for Jennifer live only in `open-questions.md` and are linked here by number. How to run the tool is in `docs/runbook.md`.

## Status (2026-11-16)

A local Python tool (`src/sellthrough/`, run configs `sellthrough*.toml`) builds the `data` tab of `Promo Sell Through by Store <date>.xlsx` from the raw retailer files, generates the report workbook (without pivots), and checks a finished report. Each run finds its input files from the week date and stops if one is missing (`sellthrough-sharepoint.toml`). Tested on one past week (`data/snapshot-1031/`); the 11/07 pilot is waiting on input files (Phases, below). All of it is committed on `main` (merged 2026-11-16). No automated regression tests yet: the 10/31 results are checked by hand.

## Build steps

Numbered as first proposed on 2026-11-09.

| Step | What | Status |
|---|---|---|
| 0 | Rebuild the 10/31 `data` tab from `data/snapshot-1031/raw/` and diff it against `Promo Sell Through by Store 2026-1031.xlsx › data` | **Done.** CGX and MCX match exactly; AAFES and NAVY differ only by known errors E2 and E10 (`1031-files/findings-1031.md`). `uv run sellthrough check` repeats the diff every week. |
| 1 | Weekly checks: raw-file checks (`build`) and report checks (`check`) | **Done.** `check` flags all of E1–E10 on 10/31. |
| 2 | Builder for AAFES and NAVY | **Done** (`sources/aafes.py`, `sources/navy.py`). |
| 3 | Builder for MCX: vendor on-hand files by header name; sales from `2026_MPM Sales_Beauty_Fragrance_MCX.accdb` through our own SQL | **Done** (`sources/mcx.py`). No longer depends on the shared "select" tables (E6). |
| 4 | Builder for CGX | **Partly.** `source = "working"` reads `CGX YTD 2026 Working.xlsx`, which Jennifer still maintains by hand (see "Manual steps left"). `source = "weekly"` reads the weekly CGX files directly; all 2026 files (weeks 1–39 and the month-end files, all three naming schemes) are copied to `data/cgx-weekly-2026/`. Tested 2026-11-12 on 10/31 (`sellthrough-1031-cgx-weekly.toml`): same 691 rows and on-hand as `working`, sold 1,649 vs 1,650 (Q74). Whether the Working file can be dropped: Q73. |
| 5 | Generate the report workbook: grid tabs, and the LAST REPORT block filled from last week's saved output | **Built 2026-11-12, without pivots.** `uv run sellthrough report` (`src/sellthrough/report_gen.py`) writes `Promo Sell Through by Store <year>-<MMDD>.xlsx` from `data <year>-<MMDD>.xlsx`: SETS / LTD ED / LAUNCH / data / Clinique Sets / Estee Lauder Sets, same formulas as Jennifer's, each saved with its value. Decided with Patrick: store rows = every master store plus any in data, same rows on every tab; column groups from `promo_items.xlsx` Summary / Summary Tab (Total groups and drilldowns in `[report]` of the config); LAST REPORT matched by tab and group name. Tested on 10/31 (`sellthrough-1031-generated.toml`): every VALIDATE TRUE, LAST REPORT = 10/10's same-tab subtotals, `check` finds no report-side errors, and Excel opens it and recalculates to the same values. Differences from Jennifer's 10/31 are all explained: NAVY (E2), CL BAR SOAP (E10), LUXE CGX +6 (stores CGX-101/222), COTY total +3 (E11), BRAYE (E4). Layout changes for Jennifer: Q75. **Still to do:** pivots, carried over from last week's report and repointed at the new data (Q29 first: are they used?). Cleanup added the same day: `[report] cleanup = "hide"` hides all-zero store rows and column groups per tab, by the rules in `docs/runbook.md` › Cleanup rules (Q76 to confirm them). Removes the paste into `data`, the F9 recalculation, and the LAST REPORT copy-paste that caused E1. |
| — | One config for every week | **Done 2026-11-16.** File names are filled in from the week date (`src/sellthrough/inputs.py`); `sellthrough-sharepoint.toml` reads the SharePoint folders with `week_end = "auto"` or `--week`. Every run first lists the week's inputs and stops if one is missing (`--allow-missing` overrides and marks outputs "(incomplete)"). Tested on a fake folder tree, on the 11/07 snapshot (MCX-only build unchanged: 4,002 rows, 8,864 sold), on 10/31 (`check` unchanged), and as an input listing only against SharePoint for 10/31 (all found) and 11/07 (same 5 missing as found by hand). Removes the weekly path edits in the config. |
| Later | One promo master and one store master | **Done early** (Q5): `data/master/promo_items.xlsx`, `data/master/stores.xlsx`, edited by hand from now on. |
| Later | Scheduled downloads from 1010data (AAFES) and SPS (NEX) (Q21) | Not started. Changes how Jennifer works, so needs her buy-in. |

## Manual steps left, and which step removes each

| Manual step today | Removed by |
|---|---|
| Downloading `AAFES <date>.xlsx` from 1010data and `NEX <date>.xlsx` from SPS | Later: scheduled downloads (Q21) |
| Getting the MCX vendor files (Kathy) and the weekly import into `2026_MPM Sales_Beauty_Fragrance_MCX.accdb` | Nothing planned yet. Depends on Q65 (who loads Access, and how) and Q56/Q57 (when the files are complete). |
| Appending each weekly CGX file to `CGX YTD 2026 Working.xlsx` | Step 4, `source = "weekly"`, once a full year of weekly CGX files is kept in one folder |
| Pasting `data <year>-<MMDD>.xlsx` into the report's `data` tab and pressing F9 | Step 5 |
| Pasting last week's subtotals into the LAST REPORT block of each grid tab | Step 5 |
| Cleanup (hiding zero rows and empty groups) and distribution | Not planned yet. Could follow step 5; needs Jennifer's description of who gets the report and how. |

## Phases

1. **Pilot, week ending 2026-11-07.** Patrick copies that week's raw files (the specific files only, per `corporate-files.md`) into `data/snapshot-1107/`, writes a config pointing at them, and runs `build` and `check`. If Jennifer's own 11/07 report is out, `check` runs against it too. Output stays local to Patrick. He shows Jennifer the findings and the reconcile sheets.
   - **Status 2026-11-12: waiting on inputs.** Copied into `data/snapshot-1107/`: the 24 MCX vendor files (from `2026 On Hands\MCX\11-November\`, no `1107\` subfolder; Clinique's file is misspelled `ELC Clinque 2026-1107.xlsx`), `2026_MPM Sales_Beauty_Fragrance_MCX.accdb` (week 11/01–11/07 loaded), `CGX YTD 2026 Working.xlsx` (still ends at week 39), and `NEX 2026-1024.xlsx` (newest NEX, two weeks behind). Not on SharePoint yet: `AAFES 2026-1107.xlsx`, `NEX 2026-1031.xlsx`, the three `Wk#40 Sales Reports 2026_ …` CGX files, and `Promo Sell Through by Store 2026-1107.xlsx`. Config: `sellthrough-1107.toml`.
   - MCX-only build run (`build --only MCX`): 4,002 rows, 8,864 sold (10/31: 8,204), 31,183 on hand. Findings as on 10/31: Parlux date range (E7, Q25) and 175 promo items missing from the Access master (E5, Q24).
   - Code changes made on the way (committed): `mcx.file_run_date`, a new check in `sources/mcx.py` that reads the run date from the vendor file's last row (on-hand is as of the run date; `mcx.file_period` stays an ERROR, with a message saying whether on-hand is current). `sources/cgx.py`: reads all three 2026 CGX file-naming schemes, skips "do not use" files, and leaves the "Var% to LY" columns out of the Total-row check; tested in step 4 above.
   - To finish: when the missing files land, copy them, run the full `build` (CGX in both `working` and `weekly` mode; if they agree, make `weekly` the default) and `check` against Jennifer's 11/07 report.
2. **Parallel runs, 1–2 weeks.** Jennifer runs the tool herself alongside her manual process, using `docs/runbook.md` and a config with the real paths. Any difference between her `data` tab and the tool's is either a known error or a gap in the tool to fix.
3. **Cut-over.** Jennifer stops using the four `F26 Combine File - *` workbooks and pastes `data <year>-<MMDD>.xlsx` instead. Needs her rulings on the policy settings first (Q8, Q23, Q27, Q34, Q66, Q71).
4. **Step 5:** generated report workbook.
5. **Later:** step 4 `weekly` mode for real, scheduled downloads, cleanup/distribution.

## Needed from Jennifer

- Before cut-over: rulings on the policy settings (Q8, Q23, Q27, Q34, Q66, Q71).
- Before scheduling anything: Q56/Q57 (when the MCX files are complete), Q61 (is the report really weekly), Q65 (MCX Access load).
- Before anything hosted or AI-assisted: Q4 (data-sharing terms). Until then everything stays local.
