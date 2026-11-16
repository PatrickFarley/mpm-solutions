# Promo Sell-Through tool: runbook

For whoever runs the weekly Promo Sell-Through report. It covers setting the tool up on a new PC, the weekly run, and what to do with the results. Status (2026-11-09): tested on the 10/31 week only, against local copies of that week's files.

## What the tool does

- `build` reads the raw retailer files (AAFES, NEX, MCX, CGX) and writes the report's `data` tab as its own workbook. It replaces the four `F26 Combine File - *` workbooks.
- `check` looks over a finished report before it goes out. It runs report-side checks (wrong LAST REPORT tab, renamed Summary values, duplicate rows, stale pivots, missing stores, and so on), the raw-file checks, and a comparison of the report's `data` tab with a fresh rebuild from the raw files. It writes one workbook listing everything it found, worst first.
- `report` generates the report workbook (SETS, LTD ED, LAUNCH, data, Clinique Sets, Estee Lauder Sets) from `build`'s data file and last week's report. Column groups come from `promo_items.xlsx`; store rows from `stores.xlsx` plus any store with data. The 'Total' groups, the two per-item tabs and the cleanup switch are set in `[report]` of `sellthrough.toml`.
- `masters` was a one-time step. It merged the four Items tabs and four Stores tabs into `promo_items.xlsx` and `stores.xlsx`. **From now on those two files are the master lists, edited by hand.** Running `masters` again would overwrite your edits.

## One-time setup on a new PC

1. Install **uv** (it installs Python for you). In PowerShell: `powershell -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.ps1 | iex"`, then close and reopen PowerShell.
2. Copy the tool folder (the one holding `pyproject.toml` and `sellthrough.toml`) to the PC.
3. In that folder, run `uv sync`. It downloads Python and the two libraries the tool needs. This takes about a minute the first time.
4. The MCX step reads the MCX Access database through the 32-bit Access engine that comes with Office. Nothing extra is needed if Access opens the database on this PC. If MCX fails with an error mentioning `DAO.DBEngine.120` or `Add-Type`, the Office database engine is missing or blocked; ask IT.
5. Put `promo_items.xlsx` and `stores.xlsx` where `sellthrough.toml` expects them (`[paths] items` and `stores`).

## Each week

1. Collect the raw files as today: the AAFES download from 1010data, the NEX download from SPS, the CGX files (saved by Power Automate), the MCX vendor files (Kathy), and the weekly MCX load into Access.
2. Nothing to edit. `sellthrough-sharepoint.toml` reads the synced SharePoint folders and finds each file from the week date: `AAFES 2026-1107.xlsx`, the newest `NEX …` file (its date sets the NAVY week), the MCX vendor files (the `1107\` subfolder, or the files dated `2026-1107` in `11-November\`), the `Wk#40 …` CGX files, and the newest earlier report as last week's. The week is the last finished Saturday; for another week add `--week 2026-11-07` (or `--week 1107`) to any command below.
   - Before reading anything, the tool lists every input file as `ok`, `check` (found, but look: NEX more than a week behind, the MCX `.accdb` not changed since the week ended, `CGX YTD 2026 Working.xlsx` older than the newest CGX weekly file) or `MISSING`. That includes an MCX vendor that had a file last week and has none this week.
   - If anything is `MISSING`, the run stops and says which retailers are complete (`--only …`). `--allow-missing` runs anyway; its output files are named `… (incomplete).xlsx` so they can't be mistaken for the full week.
3. Build the data tab: `uv run sellthrough build --config sellthrough-sharepoint.toml`. It prints totals per retailer and writes `data <year>-<MMDD>.xlsx` plus `build findings <year>-<MMDD>.xlsx` to the output folder.
4. Generate the report: `uv run sellthrough report`. It writes `Promo Sell Through by Store <year>-<MMDD>.xlsx` to the output folder, built from that `data` file, with each grid's LAST REPORT block taken from `previous_report` (last week's report, matched by tab and column name). Numbers are filled in already; nothing to paste and no F9. It also writes `report findings <year>-<MMDD>.xlsx` (columns gone since last week, stores not on `stores.xlsx`, grid totals that don't match the data tab). The generated file has no pivot tabs yet.
   - The old way still works: paste the `data` rows into the report's `data` tab and press F9 (that workbook is in manual calc).
5. Before sending, check the finished report: `uv run sellthrough check`. Open `check <year>-<MMDD>.xlsx`, Findings sheet:
   - **ERROR**: a number in the report is wrong. Fix it before sending, or know why it is acceptable.
   - **WARN**: look at it; some are known and accepted (e.g. "NAVY data is a week behind").
   - **INFO**: background (rows dropped, negatives zeroed, totals).
   - The "Reconcile by branch" sheet shows each retailer's report totals against the raw files. "Row differences" lists every store × item that differs.

## Keeping the master lists

- **New promo item:** add one row to `promo_items.xlsx` › Items. Type UPC, RIN and CRC as text so leading zeros stay (`020714612221`). Use `TBC` for a number you don't have yet. The `Summary` text must match a column header in the report exactly (apart from upper/lower case), or the item's sales won't show in the grids; `check` warns when they don't match.
- **Item no longer wanted:** set `Active` to `N`. Don't delete the row.
- **Candidates sheet:** promo items on the allocation sheets that aren't on Items. To add one, copy its details to Items and give it a Summary.
- **New store:** add a row to `stores.xlsx` › Stores (Branch, Store, Store Name, Region, ELC Region). `build` warns when a store with promo activity is missing (`build.store_not_on_list`). Non-stores (DCs, ECOMM returns centers) are listed with `Include = N`.

## Settings that change the numbers

In `sellthrough.toml` under `[policy.<retailer>]`. They are set to copy what the 10/31 report did, and each one is an open question (see `notes/open-questions.md`):

- `zero_negative_on_hand`: negative on-hand counts as 0 (Q8). On for all retailers except NAVY.
- `drop_zero_rows`: drop store × item rows with 0 sold and 0 on hand (Q27). Off for AAFES and NAVY.
- MCX `include_january`: count January 2026 sales in YTD (Q23).
- CGX `source`: `working` reads the CGX YTD working file; `weekly` reads the weekly CGX files directly, once a full year of them is in one folder.
- CGX `fix_eom_as_weekly`: when a weekly CGX file is really a month-end file, rebuild that week from the month-end file (Q34).

## Cleanup rules

What `sellthrough report` hides when `[report] cleanup = "hide"` in `sellthrough.toml` (set `"none"` to show everything). This list is the master copy of the rules; the code (`src/sellthrough/report_gen.py`) follows it. Nothing is deleted: hidden rows and columns still count in every subtotal and check, and Format › Unhide brings them back.

1. **Each tab on its own.** A store or column hidden on one tab can still show on another (Q76).
2. **Store rows:** hidden when every Sold and On Hand cell in the row is 0 on that tab.
3. **Column groups:** hidden when the group's grand total Sold and On Hand are both 0. A "Total" group (e.g. `3B Sets Total`) follows the same rule.
4. **The row-total helper column** at the right of each grid is hidden.
5. **Clinique Sets / Estee Lauder Sets:** the same rules, with one item's Sold | On Hand pair in place of a column group.
6. **Never hidden:** the two header rows, the RBM and Branch subtotals, the check rows (VALIDATE), the LAST REPORT block, and the TW vs LW rows.

`report findings <year>-<MMDD>.xlsx` lists how many rows and groups were hidden on each tab (`report.cleanup`).

## If something fails

- A retailer that can't be read is reported as `extract.failed` with the reason; the other retailers still run.
- "Can't write … If it is open in Excel, close it": an output workbook from an earlier run is open. Close it and run again.
- To re-run one retailer after fixing its file: `uv run sellthrough build --only MCX` (or `check --only MCX`). A partial run writes separate files named `… (MCX only).xlsx`, so it never replaces the full week's `data` file, and `check --only` compares only that retailer.
- "column … not found": the retailer changed a column name. The tool reads columns by name, so the name in the code (`src/sellthrough/sources/<retailer>.py`) needs updating.
- MCX: the tool copies the `.accdb` to a temporary folder before reading it, so it never locks the shared database.

## For a maintainer

Code is in `src/sellthrough/` (see `__init__.py` for the module map). Each retailer's reader is `sources/<retailer>.py`, returning raw rows plus file checks. `build.py` applies the common rules, `checks/report.py` the report checks, `diff.py` the comparison. The 10/31 snapshot in `data/snapshot-1031/` is the test case. A rebuild of it should match the published report exactly for CGX and MCX. AAFES and NAVY should differ only by known errors E2 and E10 (`notes/1031-files/findings-1031.md`).
