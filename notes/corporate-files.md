# Corporate files map (sell-through)

Root (read-only, synced SharePoint, Files On-Demand): `F:\OneDrive - Military Prestige Marketing\MPM Corporate - Documents\` Below, `B&F` = `SP_BeautyFragrance\2026\`. Listed 2026-11-07.

Local copies of the 10/31 week live in `data/snapshot-1031/` (copied 2026-11-07). Structure dumps are in `data/snapshot-1031/_structure/`.

| What | Where (under B&F) | Snapshot |
|---|---|---|
| Combine files (AAFES, CGX, MCX, NAVY) | `2026 Field\zField do not publish\Combine\F26 Combine File - *.xlsx` (older versions in `Combine\Old\`) | `combine/` |
| Final report, dated weekly copies | `2026 Field\zField do not publish\Promo Sell Through by Store 2026-MMDD.xlsx` (from 0221 onward; May–June copies carry the suffix "- MCX 0502") | `report/` (1010, 1031) |
| Templates? | same folder: `1_Promo Sell Through by Store 2026_MMDD.xlsx` (34 MB), `2_… 2025_MMDD for publish.xlsx`, `Book3.xlsx` | not copied |
| Items/stores master | `2026 Field\zField do not publish\0_Items_Stores.xlsx` (last modified Apr 30) | `reference/` |
| Jennifer's checklist | `2026 Field\zField do not publish\pull retailer files.txt`: "pull retailer files / xref to items_stores file / export each branch separately / create formulas / copy and paste as values" | `reference/` |
| AAFES + Navy raw downloads | `2026 Field\zField do not publish\data\AAFES 2026-1031.xlsx`, `NEX 2026-1024.xlsx` | `raw/aafes-navy/` |
| CGX emailed files | `2026 Retail Sales\Retailer_CG\Wk#NN Sales Reports 2026_ {MPM,EL-1,EL-2}.xlsx` plus month-end `Wk#36-39 …` | `raw/cgx/` (Wk#39 and Wk#36-39) |
| CGX working file | `2026 Retail Sales\Retailer_CG\Working\CGX YTD 2026 Working.xlsx` (151 MB) | `raw/cgx/` |
| CGX team report | `2026 Retail Sales\Retailer_CG\2026 CGX YTD.xlsx` (56 MB) | not copied |
| MCX on-hand vendor files | `2026 On Hands\MCX\10-October\1031\*.xlsx` (24 files, one folder per week) | `raw/mcx-oh-1031/` |
| Access DBs | `2026 Retail Sales\z_Databases\2026_MPM Sales_Beauty_Fragrance.accdb` (889 MB, AAFES+Navy) and `…_MCX.accdb` (83 MB) | MCX DB in `access/` |
| Access load templates | `2026 Retail Sales\zDatabases Working - do not copy to Field Site\{AAFES,NAVY} Load Template*.xlsx` | not copied |
| Allocation sheets | `2026 Allocation Files\Allocation Sheets\Fall\` (ELC_F26, FAB_Promo_F26_Sell-In, HFC_Prestige_F26, Order Flow_FAB Promo_F26, Shiseido Cosmetics/Fragrance_F26). Edited daily | `allocation/` |
| Report distribution list | `2026 Retail Sales\MPM Report Distribution.xlsx` | `reference/` |
| Other | `2026 Retail Sales\{Retailer_VCS, Weekly Reports, Item Pivots, Special Reports}`, `2026 Gift Set Liability\` | not copied |

## Handling
- Reading a file downloads it. Copy specific files with `cp -p` into a snapshot folder and work from the copy.
- Never open the `.accdb` files in place. Access creates a `.laccdb` lock file next to the database, which is a write to SharePoint. Copy first, then query the copy read-only (32-bit DAO; only 32-bit Access drivers are installed).
