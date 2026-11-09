# Notes index

## Where things stand (2026-11-09)

Discovery is done: the process is mapped from the calls (Nov 4–5) and checked against one real week of files (`data/snapshot-1031/`). The 10/31 published report has several errors (FN E1–E9); Patrick is telling Jennifer on 11/9.

Next phase: automation. Starting points:
- **What to build:** `files/findings-1031.md` → "What this means for the build" (checks first; one item master; one store master; generated LAST REPORT). The per-retailer transform spec is `sell-through-overview.md` §4; the output spec for the report is `files/final-report.md` §2.
- **Test case:** rebuild the 10/31 `data` tab from the raw files in `data/snapshot-1031/raw/` and diff it against the four `Result_*` tabs in `combine/`. Differences should be explained by the known errors (E1–E9), not new ones.
- **Undecided, and it shapes the design:** where the tooling runs and who maintains it (Q20), the minimum first win (Q19), and whether contracts allow cloud/AI processing of the data (Q4). Until Q4 is answered, keep everything local.

- `sell-through-overview.md`: start here. Purpose, retailers, data-flow map, the common transform, fragile points, glossary, locations.
- `open-questions.md`: **every** question for Jennifer, open or answered, with the evidence for each answer. The only place questions live; other notes link to it by number (Q7).
- `corporate-files.md`: where each real file lives on SharePoint, and how to copy safely.
- `files/`: analysis of the real files (10/31 week snapshot). **Start with `files/findings-1031.md`**: errors found in the published report, and what the files settled. Details: `combine-and-access.md`, `final-report.md`, `reference-and-allocation.md`, `raw-inputs.md`.
- `timeline/`: per-segment call timelines with verbatim formulas, headers, paths and frame references.
  - `v1-a_0000-0030.md`: CGX intake, Working file, `data lw oh only`, allocation sheets
  - `v1-b_0030-0110.md`: allocation sheets/FAB, Items tab, promo lookup, pivot → Sheet1 → Combine
  - `v1-c_0110-end.md`: Result_CGX, report Save-As, MCX Power Query, Access DBs, field report, store photos
  - `v2-v3a_session2-part1.md`: MCX sales from Access, Result_MCX, 1010data/AAFES, SPS/NEXCOM
  - `v3b_session2-part2.md`: Navy combine, final report tabs, variance check, cleanup, distribution
