# Notes index

## Where things stand

Discovery is done: the process is mapped from the calls (Nov 4–5) and checked against one real week of files (`data/snapshot-1031/`); the errors found in the published 10/31 report are in `1031-files/findings-1031.md` (E1–E11).

The automation's status (the `src/sellthrough/` tool, the 11/07 pilot, what's left) lives only in `plan.md` › Status and Phases; how to run the tool is in `../docs/runbook.md`. Until Q4 is answered, keep everything local.

- `plan.md`: the automation plan and its status.
- `sell-through-overview.md`: start here. Purpose, retailers, data-flow map, the common transform, fragile points, glossary, locations.
- `open-questions.md`: **every** question for Jennifer, open or answered, with the evidence for each answer. The only place questions live; other notes link to it by number (Q7).
- `corporate-files.md`: where each real file lives on SharePoint, and how to copy safely.
- `1031-files/`: analysis of the real files (10/31 week snapshot). **Start with `1031-files/findings-1031.md`**: errors found in the published report, and what the files settled. Details: `combine-and-access.md`, `final-report.md`, `reference-and-allocation.md`, `raw-inputs.md`.
- `1114-files/findings-1114.md`: the 11/14 pilot, our build and generated report compared with Jennifer's 11/14 report.
- `access-migration.md`: side job, moving the retail sales Access databases to Azure SQL (Option B) or leaving them as they are. Questions Q84–Q87, Q89–Q91.
- `timeline/`: per-segment call timelines with verbatim formulas, headers, paths and frame references.
  - `v1-a_0000-0030.md`: CGX intake, Working file, `data lw oh only`, allocation sheets
  - `v1-b_0030-0110.md`: allocation sheets/FAB, Items tab, promo lookup, pivot → Sheet1 → Combine
  - `v1-c_0110-end.md`: Result_CGX, report Save-As, MCX Power Query, Access DBs, field report, store photos
  - `v2-v3a_session2-part1.md`: MCX sales from Access, Result_MCX, 1010data/AAFES, SPS/NEXCOM
  - `v3b_session2-part2.md`: Navy combine, final report tabs, variance check, cleanup, distribution
  - `v4_2026-12-04.md`: 11/14 build findings reviewed with Jennifer; Access → Azure SQL; Claude access
