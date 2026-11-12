# Notes index

## Where things stand (2026-11-09)

Discovery is done: the process is mapped from the calls (Nov 4–5) and checked against one real week of files (`data/snapshot-1031/`). The 10/31 published report has several errors (FN E1–E9); Patrick is telling Jennifer on 11/9.

Automation, first pass built 2026-11-09: a local Python tool (`src/sellthrough/`, run with `uv run sellthrough masters|build|check`; settings in `sellthrough.toml`; how to run it in `docs/runbook.md`). Jennifer runs it herself (Q20).
- **Masters:** one consolidated promo list and one store list in `data/master/` (Q5), built from the four Combine copies plus allocation-sheet key fills. From now on they are edited by hand.
- **Test result (10/31):** rebuilt from the raw files, CGX and MCX match the published report exactly; AAFES and NAVY differ only by known errors (E2 stale NAVY, E10 TBC keys). `check` flags every one of E1–E10. E3, E5, E6 and E7 show up as raw-file findings (`cgx.eom_copy`, `mcx.item_not_in_access_master`, `mcx.date_select` (INFO), `mcx.file_period`); E10 shows as the reconcile difference.
- **Next:** see `plan.md` (build steps, manual steps left, phases, what's needed from Jennifer). Until Q4 is answered, keep everything local.

- `plan.md`: the automation plan and its status.
- `sell-through-overview.md`: start here. Purpose, retailers, data-flow map, the common transform, fragile points, glossary, locations.
- `open-questions.md`: **every** question for Jennifer, open or answered, with the evidence for each answer. The only place questions live; other notes link to it by number (Q7).
- `corporate-files.md`: where each real file lives on SharePoint, and how to copy safely.
- `1031-files/`: analysis of the real files (10/31 week snapshot). **Start with `1031-files/findings-1031.md`**: errors found in the published report, and what the files settled. Details: `combine-and-access.md`, `final-report.md`, `reference-and-allocation.md`, `raw-inputs.md`.
- `timeline/`: per-segment call timelines with verbatim formulas, headers, paths and frame references.
  - `v1-a_0000-0030.md`: CGX intake, Working file, `data lw oh only`, allocation sheets
  - `v1-b_0030-0110.md`: allocation sheets/FAB, Items tab, promo lookup, pivot → Sheet1 → Combine
  - `v1-c_0110-end.md`: Result_CGX, report Save-As, MCX Power Query, Access DBs, field report, store photos
  - `v2-v3a_session2-part1.md`: MCX sales from Access, Result_MCX, 1010data/AAFES, SPS/NEXCOM
  - `v3b_session2-part2.md`: Navy combine, final report tabs, variance check, cleanup, distribution
