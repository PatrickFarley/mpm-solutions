# MPM Solutions

Consulting project: automating recurring processes at **Military Prestige Marketing (MPM)**, which
represents ~20 cosmetics/fragrance manufacturers to the 5 military-exchange retailers.
First job: the weekly **Promo Sell-Through** report that Jennifer Consavage builds.

## Rules
- `mpm.md - Shortcut.lnk` points to Patrick's Obsidian note `E:\OneDrive\obsidian-vault\Default\notes\career\mpm\mpm.md`.
  **Read it, never edit it.** Our own notes live in `notes/`.
- Retail data is under contract with providers (1010data, SPS Commerce, retailers). Treat real data
  files as confidential; don't send them to outside services without Patrick's say-so.
- **Corporate files are read-only for us:** `F:\OneDrive - Military Prestige Marketing\MPM Corporate - Documents\`
  (synced SharePoint, Files On-Demand). An Edit deny rule is in `.claude/settings.json`, but it doesn't cover Bash, so
  never write, move, rename or delete there by any means. Don't recursively search or open files broadly; opening a file
  triggers its download. Go after specific files. `notes/corporate-files.md` maps where things are.
- At v3 ~00:32 Jennifer opens her password-protected `Contacts 2026-0202` workbook, which has a "Logins" tab. The sampled
  frames show only the password prompt and a blank tab (checked 2026-11-09); the video between samples wasn't checked.
  Never transcribe logins/passwords from frames or video into notes.
- **Don't change the tool's code (`src/sellthrough/`) without asking Patrick first.** Notes and docs are fine to edit.
- **Commit only when Patrick asks.** Before committing, make a new branch if you're on `main`.
- Ask before deleting anything, including our own outputs in `data/out/`.
- Where to start: for the tool and the current status, `notes/plan.md` (Status, build steps, phases, what's left) and `docs/runbook.md` (how to run it). For the process itself, `notes/README.md` → `notes/sell-through-overview.md`. Frame-image reads hit a request limit at ~45 per agent; pick frames at screen changes rather than reading all of them.

## Talking about files
- Always name files in full, in chat and in notes: `Promo Sell Through by Store 2026-1031.xlsx › SETS!B298`, not "the report" or "SETS!B298". Same for inputs (`Parlux 2026-1031.xlsx`, not "the MCX on-hand file") and outputs (`data 2026-1031.xlsx`). Give the folder too when it isn't obvious.

## Writing notes
- Markdown: one paragraph / list item per line, no hard wraps. `tools/unwrap_md.py <files>` fixes wrapped files.
- **One home for questions:** every question (open, partly answered or answered) lives only in `notes/open-questions.md`, numbered. Other notes never keep their own question lists or "questions answered" sections; they link by number ("see Q7") and keep only analysis. A new question goes straight into `open-questions.md` (new number at the end of the fitting section); an answer goes there too, with its evidence. Tell subagents this in their briefs.
- Answering: move the question, with its number, to the **Answered** section at the bottom (kept in number order), and write the answer on the same line after `**Answer:**`. No strikethrough. Partly answered: leave it in its section and append `**Partly:**` with what's known. End each entry with `*Source:*` (file/section/cell the answer came from) and, where useful, `*Raised in:*`. Never delete or renumber questions.
- More generally, avoid duplicate content across notes: state a fact once and point to it.

## Working with the real files
- Parse by header name, not column letter. Normalize keys (UPC/Style/Site as digit strings, leading zeros stripped).
  Excel's SUMIFS matches `01100` to `1100`, and an exact match won't.
- The report workbook is saved in manual calc mode; cached values are only as fresh as the last recalculation.
- Access: copy the `.accdb` first, then query it with 32-bit DAO (only 32-bit drivers are installed).

## Layout
- `MPM Corporate - Shortcut.lnk` — Windows shortcut to the corporate SharePoint folder (for Patrick; read-only rules above apply).
- `meetings/*.mp4`, `meetings/*.vtt` — recordings of Jennifer's walkthrough (Nov 4–5 2026). Video 2+3 are one session split in two. Video 4 (`Python script + questions…`, 2026-12-04) is the 11/14 findings review and the database-migration talk.
- `meetings/transcripts/v{1,2,3,4}.md` — condensed transcripts (`tools/vtt_to_text.py`).
- `meetings/frames/v{1,2,3}/` — screen-share frames, deduped, named `v1_HH-MM-SS.jpg` by video time; `index.csv` per folder
  (`tools/sample_frames.py`). Frame at time T = last file with timestamp <= T.
- `notes/` — our working notes: automation plan and status, timelines per session, data-flow map, glossary, open questions.
- `data/snapshot-1031/` — local read-only copies of one week's real files (confidential). `_structure/` holds dumps
  from `tools/inspect_xlsx.py` and the Access DB structure. Never edit these copies; treat them as the test case.
- `notes/corporate-files.md` — where each file lives on SharePoint; `notes/1031-files/` — analysis of the real files.
- `data/snapshot-1107/` — the 11/07 pilot week, partly copied (what's missing: `notes/plan.md` › Phases). Same rules as snapshot-1031.
- `data/master/` — `promo_items.xlsx` and `stores.xlsx`, the master lists, edited by hand (never regenerate with `masters`).
- `data/out/<MMDD>[-variant]/` — tool outputs (data tab, findings, generated reports, check workbooks).
- `tools/` — one-off discovery scripts. Run Python with `uv run` (scripts carry inline deps).
- `src/sellthrough/` — the Promo Sell-Through tool (`uv run sellthrough build|report|check|masters`); module map in `__init__.py`. `docs/runbook.md` — how to run it.
- Run configs (`--config`): `sellthrough.toml` = the 10/31 test case (the regression baseline); `sellthrough-1107.toml` = the 11/07 pilot snapshot; `sellthrough-1031-cgx-weekly.toml` / `sellthrough-1031-generated.toml` = 10/31 tests of CGX weekly mode and the generated report; `sellthrough-sharepoint.toml` = the weekly run against SharePoint (read only; file names from the week date, `--week`).

## Environment
- Windows; Bash tool is Git Bash. ffmpeg is on PATH.
- On this PC the 32-bit Access engine refuses `SELECT INTO [Text;…]` exports. Dump Access data with DAO `GetRows`, as `src/sellthrough/sources/mcx_access_dump.ps1` does.
- The Bash tool wraps commands in `eval '...'`, so backticks inside a heredoc or sed script get executed as command substitution (once this sourced the .vtt files as scripts). For text containing backticks, use the Edit/Write tools or a script file, not inline bash. Non-ASCII characters (`–`, `§`) in an inline command also make the wrapper fail; put them in a script file written with Write.
