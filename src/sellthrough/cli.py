"""Command line: `uv run sellthrough <command> [--config sellthrough.toml]`.

  masters   rebuild data/master/promo_items.xlsx and stores.xlsx from the Combine files and
            allocation sheets (one-time consolidation; afterwards promo_items.xlsx is edited by hand)
  build     read the raw retailer files and write the report's data tab:  <out>/data 2026-MMDD.xlsx
  report    generate the report workbook from that data tab, with last week's report as LAST REPORT:
            <out>/Promo Sell Through by Store 2026-MMDD.xlsx
  check     check a finished report: report-side checks, raw-file checks, and a reconciliation of
            the report's data tab against the raw files:  <out>/check 2026-MMDD.xlsx

Options:
  --week 2026-11-07   the week to run (also 2026-1107 or 1107); default: week_end in the config,
                      where "auto" means the last finished Saturday
  --only MCX CGX      only these retailers (outputs are named "... (MCX+CGX only)")
  --allow-missing     run even though some input files are missing (outputs are named
                      "... (incomplete)"); without it, a missing file stops the run

Before build, check and report, the tool lists every input file for the week and whether it
was found.
"""
from __future__ import annotations

import argparse
import datetime as dt
import importlib
import sys
import time

from openpyxl import Workbook

from . import config as config_mod
from .model import BRANCHES, Extract, Finding

_SOURCES = {"CGX": "cgx", "MCX": "mcx", "AAFES": "aafes", "NAVY": "navy"}


def _extract_all(cfg, only: list[str] | None = None) -> dict[str, Extract]:
    """Run each retailer's extractor. A failure in one retailer is reported, not fatal."""
    out = {}
    for branch in BRANCHES:
        if only and branch not in only:
            continue
        t = time.time()
        mod = importlib.import_module(f".sources.{_SOURCES[branch]}", __package__)
        try:
            out[branch] = mod.extract(cfg)
        except Exception as e:  # keep going so the other retailers still get built and checked
            out[branch] = Extract(branch, [], [Finding("ERROR", "extract.failed",
                                                       f"Could not read the {branch} files: {e}")])
        print(f"  read {branch}: {len(out[branch].rows):,} rows in {time.time() - t:.0f}s")
    return out


def _build(cfg, only=None):
    from .build import build
    from .masters import load_items, load_stores
    items = load_items(cfg.paths["items"])
    stores = load_stores(cfg.paths["stores"])
    print(f"  promo items: {len(items):,}   stores: {len(stores):,}")
    return build(cfg, _extract_all(cfg, only), items, stores, branches=only or BRANCHES)


def _print_totals(totals: dict):
    for b, t in totals.items():
        print(f"  {b:6} {t['rows']:7,} rows  {t['sold']:10,.0f} sold  {t['on_hand']:10,.0f} on hand")


def cmd_masters(cfg, args):
    from .masters import build_masters
    from .output import print_findings
    findings = build_masters(cfg)
    print(f"wrote {cfg.paths['items']}\nwrote {cfg.paths['stores']}")
    print_findings(findings)


def _only_suffix(only, incomplete: bool = False) -> str:
    """' (MCX only)' for a partial run and ' (incomplete)' for a run with missing inputs, so
    neither ever overwrites, or passes for, the full week's output files."""
    s = f" ({'+'.join(b for b in BRANCHES if b in only)} only)" if only else ""
    return s + (" (incomplete)" if incomplete else "")


def _preflight(cfg, args) -> int | None:
    """List the week's inputs. Returns an exit code if the run must stop, else None.

    Sets args.incomplete when the run goes ahead with missing files (--allow-missing)."""
    from .inputs import preflight, print_preflight
    missing = print_preflight(cfg, preflight(cfg, args.command, args.only))
    args.incomplete = bool(missing)
    print()
    if not missing:
        return None
    if args.allow_missing:
        print(f"Going ahead without {len(missing)} missing input(s) (--allow-missing); "
              f"output files are marked '(incomplete)'.", end="\n\n")
        return None
    print(f"Stopped: {len(missing)} input file(s) missing for the week ending {cfg.week_end:%m/%d}.")
    if cfg.week_source == "auto":
        print(f"The week was picked automatically (week_end = \"auto\"). For an earlier week, add "
              f"--week {cfg.week_end - dt.timedelta(days=7):%Y-%m-%d}.")
    have = [b for b in BRANCHES if not any(i.what.startswith(_INPUT_PREFIX[b]) for i in missing)]
    if have and len(have) < len(BRANCHES) and not args.only:
        print(f"To run the retailers whose files are all here: --only {' '.join(have)}")
    print("To run anyway with what is there: --allow-missing")
    return 2


# How preflight names each retailer's inputs (to suggest --only).
_INPUT_PREFIX = {"AAFES": "AAFES", "NAVY": "NEX", "MCX": "MCX", "CGX": "CGX"}


def cmd_build(cfg, args):
    from .output import print_findings, write_data, write_findings
    if (rc := _preflight(cfg, args)) is not None:
        return rc
    res = _build(cfg, args.only)
    out = cfg.out_dir()
    stem = f"{cfg.week_end.year}-{cfg.week}{_only_suffix(args.only, args.incomplete)}"
    data_path = out / f"data {stem}.xlsx"
    write_data(data_path, res.rows)
    wb = Workbook(); write_findings(wb.active, res.findings); wb.active.title = "Findings"
    find_path = out / f"build findings {stem}.xlsx"
    wb.save(find_path)
    _print_totals(res.totals)
    print(f"wrote {data_path}\nwrote {find_path}")
    print_findings(res.findings)


def cmd_check(cfg, args):
    from .checks.report import check_report
    from .diff import compare, findings_from, read_report_data, write_diff_sheets
    from .output import print_findings, write_findings
    if (rc := _preflight(cfg, args)) is not None:
        return rc
    report = cfg.paths["report"]
    print(f"checking {report.name}")
    findings = list(check_report(cfg))          # report-side checks (layout, LAST REPORT, ...)
    res = _build(cfg, args.only)                 # raw-file checks + an independent rebuild
    findings += res.findings
    report_rows = read_report_data(report)
    if args.only:  # compare only the retailers that were rebuilt, or the rest all look missing
        report_rows = [r for r in report_rows if str(r["Branch"]).strip().upper() in args.only]
    cmp = compare(res.rows, report_rows)
    findings += findings_from(cmp, report.name)  # report data tab vs raw files, per branch
    wb = Workbook(); write_findings(wb.active, findings); wb.active.title = "Findings"
    write_diff_sheets(wb, cmp)
    path = cfg.out_dir() / f"check {_check_name(report)}{_only_suffix(args.only, args.incomplete)}.xlsx"
    wb.save(path)
    print(f"wrote {path}")
    print_findings(findings)
    return 1 if any(f.level == "ERROR" for f in findings) else 0


def _check_name(report: Path) -> str:
    """The part of the report's name after 'Promo Sell Through by Store ', e.g. '2026-1114' or
    '2026-1114_MCX Update', so a re-issued report gets its own check file. Other names: the stem."""
    prefix = "promo sell through by store "
    stem = report.stem
    return stem[len(prefix):].strip() if stem.casefold().startswith(prefix) else stem


def cmd_report(cfg, args):
    from .masters import load_items, load_stores
    from .output import print_findings, write_findings
    from .report_gen import generate
    from .report_io import read_data
    if args.only:
        print("report builds the whole workbook; --only is not supported here.", file=sys.stderr)
        return 2
    if (rc := _preflight(cfg, args)) is not None:
        return rc
    stem = f"{cfg.week_end.year}-{cfg.week}"
    out = cfg.out_dir()
    data_path = out / f"data {stem}.xlsx"
    if not data_path.exists():
        print(f"{data_path} not found. Run `sellthrough build` for this week first.", file=sys.stderr)
        return 2
    data = read_data(data_path)
    items = load_items(cfg.paths["items"])
    stores = load_stores(cfg.paths["stores"])
    report_path = out / f"Promo Sell Through by Store {stem}.xlsx"
    findings = generate(cfg, data, items, stores, report_path, cfg.paths.get("previous_report"))
    wb = Workbook(); write_findings(wb.active, findings); wb.active.title = "Findings"
    find_path = out / f"report findings {stem}.xlsx"
    wb.save(find_path)
    print(f"  {len(data):,} data rows")
    print(f"wrote {report_path}\nwrote {find_path}")
    print_findings(findings)
    return 1 if any(f.level == "ERROR" for f in findings) else 0


def main(argv=None) -> int:
    # Windows consoles default to cp1252; never let a stray character in a message crash a run.
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except AttributeError:
            pass
    p = argparse.ArgumentParser(prog="sellthrough", description=__doc__,
                                formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("command", choices=["masters", "build", "report", "check"])
    p.add_argument("--config", default="sellthrough.toml")
    p.add_argument("--only", nargs="*", choices=list(BRANCHES), help="limit to these retailers")
    p.add_argument("--week", help="week end to run: 2026-11-07, 2026-1107 or 1107 (default: the config's week_end)")
    p.add_argument("--allow-missing", action="store_true",
                   help="run even if input files are missing; outputs are marked (incomplete)")
    args = p.parse_args(argv)
    args.incomplete = False
    try:
        cfg = config_mod.load(args.config, week=args.week)
    except ValueError as e:
        print(e, file=sys.stderr)
        return 2
    try:
        rc = {"masters": cmd_masters, "build": cmd_build, "report": cmd_report,
              "check": cmd_check}[args.command](cfg, args)
    except PermissionError as e:
        # Almost always an output workbook left open in Excel, which locks the file on Windows.
        name = e.filename or "an output file"
        print(f"\nCan't write {name}.\nIf it is open in Excel, close it and run the command again.",
              file=sys.stderr)
        return 2
    return rc or 0


if __name__ == "__main__":
    sys.exit(main())
