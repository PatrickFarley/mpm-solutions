"""Promo Sell-Through report builder and checks for Military Prestige Marketing.

Layout:
  keys.py      key normalization (UPC/CRC/RIN/store), shared by everything
  xl.py        read a sheet into dicts by header name (never by column letter)
  model.py     shared dataclasses: SourceRow, Extract, Finding, Item, Store
  config.py    loads sellthrough.toml (paths + per-retailer policies)
  inputs.py    fills file names in from the week date; lists the week's inputs, found or missing
  masters.py   load / build the consolidated promo item list and store list
  sources/     one extractor per retailer: raw files -> Extract
  build.py     Extracts + masters -> report `data` rows
  diff.py      compare built rows with a published report
  checks/      report-side checks (step 1)
  report_gen.py  generate the report workbook from the data tab (step 5)
  report_io.py   read a finished report (grids, drilldowns, data tab) by its labels
  cli.py       `uv run sellthrough <command>`
"""
