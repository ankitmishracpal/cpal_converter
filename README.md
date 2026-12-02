# CPAL data converter (cpal_converter)

Turns raw data files, in whatever format they arrive, into plain CSVs that all share one layout.
It works by itself. It does not need R, the dashboard or any other CPAL code.

## What it converts

| Source | Raw format | The CSV holds |
|---|---|---|
| CDC WONDER | Tab-separated text exports with a notes section, sometimes named `.xls` | Births by year and category for seven tables (gestational age, birth weight, delivery method, prenatal care, teen births) |
| Maternal morbidity | DFWHC/PCCI Excel workbook with a pivot-table summary sheet | Deliveries and deliveries with a severe complication, by month |
| Texas HHS SNAP | Excel workbooks, one tab per month (two layouts) | Households, people, children and under-5s on SNAP, by Dallas County tract and month, plus county totals |
| Map the Meal Gap | Feeding America workbook ("County" sheet) | Dallas County food insecurity rates, counts and meal costs, by year |
| Dallas Police crime | Shapefiles (the `.dbf` holds the records) | Violent crimes and victim rows by quarter, plus victim rows for every offense |

Files are recognized by what is inside them. Filenames and extensions do not matter.

## Setup (once)

- Python 3.9 or newer.
- The `openpyxl` package: `pip install -r requirements.txt`.

## Two ways to use it

### The window: pick files by hand

Double-click `convert_app.bat`.

1. **Browse for files.** Choose one or more raw files. Each is listed with what it was detected
   as. Files it cannot use are shown in red with the reason.
2. **Choose where to save.** The output folder starts on `standard/` inside this folder.
3. **Convert.** The CSVs are written and the results are listed in the window.

Things it does for you:
- Updating one CDC WONDER table keeps the other tables already in `cdc_wonder.csv`.
- With the box ticked, the raw file is also filed in `raw/<source>/` and the file it replaces is
  moved to `raw/<source>/_replaced/`, so the folder method below gives the same result later.
- It will not overwrite a CSV in the output folder that is not in the standard layout.

### The folder: convert everything at once

1. Drop the raw files, exactly as delivered, into `raw/<source>/`:
   `raw/cdc_wonder/`, `raw/maternal_morbidity/`, `raw/hhs_snap/`, `raw/food_insecurity/`,
   `raw/dpd_crime/` (year subfolders are fine).
2. Double-click `convert.bat`, or run `python convert.py`.
3. Read the summary. Results are in `standard/<source>.csv`. Every file handled is recorded in
   `standard/conversion_log.csv`.

How several files for one source are treated:
- **SNAP:** every workbook is used. A month found in two workbooks stops the run.
- **Map the Meal Gap:** the last workbook by filename is used, since each release covers several years.
- **Maternal morbidity:** the newest file by name is used, and each year's months must add up to
  the workbook's own total row.
- **Crime:** all files are checked together (offense names, dates, city, no incident in two files).
  Any failure stops the run and lists every problem.

## The standard layout

Every CSV has the same columns:

`source, table, geography_id, geography, period, period_start, frequency, category, measure, value, source_file`

A period is a year (`2024`), a month (`2026-04`) or a quarter (`2026Q2`).

The converter only reshapes. It does not calculate rates. If a file's layout has changed, it
stops, names the file and the problem, and leaves that source's CSV as it was.

## Files

```
convert_app.py / .bat     the window
convert.py / convert.bat  convert everything in raw/
converters/               one converter per source, plus the shared layout
raw/<source>/             drop folders for raw files (created when first needed)
standard/                 the CSVs and conversion_log.csv
check_converted.py        CPAL only: compare the CSVs with the old pipeline's outputs in ../_output
tests/                    python tests/test_convert.py, test_convert_app.py, test_convert_more.py
```

## Use with the CPAL dashboard

When this folder sits beside `cpal_etl`, the dashboard pipeline reads the CSVs from
`cpal_converter/standard/` (set under `paths: standard` in `cpal_etl/config/settings.yaml`).
The order is: convert here, then run `refresh.bat` in `cpal_etl`.

## Sharing it

Share the code only: `convert.py`, `convert.bat`, `convert_app.py`, `convert_app.bat`,
`converters/`, `requirements.txt`, `README.md` and, if wanted, `tests/`. Leave out `raw/` and
`standard/`, which hold CPAL's data files.
