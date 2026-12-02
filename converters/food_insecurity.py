"""Feeding America Map the Meal Gap workbook -> standard CSV.

The workbook has a "County" sheet with one row per county and year for the whole
country. Columns are found by pattern, because the headers contain special characters
(for example "% FI <= SNAP Threshold"). Only Dallas County (FIPS 48113) is kept.
Rates are stored in the workbook as fractions (0.174) and written here as percentages
(17.4), as the original pipeline did.

Table written:
  county_annual   measures overall_rate, fi_persons, child_rate, fi_children,
                  snap_threshold, pct_fi_under_threshold, cost_per_meal, weekly_need

Each release covers several years, so if several workbooks are in the folder the last
one by filename is used and the others are logged as superseded.
"""
from __future__ import annotations

import re
from pathlib import Path

from .common import ConversionError, file_kind, row

SOURCE = "food_insecurity"
LABEL = "Map the Meal Gap workbook"
MERGE = "replace"                     # a new release replaces the whole file
COUNTY, COUNTY_NAME = "48113", "Dallas County"
# measure -> (pattern on the header, multiply by, decimals; None = leave as is)
COLUMNS = {
    "overall_rate": (r"^Overall Food Insecurity Rate$", 100, 1),
    "fi_persons": (r"Persons Overall", 1, 0),
    "child_rate": (r"^Child Food Insecurity Rate$", 100, 1),
    "fi_children": (r"Food Insecure Children$", 1, 0),
    "snap_threshold": (r"^SNAP Threshold$", 1, None),
    "pct_fi_under_threshold": (r"^% FI", 100, 1),          # the first "% FI" column is "at or below the threshold"
    "cost_per_meal": (r"Cost Per Meal", 1, 2),
    "weekly_need": (r"Weighted weekly", 1, None),
}


def _load(path: Path):
    """Return (header labels, data rows) from the County sheet, or (None, None)."""
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        name = next((n for n in wb.sheetnames if n.strip().lower() == "county"), None)
        if name is None:
            return None, None
        header, data = None, []
        for i, r in enumerate(wb[name].iter_rows(values_only=True)):
            if header is None:
                labels = [str(c).strip() if c is not None else "" for c in r]
                if "FIPS" in labels and "Year" in labels:
                    header = labels
                elif i > 10:
                    break
                continue
            data.append(r)
        return header, data
    finally:
        wb.close()


def looks_like(path: Path) -> bool:
    if file_kind(path) != "xlsx":
        return False
    try:
        header, _ = _load(path)
    except Exception:
        return False
    return header is not None and any(re.search(COLUMNS["overall_rate"][0], h) for h in header)


def convert_file(path: Path) -> list[dict]:
    header, data = _load(path)
    if header is None:
        raise ConversionError(f"{path.name}: could not find a 'County' sheet with FIPS and Year columns.")
    idx = {}
    for measure, (pattern, _, _) in COLUMNS.items():
        hit = next((i for i, h in enumerate(header) if re.search(pattern, h)), None)
        if hit is None:
            raise ConversionError(f"{path.name}: could not find the column for {measure} (looked for /{pattern}/). "
                                  f"The headers are: {', '.join(h for h in header if h)}")
        idx[measure] = hit
    i_fips, i_year = header.index("FIPS"), header.index("Year")
    out, years = [], set()
    for r in data:
        try:
            fips, year = f"{int(float(r[i_fips])):05d}", int(float(r[i_year]))
        except (TypeError, ValueError, IndexError):
            continue
        if fips != COUNTY:
            continue
        if year in years:
            raise ConversionError(f"{path.name}: {COUNTY_NAME} appears twice for {year}.")
        years.add(year)
        for measure, (_, mult, digits) in COLUMNS.items():
            try:
                v = float(r[idx[measure]]) * mult
            except (TypeError, ValueError):
                raise ConversionError(f"{path.name}: {COUNTY_NAME} {year} has no usable {measure} value "
                                      f"({r[idx[measure]]!r}).") from None
            if digits is not None:
                v = round(v, digits)
            out.append(row(SOURCE, "county_annual", COUNTY, COUNTY_NAME, str(year), f"{year}-01-01", "annual",
                           "", measure, v, path.name))
    if not out:
        raise ConversionError(f"{path.name}: no rows for {COUNTY_NAME} (FIPS {COUNTY}) were found.")
    return out


def convert(files: list[Path], log) -> list[dict]:
    books = []
    for path in files:
        if looks_like(path):
            books.append(path)
        else:
            log.add(SOURCE, path.name, "ignored", detail="not a Map the Meal Gap workbook")
    if not books:
        return []
    newest = sorted(books, key=lambda p: p.name)[-1]
    for b in books:
        if b != newest:
            log.add(SOURCE, b.name, "superseded", detail=f"a later workbook is present: {newest.name}")
    rows = convert_file(newest)
    years = sorted({r["period"] for r in rows})
    log.add(SOURCE, newest.name, "converted", "county_annual", len(rows), f"{years[0]} to {years[-1]}")
    return rows


def replaces(old: Path, new: Path) -> bool:
    return looks_like(old)
