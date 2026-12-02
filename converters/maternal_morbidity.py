"""DFWHC / PCCI severe maternal morbidity workbook -> standard CSV.

The workbook's summary sheet is a pivot-table printout, not a clean table: title rows
sit above the header, the year appears only on the first month of each block, and
"2020 Total" rows are mixed in. This converter finds the header row by its labels,
on whichever sheet holds it, and writes one row per month.

Table written:
  county_monthly   measures deliveries, any_soc   (Dallas County = ZIP codes beginning 75)

If several workbooks are in the folder, the last one by filename is used (the files
are dated, e.g. "20260716 - ..."), and the others are logged as superseded.
"""
from __future__ import annotations

from pathlib import Path

from .common import ConversionError, file_kind, row

SOURCE = "maternal_morbidity"
GEOGRAPHY_ID, GEOGRAPHY = "48113", "Dallas County"
MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]


def _find_summary(path: Path):
    """Locate the sheet and header row holding 'Sum of IsDelivery'. Returns (rows, header index)."""
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        for ws in wb.worksheets:
            rows = []
            for i, r in enumerate(ws.iter_rows(values_only=True)):
                rows.append(list(r))
                if i > 400:                       # the summary sheet is small; skip the big data sheets
                    break
            for i, r in enumerate(rows[:40]):
                if any(isinstance(c, str) and "Sum of IsDelivery" in c for c in r):
                    return rows, i
    finally:
        wb.close()
    return None, None


def looks_like_workbook(path: Path) -> bool:
    if file_kind(path) != "xlsx":
        return False
    try:
        rows, hdr = _find_summary(path)
    except Exception:
        return False
    return hdr is not None


def convert_file(path: Path) -> list[dict]:
    rows, hdr = _find_summary(path)
    if hdr is None:
        raise ConversionError(f"{path.name}: could not find the 'Sum of IsDelivery' header on any sheet.")
    labels = [str(c) if c is not None else "" for c in rows[hdr]]

    def col(test, what):
        hits = [i for i, lab in enumerate(labels) if test(lab)]
        if not hits:
            raise ConversionError(f"{path.name}: could not find the {what} column. Header row is: "
                                  + ", ".join(lab for lab in labels if lab))
        return hits[0]

    c_year = col(lambda s: s.startswith("Years"), "year")
    c_month = col(lambda s: s.startswith("Months"), "month")
    c_deliv = col(lambda s: "IsDelivery" in s, "deliveries")
    c_soc = col(lambda s: "any_SOC" in s, "any_SOC")

    out, year, sums, totals = [], None, {}, {}
    for r in rows[hdr + 1:]:
        if len(r) <= max(c_year, c_month, c_deliv, c_soc):
            continue
        y = str(r[c_year]).strip() if r[c_year] is not None else ""
        if y.endswith("Total") and y[:4].isdigit():            # "2020 Total": kept only to check the sums
            totals[int(y[:4])] = (r[c_deliv], r[c_soc])
            continue
        if y[:4].isdigit() and len(y) == 4:
            year = int(y)
        month = str(r[c_month]).strip() if r[c_month] is not None else ""
        if year is None or month not in MONTHS:
            continue
        deliveries, soc = r[c_deliv], r[c_soc]
        if not isinstance(deliveries, (int, float)) or not isinstance(soc, (int, float)):
            raise ConversionError(f"{path.name}: {month} {year} has a non-numeric count "
                                  f"(deliveries={deliveries!r}, any_SOC={soc!r}).")
        m = MONTHS.index(month) + 1
        base = (SOURCE, "county_monthly", GEOGRAPHY_ID, GEOGRAPHY, f"{year}-{m:02d}", f"{year}-{m:02d}-01", "monthly", "")
        out.append(row(*base, "deliveries", deliveries, path.name))
        out.append(row(*base, "any_soc", soc, path.name))
        d, s = sums.get(year, (0, 0))
        sums[year] = (d + deliveries, s + soc)

    if len(out) < 24:
        raise ConversionError(f"{path.name}: only {len(out) // 2} monthly rows were read; expected at least 12.")
    for y, (td, ts) in totals.items():                          # the workbook's own totals must agree
        if y in sums and (round(sums[y][0]) != round(td) or round(sums[y][1]) != round(ts)):
            raise ConversionError(f"{path.name}: the months for {y} add to {sums[y][0]:.0f} deliveries and "
                                  f"{sums[y][1]:.0f} with complications, but the workbook's '{y} Total' row "
                                  f"says {td} and {ts}.")
    return out


def convert(files: list[Path], log) -> list[dict]:
    books = []
    for path in files:
        if looks_like_workbook(path):
            books.append(path)
        else:
            log.add(SOURCE, path.name, "ignored", detail="not a severe maternal morbidity workbook")
    if not books:
        return []
    newest = sorted(books, key=lambda p: p.name)[-1]
    for b in books:
        if b != newest:
            log.add(SOURCE, b.name, "superseded", detail=f"a later workbook is present: {newest.name}")
    rows = convert_file(newest)
    periods = sorted({r["period"] for r in rows})
    log.add(SOURCE, newest.name, "converted", "county_monthly", len(rows), f"{periods[0]} to {periods[-1]}")
    return rows
