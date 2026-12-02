"""Texas HHS SNAP census-tract workbooks -> standard CSV.

HHS has used two workbook layouts, and this reads both:
  - one workbook with several month tabs named like "202510"
  - one workbook per month with a tab like "202601census" (plus "...zip" and "Notes"
    tabs, which are ignored), extra columns mid-table, and "Total Members" in place
    of "Total Individuals"
The header row is found by looking for "Census Tract #", and columns are matched by
name, so position changes do not matter. Files cover all of Texas; only Dallas County
tracts (48113...) are kept. Footer rows ("Unknown", "Total") are dropped.

Tables written (measures households, people, children, under5; children = ages 0-17):
  tract_monthly    one row per tract, month and measure
  county_monthly   the Dallas County total of those tracts

Every workbook in the folder is used. A month found in two workbooks stops the run.
"""
from __future__ import annotations

import re
from pathlib import Path

from .common import ConversionError, file_kind, row

SOURCE = "hhs_snap"
LABEL = "Texas HHS SNAP tract workbook"
MERGE = "period"                      # new months replace the same months, other months are kept
COUNTY, COUNTY_NAME = "48113", "Dallas County"
MONTH_TAB = re.compile(r"^(20\d{2})(\d{2})(census)?$")
WANT = {                              # our name -> accepted header labels (lower case, single spaces)
    "geoid": ["census tract #"],
    "households": ["total households"],
    "people": ["total members", "total individuals"],
    "under5": ["under 5"],
    "age5_17": ["5 - 17"],
}
MEASURES = ["households", "people", "children", "under5"]


def _norm(x) -> str:
    return re.sub(r"\s+", " ", str(x)).strip().lower() if x is not None else ""


def _open(path: Path):
    import openpyxl
    return openpyxl.load_workbook(path, read_only=True, data_only=True)


def months(path: Path) -> set[str]:
    """The months a workbook holds, from its tab names, as '2026-04'."""
    wb = _open(path)
    try:
        return {f"{m.group(1)}-{m.group(2)}" for m in map(MONTH_TAB.match, wb.sheetnames) if m}
    finally:
        wb.close()


def looks_like(path: Path) -> bool:
    if file_kind(path) != "xlsx":
        return False
    try:
        wb = _open(path)
    except Exception:
        return False
    try:
        tabs = [n for n in wb.sheetnames if MONTH_TAB.match(n)]
        if not tabs:
            return False
        for i, r in enumerate(wb[tabs[0]].iter_rows(values_only=True)):
            if "census tract #" in [_norm(c) for c in r]:
                return True
            if i > 15:
                break
        return False
    finally:
        wb.close()


def _number(v):
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(",", ""))
    except ValueError:
        return None


def _read_tab(ws, tab: str, path: Path) -> dict[str, dict[str, float]]:
    """{tract geoid: {measure: value}} for Dallas County tracts on one month tab."""
    idx, out = None, {}
    for i, r in enumerate(ws.iter_rows(values_only=True)):
        if idx is None:
            cells = [_norm(c) for c in r]
            if "census tract #" in cells:
                idx = {k: next((cells.index(a) for a in al if a in cells), None) for k, al in WANT.items()}
                missing = [f"{k} (expected one of: {' / '.join(WANT[k])})" for k, v in idx.items() if v is None]
                if missing:
                    raise ConversionError(f"{path.name}, tab {tab}: could not find the column(s) {'; '.join(missing)}. "
                                          f"The header row reads: {', '.join(c for c in cells if c)}")
            elif i > 15:
                break
            continue
        if len(r) <= max(idx.values()):
            continue
        g = _number(r[idx["geoid"]])
        if g is None:                                   # "Unknown", "Total", blank
            continue
        geoid = f"{int(round(g)):011d}"
        if not geoid.startswith(COUNTY):
            continue
        vals = {}
        for k in ("households", "people", "under5", "age5_17"):
            v = _number(r[idx[k]])
            if v is None:
                raise ConversionError(f"{path.name}, tab {tab}: Dallas County tract {geoid} has no usable "
                                      f"'{WANT[k][0]}' value ({r[idx[k]]!r}).")
            vals[k] = v
        if geoid in out:
            raise ConversionError(f"{path.name}, tab {tab}: tract {geoid} is listed twice.")
        out[geoid] = {"households": round(vals["households"]), "people": round(vals["people"]),
                      "children": round(vals["under5"] + vals["age5_17"]), "under5": round(vals["under5"])}
    if idx is None:
        raise ConversionError(f"{path.name}, tab {tab}: could not find the header row (a cell reading 'Census Tract #').")
    return out


def convert_file(path: Path) -> dict[str, dict]:
    """{month '2026-04': {tract: {measure: value}}} for one workbook."""
    wb = _open(path)
    try:
        out = {}
        for tab in wb.sheetnames:
            m = MONTH_TAB.match(tab)
            if not m:
                continue
            tracts = _read_tab(wb[tab], tab, path)
            if not tracts:
                raise ConversionError(f"{path.name}, tab {tab}: no Dallas County tracts (48113...) were found.")
            for g, v in tracts.items():
                if not (v["people"] >= v["children"] >= v["under5"]):
                    raise ConversionError(f"{path.name}, tab {tab}: tract {g} has more children than people, "
                                          f"or more under-5s than children ({v}).")
            out[f"{m.group(1)}-{m.group(2)}"] = tracts
        return out
    finally:
        wb.close()


def convert(files: list[Path], log) -> list[dict]:
    rows, seen = [], {}
    for path in files:
        if not looks_like(path):
            log.add(SOURCE, path.name, "ignored", detail="not an HHS SNAP tract workbook")
            continue
        by_month = convert_file(path)
        n = 0
        for month, tracts in sorted(by_month.items()):
            if month in seen:
                raise ConversionError(f"{month} is in two workbooks: {seen[month]} and {path.name}. "
                                      f"Remove the older or uncorrected one.")
            seen[month] = path.name
            base = (month, f"{month}-01", "monthly", "")
            totals = dict.fromkeys(MEASURES, 0)
            for geoid, v in sorted(tracts.items()):
                for k in MEASURES:
                    rows.append(row(SOURCE, "tract_monthly", geoid, f"Census tract {geoid}", *base, k, v[k], path.name))
                    totals[k] += v[k]
                    n += 1
            for k in MEASURES:
                rows.append(row(SOURCE, "county_monthly", COUNTY, COUNTY_NAME, *base, k, totals[k], path.name))
                n += 1
        log.add(SOURCE, path.name, "converted", "tract_monthly", n, "months: " + ", ".join(sorted(by_month)))
    return rows


def replaces(old: Path, new: Path) -> bool:
    """True when every month in the old workbook is also in the new one."""
    try:
        return looks_like(old) and months(old) <= months(new)
    except Exception:
        return False
