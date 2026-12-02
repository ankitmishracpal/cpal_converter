"""CDC WONDER natality exports -> standard CSV.

WONDER exports are tab-separated text with a notes section after the data. They are
sometimes saved with an .xls extension, so files are recognized by content. Each export
is one table; which table is worked out from its columns and its query notes, never
from the filename.

Tables written (measure = births unless noted):
  gestational_age        category = weeks band
  birth_weight           category = grams band
  delivery_method_all    category = Vaginal / Cesarean / ...
  delivery_method_ntsv   same, first-time single births only
  prenatal_all           category = month prenatal care began
  prenatal_teen          same, mothers 15-19 only
  teen_births            category = 15-19; measures births, female_population,
                         fertility_rate_published
"""
from __future__ import annotations

import csv
from pathlib import Path

from .common import ConversionError, file_kind, row

SOURCE = "cdc_wonder"
GEOGRAPHIES = {"48113": "Dallas County"}          # county codes to keep
EXPECTED_TABLES = ["gestational_age", "birth_weight", "delivery_method_all", "delivery_method_ntsv",
                   "prenatal_all", "prenatal_teen", "teen_births"]


def _read(path: Path):
    """Split an export into (header, data rows, notes text)."""
    with open(path, newline="", encoding="utf-8", errors="replace") as fh:
        rows = list(csv.reader(fh, delimiter="\t", quotechar='"'))
    if not rows:
        return [], [], ""
    header = [h.strip() for h in rows[0]]
    data, notes, in_notes = [], [], False
    for r in rows[1:]:
        if r and r[0].strip() == "---":
            in_notes = True
        (notes if in_notes else data).append(r)
    return header, data, "\n".join(" ".join(c for c in r if c) for r in notes)


def looks_like_wonder(path: Path) -> bool:
    if file_kind(path) != "text":
        return False
    with open(path, encoding="utf-8", errors="replace") as fh:
        first = fh.readline()
    cols = [c.strip().strip('"') for c in first.split("\t")]
    return len(cols) >= 6 and cols[0] == "Notes" and "Births" in cols


def _classify(header: list[str], notes: str):
    """Return (table, name of the category column) or (None, None)."""
    has = lambda text: any(text in h for h in header)
    col = lambda text: next(h for h in header if text in h and not h.endswith(" Code"))
    if has("Female Population") and has("Age of Mother"):
        return "teen_births", None
    if has("Month Prenatal Care Began"):
        teen = "Age of Mother 9: 15-19" in notes
        return ("prenatal_teen" if teen else "prenatal_all"), col("Month Prenatal Care Began")
    if has("Delivery Method"):
        ntsv = "Live Birth Order: 1" in notes and "Plurality: Single" in notes
        return ("delivery_method_ntsv" if ntsv else "delivery_method_all"), col("Delivery Method")
    if has("Infant Birth Weight"):
        return "birth_weight", col("Infant Birth Weight")
    if has("Gestational Age"):
        return "gestational_age", col("Gestational Age")
    return None, None


def _num(text):
    try:
        return float(text.replace(",", ""))
    except (ValueError, AttributeError):
        return None


def _need(header, name, path):
    if name not in header:
        raise ConversionError(f"{path.name}: expected a column named '{name}' but found: {', '.join(header)}")
    return header.index(name)


def convert_file(path: Path):
    """Return (table, rows, number of data rows skipped because they had no usable count)."""
    header, data, notes = _read(path)
    table, cat_col = _classify(header, notes)
    if table is None:
        return None, [], 0
    i_county = _need(header, "County of Residence Code", path)
    i_year = _need(header, "Year", path)
    i_births = _need(header, "Births", path)
    out, skipped = [], 0
    for r in data:
        if len(r) <= max(i_county, i_year, i_births) or r[0].strip() == "Total":
            continue
        county = r[i_county].strip()
        if county not in GEOGRAPHIES or not r[i_year].strip().isdigit():
            continue
        year, births = int(r[i_year]), _num(r[i_births])
        if births is None:                 # "Suppressed", "Not Available", blank
            skipped += 1
            continue
        base = (SOURCE, table, county, GEOGRAPHIES[county], str(year), f"{year}-01-01", "annual")
        if table == "teen_births":
            i_age = _need(header, "Age of Mother 9 Code", path)
            cat = r[i_age].strip()
            out.append(row(*base, cat, "births", births, path.name))
            for name, measure in (("Female Population", "female_population"),
                                  ("Fertility Rate", "fertility_rate_published")):
                v = _num(r[_need(header, name, path)])
                if v is not None:
                    out.append(row(*base, cat, measure, v, path.name))
        else:
            out.append(row(*base, r[header.index(cat_col)].strip(), "births", births, path.name))
    if not out:
        raise ConversionError(f"{path.name}: recognized as '{table}' but no rows for "
                              f"{', '.join(GEOGRAPHIES.values())} could be read.")
    return table, out, skipped


def convert(files: list[Path], log) -> list[dict]:
    rows, seen = [], {}
    for path in files:
        if not looks_like_wonder(path):
            log.add(SOURCE, path.name, "ignored", detail="not a CDC WONDER export")
            continue
        table, part, skipped = convert_file(path)
        if table is None:
            log.add(SOURCE, path.name, "unrecognized", detail="a WONDER export, but not one of the known tables")
            continue
        if table in seen:
            raise ConversionError(f"Two files are both the '{table}' table: {seen[table]} and {path.name}. "
                                  f"Keep one export per table in the folder.")
        seen[table] = path.name
        rows += part
        log.add(SOURCE, path.name, "converted", table, len(part),
                f"{skipped} row(s) without a count skipped" if skipped else "")
    missing = [t for t in EXPECTED_TABLES if t not in seen]
    if missing:
        log.add(SOURCE, "", "warning", detail="no export found for: " + ", ".join(missing))
    return rows
