"""Shared pieces for the convert stage.

The convert stage only reshapes. It reads raw files in whatever format they arrive
and writes plain CSVs that all share one layout (STANDARD_COLUMNS). It does not
calculate rates; the analysis stage does that from these CSVs.

Standard layout, one row per number:
  source        which converter wrote it            e.g. cdc_wonder
  table         what the numbers describe           e.g. birth_weight
  geography_id  FIPS code                           e.g. 48113
  geography     plain name                          e.g. Dallas County
  period        2024 | 2026-04 | 2026Q2             year, month or quarter
  period_start  first day of the period             e.g. 2024-01-01
  frequency     annual | monthly | quarterly
  category      the group within the table          e.g. "500 - 999 grams" (blank if none)
  measure       what was counted                    e.g. births
  value         the number
  source_file   the raw file it came from
"""
from __future__ import annotations

import csv
import datetime as dt
import os
from pathlib import Path

STANDARD_COLUMNS = ["source", "table", "geography_id", "geography", "period", "period_start",
                    "frequency", "category", "measure", "value", "source_file"]
LOG_COLUMNS = ["run_at", "source", "file", "status", "table", "rows", "detail"]


class ConversionError(Exception):
    """A raw file could not be converted. The message names the file and the problem."""


def file_kind(path: Path) -> str:
    """What a file really is, judged by its first bytes, not its extension."""
    with open(path, "rb") as fh:
        head = fh.read(8)
    if head[:2] == b"PK":
        return "xlsx"                      # modern Excel (a zip archive)
    if head[:4] == b"\xd0\xcf\x11\xe0":
        return "xls"                       # old binary Excel
    return "text"


def raw_files(folder: Path) -> list[Path]:
    """Every real file in a drop folder (Excel lock files and hidden files are ignored)."""
    if not folder.is_dir():
        return []
    return sorted(p for p in folder.iterdir()
                  if p.is_file() and not p.name.startswith(("~$", ".")))


def fmt_number(x) -> str:
    """Whole numbers without a trailing .0, everything else as given."""
    if isinstance(x, float) and x.is_integer():
        return str(int(x))
    return str(x)


def row(source, table, geography_id, geography, period, period_start, frequency,
        category, measure, value, source_file) -> dict:
    return dict(zip(STANDARD_COLUMNS, [source, table, geography_id, geography, period, period_start,
                                       frequency, category, measure, fmt_number(value), source_file]))


def write_standard(path: Path, rows: list[dict]) -> None:
    """Write the CSV in a stable order. Written to a temp file first, so a failure
    never leaves a half-written CSV behind."""
    rows = sorted(rows, key=lambda r: (r["table"], r["geography_id"], r["period_start"],
                                       r["category"], r["measure"]))
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(".csv.tmp")
    with open(tmp, "w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=STANDARD_COLUMNS)
        w.writeheader()
        w.writerows(rows)
    os.replace(tmp, path)


class Log:
    """What happened to every raw file in this run. Appended to standard/conversion_log.csv."""

    def __init__(self):
        self.run_at = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self.entries: list[dict] = []

    def add(self, source, file, status, table="", rows="", detail=""):
        self.entries.append(dict(run_at=self.run_at, source=source, file=file, status=status,
                                 table=table, rows=rows, detail=detail))

    def save(self, path: Path) -> None:
        path.parent.mkdir(parents=True, exist_ok=True)
        new = not path.exists()
        with open(path, "a", newline="", encoding="utf-8") as fh:
            w = csv.DictWriter(fh, fieldnames=LOG_COLUMNS)
            if new:
                w.writeheader()
            w.writerows(self.entries)
