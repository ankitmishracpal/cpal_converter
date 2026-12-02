"""check_converted.py - compare the converted CSVs with the old pipeline's outputs.

    python check_converted.py                      uses standard/ and ../_output
    python check_converted.py <standard folder> <old output folder>

Use this to validate the SNAP, Map the Meal Gap and crime converters on real files:
  1. put the real raw files in raw/hhs_snap, raw/food_insecurity, raw/dpd_crime
  2. run convert.bat (or python convert.py)
  3. run this script

For each source it reports how many figures both sides have and whether they match.
Periods only the new files have (newer data) are listed but are not a failure.
Periods the old output has and the new one lacks ARE a failure. Writes nothing.
"""
from __future__ import annotations

import csv
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]


def read(path: Path) -> list[dict]:
    with open(path, newline="", encoding="utf-8-sig") as fh:
        return list(csv.DictReader(fh))


def standard(path: Path, table: str) -> dict:
    """{(geography_id, period, measure): value} for one table of a standard CSV."""
    return {(r["geography_id"], r["period"], r["measure"]): float(r["value"])
            for r in read(path) if r["table"] == table}


def compare(name: str, new: dict, old: dict) -> bool:
    """Both are {(place, period, measure): value}. Prints a summary; True when they agree."""
    shared = sorted(set(new) & set(old))
    wrong = [(k, new[k], old[k]) for k in shared if abs(new[k] - old[k]) > 1e-6]
    new_periods, old_periods = {k[1] for k in new}, {k[1] for k in old}
    missing = sorted(old_periods - new_periods)
    extra = sorted(new_periods - old_periods)
    lost = sorted(k for k in set(old) - set(new) if k[1] in new_periods)      # same period, figure absent
    ok = not wrong and not missing and not lost and bool(shared)
    print(f"  {name}: {len(shared):,} figures in both, {len(shared) - len(wrong):,} match" + ("" if shared else "  <-- nothing to compare"))
    for k, a, b in wrong[:10]:
        print(f"      DIFFERENT  {k[0]} {k[1]} {k[2]}: converted {a:g}, old pipeline {b:g}")
    if len(wrong) > 10:
        print(f"      ... and {len(wrong) - 10:,} more differences")
    if lost:
        print(f"      MISSING    {len(lost):,} figure(s) the old pipeline had for shared periods, e.g. {lost[0]}")
    if missing:
        print(f"      MISSING    periods in the old output but not converted: {', '.join(missing)}")
    if extra:
        print(f"      newer      periods only in the converted file: {', '.join(extra)}")
    return ok


def check_snap(std: Path, old: Path) -> bool:
    key = lambda mk: f"{mk[:4]}-{mk[4:6]}"
    measures = ["households", "people", "children", "under5"]
    county = {("48113", key(r["month_key"]), m): float(r[m]) for r in read(old / "hhs_snap_county_month.csv") for m in measures}
    tract = {(r["geoid"], key(r["month_key"]), m): float(r[m]) for r in read(old / "hhs_snap_tract_month.csv") for m in measures}
    a = compare("county totals", standard(std / "hhs_snap.csv", "county_monthly"), county)
    b = compare("tracts", standard(std / "hhs_snap.csv", "tract_monthly"), tract)
    return a and b


def check_food(std: Path, old: Path) -> bool:
    names = {"overall_rate": "overall_rate", "fi_persons": "fi_persons", "child_rate": "child_rate",
             "fi_children": "fi_children", "snap_thresh": "snap_threshold", "pct_fi_under_thresh": "pct_fi_under_threshold",
             "cost_per_meal": "cost_per_meal", "weekly_need": "weekly_need"}
    was = {(r["fips"].zfill(5), r["year"], new): float(r[col]) for r in read(old / "food_insecurity_mmg.csv") for col, new in names.items()}
    return compare("Dallas County", standard(std / "food_insecurity.csv", "county_annual"), was)


def check_crime(std: Path, old: Path) -> bool:
    was = {}
    for r in read(old / "dpd_violent_crime_quarterly.csv"):
        period = r["period"].replace(" ", "")                                   # "2023 Q1" -> "2023Q1"
        was[("4819000", period, "incidents")] = float(r["incidents"])
        was[("4819000", period, "victim_rows")] = float(r["victim_rows"])
    return compare("violent crime by quarter", standard(std / "dpd_crime.csv", "violent_crime_quarterly"), was)


CHECKS = [("Texas HHS SNAP", "hhs_snap.csv", ["hhs_snap_county_month.csv", "hhs_snap_tract_month.csv"], check_snap),
          ("Map the Meal Gap", "food_insecurity.csv", ["food_insecurity_mmg.csv"], check_food),
          ("Dallas Police crime", "dpd_crime.csv", ["dpd_violent_crime_quarterly.csv"], check_crime)]


def main(argv: list[str]) -> int:
    std = Path(argv[0]) if argv else ROOT / "standard"
    old = Path(argv[1]) if len(argv) > 1 else ROOT.parent / "_output"
    print(f"Converted files: {std}\nOld outputs:     {old}\n")
    results = {}
    for title, new_file, old_files, fn in CHECKS:
        print(title)
        if not (std / new_file).exists():
            print(f"  not checked: {new_file} has not been converted yet\n")
            results[title] = None
            continue
        absent = [f for f in old_files if not (old / f).exists()]
        if absent:
            print(f"  not checked: old output not found: {', '.join(absent)}\n")
            results[title] = None
            continue
        results[title] = fn(std, old)
        print("  RESULT: " + ("matches the old pipeline" if results[title] else "DOES NOT MATCH, see above") + "\n")
    if all(v is None for v in results.values()):
        print("Nothing was checked. Convert the real files first.")
        return 2
    return 0 if all(v is not False for v in results.values()) else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
