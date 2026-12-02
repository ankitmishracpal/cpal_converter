"""Tests for the SNAP, Map the Meal Gap and crime converters.  Run:  python tests/test_convert_more.py

IMPORTANT: no real raw files for these three sources were available when the converters
were written. These tests use made-up files built to the layouts described in the
original R scripts. They prove the converters handle those layouts and their checks
fire; they do not prove the converters handle every quirk of the real files.
"""
import csv
import shutil
import struct
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

import convert_app                                                          # noqa: E402
from converters import CONVERTERS, dpd_crime, food_insecurity, hhs_snap     # noqa: E402
from converters.common import ConversionError, Log                          # noqa: E402


def val(rows, **want):
    hits = [r for r in rows if all(r[k] == v for k, v in want.items())]
    assert len(hits) == 1, (want, len(hits))
    return hits[0]["value"]


# ------------------------------------------------------------------ made-up SNAP workbooks
def snap_book(path, tabs, new_layout=False, null_in_dallas=False):
    """tabs: {tab name: [(tract, households, people, under5, age5_17)]}"""
    import openpyxl
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for tab, rows in tabs.items():
        ws = wb.create_sheet(tab)
        ws.append(["Texas Health and Human Services"]); ws.append([])
        if new_layout:
            ws.append(["Census Tract #", "Total  Households", "HH Size 1", "Total Members", "Under 5", "5 - 17", "18 - 59"])
            for t, hh, ppl, u5, a in rows:
                ws.append([t, hh, 1, ppl, u5, a, 0])
        else:
            ws.append(["Census Tract #", "Total Households", "Total Individuals", "Under 5", "5 - 17"])
            for t, hh, ppl, u5, a in rows:
                ws.append([t, hh, ppl, u5, a])
        ws.append([48201000100, 9, 9, "#NULL!" if not null_in_dallas else 1, 1] if not new_layout else [48201000100, 9, 1, 9, "#NULL!", 1, 0])
        if null_in_dallas:
            ws.append([48113999900, 5, 5, "#NULL!", 1])
        ws.append(["Unknown", 3, 3, 1, 1]); ws.append(["Total", 999, 999, 99, 99])
    if new_layout:
        wb.create_sheet("202601zip").append(["ZIP", "x"]); wb.create_sheet("Notes").append(["note"])
    wb.save(path)
    return Path(path)


class Snap(unittest.TestCase):
    def setUp(self):
        self.d = Path(tempfile.mkdtemp())

    def tearDown(self):
        shutil.rmtree(self.d, ignore_errors=True)

    def test_both_layouts_and_filters(self):
        old = snap_book(self.d / "Oct-Dec.xlsx", {"202510": [(48113000100, 27, 38, 3, 9), (48113000200, 10, 20, 2, 5)],
                                                  "202511": [(48113000100, 28, 39, 3, 9)]})
        new = snap_book(self.d / "Jan.xlsx", {"202601census": [("48113000100", 30, 41, 4, 10)]}, new_layout=True)
        self.assertTrue(hhs_snap.looks_like(old) and hhs_snap.looks_like(new))
        self.assertEqual(hhs_snap.months(new), {"2026-01"})
        rows = hhs_snap.convert([old, new], Log())
        self.assertEqual({r["period"] for r in rows}, {"2025-10", "2025-11", "2026-01"})
        self.assertFalse(any(r["geography_id"].startswith("48201") for r in rows))            # Houston tract dropped
        self.assertEqual(val(rows, table="tract_monthly", geography_id="48113000100", period="2025-10", measure="children"), "12")
        self.assertEqual(val(rows, table="county_monthly", period="2025-10", measure="households"), "37")
        self.assertEqual(val(rows, table="county_monthly", period="2026-01", measure="people"), "41")   # "Total Members" column

    def test_same_month_in_two_workbooks_stops(self):
        a = snap_book(self.d / "a.xlsx", {"202510": [(48113000100, 27, 38, 3, 9)]})
        b = snap_book(self.d / "b.xlsx", {"202510": [(48113000100, 27, 38, 3, 9)]})
        with self.assertRaisesRegex(ConversionError, "2025-10 is in two workbooks"):
            hhs_snap.convert([a, b], Log())

    def test_bad_cell_in_a_dallas_tract_stops(self):
        p = snap_book(self.d / "a.xlsx", {"202510": [(48113000100, 27, 38, 3, 9)]}, null_in_dallas=True)
        with self.assertRaisesRegex(ConversionError, "48113999900"):
            hhs_snap.convert([p], Log())

    def test_renamed_column_is_named(self):
        import openpyxl
        wb = openpyxl.Workbook(); ws = wb.active; ws.title = "202510"
        ws.append([]); ws.append([]); ws.append(["Census Tract #", "Total Households", "Persons", "Under 5", "5 - 17"])
        ws.append([48113000100, 1, 2, 0, 1]); wb.save(self.d / "x.xlsx")
        with self.assertRaisesRegex(ConversionError, "people .*total members / total individuals"):
            hhs_snap.convert([self.d / "x.xlsx"], Log())


# ------------------------------------------------------------------ made-up Map the Meal Gap workbook
def mmg_book(path, rows=None):
    import openpyxl
    wb = openpyxl.Workbook(); wb.active.title = "State"
    ws = wb.create_sheet("County")
    ws.append(["FIPS", "State", "County, State", "Year", "Overall Food Insecurity Rate", "# of Food Insecure Persons Overall",
               "SNAP Threshold", "% FI ≤ SNAP Threshold", "% FI > SNAP Threshold", "Child Food Insecurity Rate",
               "# of Food Insecure Children", "Cost Per Meal", "Weighted weekly $ needed by FI"])
    for r in rows or [(48113, "TX", "Dallas County, Texas", 2022, 0.155, 400000, 1.65, 0.61, 0.39, 0.22, 150000, 3.3, 20.0),
                      (48113, "TX", "Dallas County, Texas", 2023, 0.174, 454140, 1.65, 0.581, 0.419, 0.245, 162390, 3.436, 21.49),
                      (48201, "TX", "Harris County, Texas", 2023, 0.16, 700000, 1.65, 0.6, 0.4, 0.23, 250000, 3.3, 20.0)]:
        ws.append(list(r))
    wb.save(path)
    return Path(path)


class Food(unittest.TestCase):
    def setUp(self):
        self.d = Path(tempfile.mkdtemp())

    def tearDown(self):
        shutil.rmtree(self.d, ignore_errors=True)

    def test_dallas_rows_as_percentages(self):
        p = mmg_book(self.d / "MMG2025.xlsx")
        self.assertTrue(food_insecurity.looks_like(p))
        rows = food_insecurity.convert([p], Log())
        self.assertEqual({r["period"] for r in rows}, {"2022", "2023"})
        self.assertEqual(val(rows, period="2023", measure="overall_rate"), "17.4")          # 0.174 -> 17.4
        self.assertEqual(val(rows, period="2023", measure="child_rate"), "24.5")
        self.assertEqual(val(rows, period="2023", measure="pct_fi_under_threshold"), "58.1")  # the first "% FI" column
        self.assertEqual(val(rows, period="2023", measure="fi_persons"), "454140")
        self.assertEqual(val(rows, period="2023", measure="cost_per_meal"), "3.44")

    def test_newest_workbook_wins(self):
        a, b = mmg_book(self.d / "MMG2024.xlsx"), mmg_book(self.d / "MMG2025.xlsx")
        log = Log()
        rows = food_insecurity.convert([a, b], log)
        self.assertEqual({r["source_file"] for r in rows}, {"MMG2025.xlsx"})
        self.assertIn("superseded", [e["status"] for e in log.entries])

    def test_missing_column_is_named(self):
        import openpyxl
        wb = openpyxl.Workbook(); ws = wb.active; ws.title = "County"
        ws.append(["FIPS", "Year", "Overall Food Insecurity Rate"]); ws.append([48113, 2023, 0.17]); wb.save(self.d / "x.xlsx")
        with self.assertRaisesRegex(ConversionError, "fi_persons"):
            food_insecurity.convert([self.d / "x.xlsx"], Log())


# ------------------------------------------------------------------ made-up crime shapefile (.dbf)
def write_dbf(path, records, date_type="D"):
    """records: (incident, city, 'YYYYMMDD', offense)"""
    fields = [("IncidentNu", "C", 12), ("City", "C", 10), ("Date1", date_type, 8 if date_type == "D" else 10),
              ("NIBRS_Crim", "C", 40), ("Extra", "N", 5)]
    rlen = 1 + sum(f[2] for f in fields)
    hlen = 32 + 32 * len(fields) + 1
    with open(path, "wb") as fh:
        fh.write(struct.pack("<BBBBIHH20x", 0x03, 126, 1, 1, len(records), hlen, rlen))
        for name, typ, length in fields:
            fh.write(struct.pack("<11sc4xBB14x", name.encode(), typ.encode(), length, 0))
        fh.write(b"\x0d")
        for inc, city, date, off in records:
            if date_type != "D":
                date = f"{date[:4]}-{date[4:6]}-{date[6:]}"
            fh.write(b" " + inc.ljust(12).encode() + city.ljust(10).encode() + date.ljust(fields[2][2]).encode()
                     + off.ljust(40).encode() + b"    1")
        fh.write(b"\x1a")
    return Path(path)


V = dpd_crime.VIOLENT
Q1 = [("A1", "Dallas", "20250105", V[0]), ("A2", "Dallas", "20250210", V[1]), ("A3", "Dallas", "20250211", V[2]),
      ("A4", "Dallas", "20250301", V[3]), ("A4", "Dallas", "20250301", V[3]), ("A5", "Dallas", "20250315", V[4]),
      ("A6", "Dallas", "20250320", "BURGLARY-RESIDENCE")]
Q2 = [("B1", "Dallas", "20250405", V[0]), ("B2", "Dallas", "20250510", V[1]), ("B3", "Dallas", "20250511", V[2]),
      ("B4", "Dallas", "20250601", V[3]), ("B5", "Dallas", "20250615", V[4])]


class Crime(unittest.TestCase):
    def setUp(self):
        self.d = Path(tempfile.mkdtemp())

    def tearDown(self):
        shutil.rmtree(self.d, ignore_errors=True)

    def test_counts_crimes_and_victims(self):
        a = write_dbf(self.d / "NIBRS_2025_Q1.dbf", Q1)
        b = write_dbf(self.d / "NIBRS_2025_Q2.dbf", Q2, date_type="C")           # dates stored as text
        shp = self.d / "NIBRS_2025_Q1.shp"; shp.write_bytes(b"\x00\x00\x27\x0a" + b"\x00" * 96)
        self.assertEqual(dpd_crime.dbf_for(shp), a)                               # pointing at the .shp finds the .dbf
        rows = dpd_crime.convert([shp, a, b], Log())                              # the same set given twice counts once
        self.assertEqual(val(rows, table="violent_crime_quarterly", period="2025Q1", measure="incidents"), "5")
        self.assertEqual(val(rows, table="violent_crime_quarterly", period="2025Q1", measure="victim_rows"), "6")
        self.assertEqual(val(rows, table="violent_crime_quarterly", period="2025Q2", measure="incidents"), "5")
        self.assertEqual(val(rows, table="offense_quarterly", period="2025Q1", category="BURGLARY-RESIDENCE"), "1")
        self.assertEqual(val(rows, table="violent_crime_quarterly", period="2025Q2", measure="incidents", period_start="2025-04-01"), "5")

    def _fails(self, files, text):
        with self.assertRaisesRegex(ConversionError, text):
            dpd_crime.convert(files, Log())

    def test_checks(self):
        ok = write_dbf(self.d / "NIBRS_2025_Q2.dbf", Q2)
        self._fails([write_dbf(self.d / "NIBRS_2025_Q1.dbf", Q1[1:])], "missing offense name")            # a category vanished
        self._fails([write_dbf(self.d / "NIBRS_2025_Q1.dbf", Q1 + [("A7", "Dallas", "20250701", V[0])])], "dated outside 2025 Q1")
        self._fails([write_dbf(self.d / "NIBRS_2025_Q1.dbf", Q1 + [("A7", "Plano", "20250102", V[0])])], "City other than Dallas")
        self._fails([write_dbf(self.d / "NIBRS_2025_Q1.dbf", Q1 + [("A7", "Dallas", "", V[0])])], "no usable Date1")
        self._fails([write_dbf(self.d / "NIBRS_2025_Q1.dbf", Q1 + [("A7", "Dallas", "20250102", "ROBBERY-CARJACKING")])], "unexpected violent-looking")
        self._fails([write_dbf(self.d / "NIBRS_2025_Q1.dbf", Q1 + [("A1", "Dallas", "20250106", V[0])])], "more than one Date1")
        self._fails([write_dbf(self.d / "NIBRS_2025_Q1.dbf", Q1), write_dbf(self.d / "copy_2025_Q1.dbf", Q1), ok], "more than one file")

    def test_looks_in_subfolders(self):
        (self.d / "2025").mkdir(); (self.d / "_replaced").mkdir()
        write_dbf(self.d / "2025" / "NIBRS_2025_Q1.dbf", Q1); write_dbf(self.d / "_replaced" / "old.dbf", Q1)
        self.assertEqual([p.name for p in dpd_crime.find_files(self.d)], ["NIBRS_2025_Q1.dbf"])


# ------------------------------------------------------------------ the app and the command line know them
class Wiring(unittest.TestCase):
    def setUp(self):
        self.d = Path(tempfile.mkdtemp())

    def tearDown(self):
        shutil.rmtree(self.d, ignore_errors=True)

    def test_registered(self):
        self.assertEqual(set(CONVERTERS), {"cdc_wonder", "maternal_morbidity", "hhs_snap", "food_insecurity", "dpd_crime"})

    def test_app_detects_and_merges_by_month(self):
        first = snap_book(self.d / "a.xlsx", {"202510": [(48113000100, 27, 38, 3, 9)], "202511": [(48113000100, 28, 39, 3, 9)]})
        dets = [convert_app.detect(first), convert_app.detect(mmg_book(self.d / "MMG2025.xlsx")),
                convert_app.detect(write_dbf(self.d / "NIBRS_2025_Q1.dbf", Q1))]
        self.assertEqual([d.source for d in dets], ["hhs_snap", "food_insecurity", "dpd_crime"])
        self.assertTrue(all(d.ok for d in dets))
        out = self.d / "out"
        fine, lines = convert_app.convert_selected(dets, out, keep_raw=True, raw_root=self.d / "raw")
        self.assertTrue(fine, lines)
        self.assertTrue(all((out / n).exists() for n in ("hhs_snap.csv", "food_insecurity.csv", "dpd_crime.csv")))
        self.assertTrue((self.d / "raw" / "dpd_crime" / "NIBRS_2025_Q1.dbf").exists())
        # a corrected November arrives: November is replaced, October is kept, the old workbook is not set aside
        (self.d / "in2").mkdir()
        fix = snap_book(self.d / "in2" / "nov_fixed.xlsx", {"202511": [(48113000100, 50, 60, 3, 9)]})
        fine, _ = convert_app.convert_selected([convert_app.detect(fix)], out, keep_raw=True, raw_root=self.d / "raw")
        self.assertTrue(fine)
        with open(out / "hhs_snap.csv", newline="", encoding="utf-8") as fh:
            rows = list(csv.DictReader(fh))
        self.assertEqual(val(rows, table="county_monthly", period="2025-11", measure="households"), "50")
        self.assertEqual(val(rows, table="county_monthly", period="2025-10", measure="households"), "27")
        self.assertTrue((self.d / "raw" / "hhs_snap" / "a.xlsx").exists())       # it still holds October


if __name__ == "__main__":
    unittest.main(verbosity=2)
