"""Tests for the convert stage.  Run:  python tests/test_convert.py

Part 1 uses small made-up files to exercise the awkward cases (notes sections, wrong
extensions, look-alike exports, pivot-table sheets, changed layouts).
Part 2 runs only when the real raw files and the old pipeline's outputs are present:
it converts the real files and confirms the standard CSVs reproduce every figure the
old R scripts produced.
"""
import csv
import sys
import tempfile
import unittest
from collections import defaultdict
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from converters import cdc_wonder, maternal_morbidity          # noqa: E402
from converters.common import ConversionError, Log, file_kind, raw_files, write_standard  # noqa: E402

HEAD = "Notes\tState of Residence\tState of Residence Code\tCounty of Residence\tCounty of Residence Code\tYear\tYear Code\t"


def wonder_file(folder, name, dim, rows, notes=""):
    """rows: (county code, year, category, births)"""
    lines = [HEAD + f"{dim}\t{dim} Code\tBirths"]
    for county, year, cat, births in rows:
        lines.append(f'\tTexas\t48\t"Some County, TX"\t{county}\t{year}\t{year}\t{cat}\t1\t{births}')
    lines += ['Total\tTexas\t48\t\t\t\t\t\t\t999', "---", '"Dataset: Natality"', notes, "---", "Caveats:", "1. Something."]
    p = Path(folder) / name
    p.write_text("\n".join(lines), encoding="utf-8")
    return p


class Synthetic(unittest.TestCase):
    def test_wonder_basics(self):
        with tempfile.TemporaryDirectory() as d:
            p = wonder_file(d, "anything.xls", "Delivery Method",       # wrong extension on purpose
                            [("48113", 2023, "Vaginal", 700), ("48113", 2023, "Cesarean", 300),
                             ("48113", 2024, "Cesarean", "Suppressed"), ("48201", 2023, "Cesarean", 5000)])
            self.assertEqual(file_kind(p), "text")
            self.assertTrue(cdc_wonder.looks_like_wonder(p))
            table, rows, skipped = cdc_wonder.convert_file(p)
            self.assertEqual(table, "delivery_method_all")
            self.assertEqual(skipped, 1)                                  # the suppressed cell
            self.assertEqual({(r["category"], r["value"]) for r in rows}, {("Vaginal", "700"), ("Cesarean", "300")})
            self.assertTrue(all(r["geography_id"] == "48113" and r["period"] == "2023" for r in rows))

    def test_wonder_lookalikes_are_told_apart_by_their_notes(self):
        with tempfile.TemporaryDirectory() as d:
            a = wonder_file(d, "a.txt", "Delivery Method", [("48113", 2023, "Cesarean", 300)])
            b = wonder_file(d, "b.txt", "Delivery Method", [("48113", 2023, "Cesarean", 90)],
                            notes="Live Birth Order: 1\nPlurality: Single")
            c = wonder_file(d, "c.txt", "Month Prenatal Care Began", [("48113", 2023, "No prenatal care", 9)],
                            notes="Age of Mother 9: 15-19 years")
            self.assertEqual([cdc_wonder.convert_file(p)[0] for p in (a, b, c)],
                             ["delivery_method_all", "delivery_method_ntsv", "prenatal_teen"])

    def test_wonder_duplicate_table_stops(self):
        with tempfile.TemporaryDirectory() as d:
            wonder_file(d, "a.txt", "Delivery Method", [("48113", 2023, "Cesarean", 300)])
            wonder_file(d, "b.txt", "Delivery Method", [("48113", 2023, "Cesarean", 301)])
            with self.assertRaisesRegex(ConversionError, "both the 'delivery_method_all' table"):
                cdc_wonder.convert(raw_files(Path(d)), Log())

    def test_wonder_ignores_other_files(self):
        with tempfile.TemporaryDirectory() as d:
            (Path(d) / "readme.txt").write_text("just a note", encoding="utf-8")
            log = Log()
            self.assertEqual(cdc_wonder.convert(raw_files(Path(d)), log), [])
            self.assertEqual(log.entries[0]["status"], "ignored")

    def _workbook(self, path, break_total=False, rename=False):
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Renamed sheet"
        ws.append([None, "SOC data for somewhere"])
        ws.append([])
        ws.append([None, "Years (CohortMonth)", "Months (CohortMonth)",
                   "Deliveries" if rename else "Sum of IsDelivery", "Sum of any_SOC", "Rate"])
        for y in (2023, 2024):
            for i, m in enumerate(maternal_morbidity.MONTHS):
                ws.append([None, str(y) if i == 0 else None, m, 100 + i, 4, 0.04])
            ws.append([None, f"{y} Total", None, (1266 if not break_total else 9999), 48, 0.04])
        wb.create_sheet("Monthly Data").append(["PATIENTZIP", "CohortMonth"])
        wb.save(path)

    def test_workbook_pivot_layout(self):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "20260101 - data.xlsx"
            self._workbook(p)
            self.assertTrue(maternal_morbidity.looks_like_workbook(p))
            rows = maternal_morbidity.convert_file(p)
            self.assertEqual(len(rows), 48)                               # 24 months x 2 measures
            dec = [r for r in rows if r["period"] == "2024-12"]
            self.assertEqual({(r["measure"], r["value"]) for r in dec}, {("deliveries", "111"), ("any_soc", "4")})
            self.assertEqual(dec[0]["period_start"], "2024-12-01")

    def test_workbook_totals_must_agree(self):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "x.xlsx"
            self._workbook(p, break_total=True)
            with self.assertRaisesRegex(ConversionError, "Total' row"):
                maternal_morbidity.convert_file(p)

    def test_workbook_changed_layout_is_not_guessed(self):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "x.xlsx"
            self._workbook(p, rename=True)
            self.assertFalse(maternal_morbidity.looks_like_workbook(p))

    def test_newest_workbook_wins(self):
        with tempfile.TemporaryDirectory() as d:
            self._workbook(Path(d) / "20250101 - old.xlsx")
            self._workbook(Path(d) / "20260101 - new.xlsx")
            log = Log()
            rows = maternal_morbidity.convert(raw_files(Path(d)), log)
            self.assertEqual({r["source_file"] for r in rows}, {"20260101 - new.xlsx"})
            self.assertIn("superseded", [e["status"] for e in log.entries])

    def test_output_is_stable(self):
        with tempfile.TemporaryDirectory() as d:
            p = wonder_file(d, "a.txt", "Delivery Method", [("48113", 2023, "Vaginal", 700), ("48113", 2023, "Cesarean", 300)])
            rows = cdc_wonder.convert_file(p)[1]
            write_standard(Path(d) / "one.csv", rows)
            write_standard(Path(d) / "two.csv", list(reversed(rows)))
            self.assertEqual((Path(d) / "one.csv").read_bytes(), (Path(d) / "two.csv").read_bytes())


# ------------------------------------------------------------------ real files vs the old outputs
OLD = ROOT.parent / "_output"
PRETERM = {"Under 20 weeks", "20 - 27 weeks", "28 - 31 weeks", "32 - 35 weeks", "36 weeks"}
LBW = {"499 grams or less", "500 - 999 grams", "1000 - 1499 grams", "1500 - 1999 grams", "2000 - 2499 grams"}
VLBW = {"499 grams or less", "500 - 999 grams", "1000 - 1499 grams"}
LATE = {"No prenatal care", "7th month", "8th month", "9th month"}
NATALITY = {"MAT_PRETERM": ("gestational_age", PRETERM), "MAT_LBW": ("birth_weight", LBW),
            "MAT_VLBW": ("birth_weight", VLBW), "MAT_CESAREAN": ("delivery_method_all", {"Cesarean"}),
            "MAT_NTSV": ("delivery_method_ntsv", {"Cesarean"}), "MAT_PRENATAL": ("prenatal_all", LATE),
            "MAT_PRENATAL_TEEN": ("prenatal_teen", LATE)}


def read_csv(path):
    with open(path, newline="", encoding="utf-8") as fh:
        return list(csv.DictReader(fh))


@unittest.skipUnless((ROOT / "raw" / "cdc_wonder").is_dir() and (OLD / "natality_dallas.csv").exists(),
                     "real raw files or old outputs not present")
class MatchesOldPipeline(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.wonder = cdc_wonder.convert(raw_files(ROOT / "raw" / "cdc_wonder"), Log())
        cls.soc = maternal_morbidity.convert(raw_files(ROOT / "raw" / "maternal_morbidity"), Log())

    def test_birth_outcomes(self):
        by = defaultdict(lambda: defaultdict(dict))                       # table -> year -> category -> births
        for r in self.wonder:
            if r["measure"] == "births":
                by[r["table"]][int(r["period"])][r["category"]] = float(r["value"])
        old = read_csv(OLD / "natality_dallas.csv")
        self.assertEqual(len(old), 49)
        for o in old:
            table, cats = NATALITY[o["metric_id"]]
            year = by[table][int(o["year"])]
            num, den = sum(v for k, v in year.items() if k in cats), sum(year.values())
            where = f"{o['metric_id']} {o['year']}"
            self.assertEqual(num, float(o["numerator"]), where)
            self.assertEqual(den, float(o["denominator"]), where)
            self.assertAlmostEqual(100 * num / den, float(o["value"]), delta=0.0501, msg=where)

    def test_teen_birth_rate(self):
        t = defaultdict(dict)
        for r in self.wonder:
            if r["table"] == "teen_births" and r["category"] == "15-19":
                t[int(r["period"])][r["measure"]] = float(r["value"])
        old = read_csv(OLD / "MH_001_teen_birth_rate.csv")
        self.assertEqual(len(old), 7)
        for o in old:
            y = t[int(o["year"])]
            self.assertEqual(y["births"], float(o["numerator"]))
            self.assertEqual(y["female_population"], float(o["denominator"]))
            self.assertAlmostEqual(1000 * y["births"] / y["female_population"], float(o["value"]), delta=0.00501)
            self.assertAlmostEqual(y["fertility_rate_published"], float(o["value"]), delta=0.01)

    def test_severe_maternal_morbidity(self):
        yr = defaultdict(lambda: defaultdict(float))
        months = defaultdict(set)
        for r in self.soc:
            y = int(r["period"][:4])
            yr[y][r["measure"]] += float(r["value"])
            months[y].add(r["period"])
        complete = {y: v for y, v in yr.items() if len(months[y]) == 12}  # the old script kept full years only
        old = read_csv(OLD / "MH_003_severe_maternal_morbidity.csv")
        self.assertEqual({int(o["year"]) for o in old}, set(complete))
        for o in old:
            v = complete[int(o["year"])]
            self.assertEqual(v["any_soc"], float(o["numerator"]))
            self.assertEqual(v["deliveries"], float(o["denominator"]))
            self.assertAlmostEqual(100 * v["any_soc"] / v["deliveries"], float(o["value"]), delta=0.0501)


if __name__ == "__main__":
    unittest.main(verbosity=2)
