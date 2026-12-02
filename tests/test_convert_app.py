"""Tests for the desktop converter app.  Run:  python tests/test_convert_app.py

Most tests exercise the work the app does without opening a window. The last one
builds the real window, feeds it files and presses Convert (no pop-ups).
All files are written to temporary folders; the project's own data is never touched.
"""
import csv
import shutil
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "tests"))

import convert_app                                   # noqa: E402
from test_convert import wonder_file                 # noqa: E402  (the made-up WONDER export helper)
from converters import maternal_morbidity            # noqa: E402


def read(path):
    with open(path, newline="", encoding="utf-8") as fh:
        return list(csv.DictReader(fh))


def workbook(path):
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append([None, "Years (CohortMonth)", "Months (CohortMonth)", "Sum of IsDelivery", "Sum of any_SOC"])
    for i, m in enumerate(maternal_morbidity.MONTHS):
        ws.append([None, "2024" if i == 0 else None, m, 100, 4])
    wb.save(path)
    return Path(path)


class Work(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp())
        self.inbox, self.out, self.raw = self.tmp / "inbox", self.tmp / "out", self.tmp / "raw"
        self.inbox.mkdir()

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_detects_by_content(self):
        a = wonder_file(self.inbox, "mystery.xls", "Infant Birth Weight", [("48113", 2024, "499 grams or less", 70)])
        b = workbook(self.inbox / "book.xlsx")
        c = self.inbox / "notes.txt"; c.write_text("hello", encoding="utf-8")
        d = self.inbox / "crime.shp"; d.write_bytes(b"\x00\x00\x27\x0a")
        got = [convert_app.detect(p) for p in (a, b, c, d)]
        self.assertEqual([(g.source, g.table, g.ok) for g in got[:2]],
                         [("cdc_wonder", "birth_weight", True), ("maternal_morbidity", "county_monthly", True)])
        self.assertIn("birth weight", got[0].label)
        self.assertFalse(got[2].ok); self.assertIn("Not one of the file types", got[2].problem)
        self.assertFalse(got[3].ok); self.assertIn("shapefile set", got[3].problem)   # a .shp with no .dbf beside it

    def test_updating_one_table_keeps_the_others(self):
        first = [convert_app.detect(wonder_file(self.inbox, "bw.txt", "Infant Birth Weight", [("48113", 2023, "499 grams or less", 70)])),
                 convert_app.detect(wonder_file(self.inbox, "dm.txt", "Delivery Method", [("48113", 2023, "Cesarean", 300)]))]
        fine, _ = convert_app.convert_selected(first, self.out, keep_raw=False)
        self.assertTrue(fine)
        newer = convert_app.detect(wonder_file(self.inbox, "bw_new.txt", "Infant Birth Weight",
                                               [("48113", 2023, "499 grams or less", 71), ("48113", 2024, "499 grams or less", 65)]))
        fine, lines = convert_app.convert_selected([newer], self.out, keep_raw=False)
        self.assertTrue(fine)
        rows = read(self.out / "cdc_wonder.csv")
        self.assertEqual({r["table"] for r in rows}, {"birth_weight", "delivery_method_all"})     # delivery method survived
        self.assertEqual(sorted(r["value"] for r in rows if r["table"] == "birth_weight"), ["65", "71"])  # old birth weight replaced
        self.assertTrue((self.out / "conversion_log.csv").exists())

    def test_two_files_for_one_table_are_refused(self):
        dets = [convert_app.detect(wonder_file(self.inbox, n, "Delivery Method", [("48113", 2023, "Cesarean", v)]))
                for n, v in (("a.txt", 300), ("b.txt", 301))]
        fine, lines = convert_app.convert_selected(dets, self.out, keep_raw=False)
        self.assertFalse(fine)
        self.assertTrue(any("Select only one" in line for line in lines))
        self.assertFalse((self.out / "cdc_wonder.csv").exists())

    def test_unrecognized_files_are_reported_not_fatal(self):
        bad = self.inbox / "notes.txt"; bad.write_text("hello", encoding="utf-8")
        dets = [convert_app.detect(bad), convert_app.detect(workbook(self.inbox / "book.xlsx"))]
        fine, lines = convert_app.convert_selected(dets, self.out, keep_raw=False)
        self.assertFalse(fine)                                           # something was skipped...
        self.assertEqual(len(read(self.out / "maternal_morbidity.csv")), 24)   # ...but the good file was written
        self.assertTrue(any(line.startswith("SKIPPED") for line in lines))

    def test_will_not_overwrite_a_foreign_csv(self):
        self.out.mkdir()
        (self.out / "maternal_morbidity.csv").write_text("a,b\n1,2\n", encoding="utf-8")
        fine, lines = convert_app.convert_selected([convert_app.detect(workbook(self.inbox / "book.xlsx"))], self.out, keep_raw=False)
        self.assertFalse(fine)
        self.assertEqual((self.out / "maternal_morbidity.csv").read_text(encoding="utf-8"), "a,b\n1,2\n")

    def test_raw_folder_is_kept_in_step(self):
        (self.raw / "cdc_wonder").mkdir(parents=True)
        old = wonder_file(self.raw / "cdc_wonder", "old_bw.txt", "Infant Birth Weight", [("48113", 2023, "499 grams or less", 70)])
        other = wonder_file(self.raw / "cdc_wonder", "dm.txt", "Delivery Method", [("48113", 2023, "Cesarean", 300)])
        new = convert_app.detect(wonder_file(self.inbox, "new_bw.txt", "Infant Birth Weight", [("48113", 2024, "499 grams or less", 65)]))
        convert_app.convert_selected([new], self.out, keep_raw=True, raw_root=self.raw)
        self.assertTrue((self.raw / "cdc_wonder" / "new_bw.txt").exists())        # the new file was filed
        self.assertFalse(old.exists())                                             # the one it replaces was set aside...
        self.assertEqual(len(list((self.raw / "cdc_wonder" / "_replaced").iterdir())), 1)   # ...not deleted
        self.assertTrue(other.exists())                                            # a different table was left alone


class Window(unittest.TestCase):
    def test_window_end_to_end(self):
        try:
            app = convert_app.build_app()
        except Exception as e:                       # no display available
            self.skipTest(f"cannot open a window here: {e}")
        tmp = Path(tempfile.mkdtemp())
        try:
            app.quiet = True
            app.update()
            self.assertEqual(str(app.go.cget("state")), "disabled")           # nothing chosen yet
            f = wonder_file(tmp, "bw.txt", "Infant Birth Weight", [("48113", 2024, "499 grams or less", 70)])
            junk = tmp / "junk.txt"; junk.write_text("x", encoding="utf-8")
            app.add_files([str(f), str(junk), str(f)])                        # the duplicate is ignored
            self.assertEqual(len(app.tree.get_children()), 2)
            self.assertIn("1 of 2", app.count.cget("text"))
            self.assertIn("converter's standard folder", app.out_note.cget("text"))   # starts on the standard folder
            app.out_var.set(str(tmp / "out")); app.keep_raw.set(False)
            app.update()
            self.assertIn("not the converter's standard folder", app.out_note.cget("text"))
            self.assertEqual(str(app.go.cget("state")), "normal")
            app.run_convert()
            self.assertTrue((tmp / "out" / "cdc_wonder.csv").exists())
            self.assertIn("WROTE", app.result.get("1.0", "end"))
            app.clear()
            self.assertEqual(len(app.tree.get_children()), 0)
        finally:
            app.destroy()
            shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    unittest.main(verbosity=2)
