"""convert_app.py - a small desktop app for converting raw data files to standard CSVs.

    Double-click convert_app.bat, or run:  python convert_app.py

1. Browse for one or more raw files. Each file's type is detected from its contents.
2. Choose the output folder (it starts on the converter's own standard/ folder).
3. Convert. The CSVs are written in one standard layout (see README.md).

This app sits on top of the converters in converters/ and does not change them. It
does the same job as convert.py, for people who prefer picking files to using folders.
Uses only Python's standard library plus openpyxl.
"""
from __future__ import annotations

import csv
import datetime as dt
import os
import shutil
import sys
from dataclasses import dataclass, field
from pathlib import Path

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))

from converters import cdc_wonder, dpd_crime, food_insecurity, hhs_snap, maternal_morbidity                                   # noqa: E402
from converters.common import (STANDARD_COLUMNS, ConversionError, Log, file_kind,       # noqa: E402
                               raw_files, write_standard)

DASHBOARD_FOLDER = ROOT / "standard"        # the converter's own output folder
# True when the converter sits beside the CPAL dashboard pipeline, which reads that folder
LINKED = (ROOT.parent / "cpal_etl" / "refresh.bat").exists()
RAW_ROOT = ROOT / "raw"                     # convert.py reads raw files from here

WONDER_LABELS = {
    "gestational_age": "gestational age (preterm birth)",
    "birth_weight": "birth weight",
    "delivery_method_all": "delivery method, all births",
    "delivery_method_ntsv": "delivery method, first-time low-risk births",
    "prenatal_all": "prenatal care, all mothers",
    "prenatal_teen": "prenatal care, mothers 15-19",
    "teen_births": "teen births and population",
}
OUTPUT_NAMES = {"cdc_wonder": "cdc_wonder.csv", "maternal_morbidity": "maternal_morbidity.csv",
                "hhs_snap": "hhs_snap.csv", "food_insecurity": "food_insecurity.csv", "dpd_crime": "dpd_crime.csv"}
# sources handled the same way: recognize, convert together, merge by period or replace
GENERIC = {"hhs_snap": hhs_snap, "food_insecurity": food_insecurity, "dpd_crime": dpd_crime}


# ============================================================ the work (no windows involved)
@dataclass
class Detection:
    path: Path
    source: str = ""            # which converter handles it ("" = none)
    table: str = ""
    label: str = ""             # what to show the user
    rows: list = field(default_factory=list)
    skipped: int = 0
    problem: str = ""           # why it cannot be converted ("" = fine)

    @property
    def ok(self) -> bool:
        return bool(self.source) and not self.problem


def _why_not(path: Path) -> str:
    ext = path.suffix.lower()
    if ext in (".shp", ".shx", ".dbf", ".prj", ".cpg", ".sbn", ".sbx"):
        return ("Part of a shapefile set. Select the .shp or .dbf file instead; the records are read from "
                "the .dbf, which must be in the same folder.")
    kind = file_kind(path)
    if kind == "xlsx":
        return "Excel workbook, but not a layout this tool knows."
    if kind == "xls":
        return "Old-format Excel file. Not a layout this tool knows."
    return "Not one of the file types this tool knows."


def detect(path: Path) -> Detection:
    """Work out what a file is from its contents, and convert it in memory."""
    path = Path(path)
    source = ""
    try:
        if cdc_wonder.looks_like_wonder(path):
            source = "cdc_wonder"
            table, rows, skipped = cdc_wonder.convert_file(path)
            if table is None:
                return Detection(path, source, problem="A CDC WONDER export, but not one of the seven tables this tool knows.",
                                 label="CDC WONDER export")
            return Detection(path, source, table, f"CDC WONDER: {WONDER_LABELS.get(table, table)}", rows, skipped)
        if maternal_morbidity.looks_like_workbook(path):
            source = "maternal_morbidity"
            return Detection(path, source, "county_monthly", "Severe maternal morbidity workbook",
                             maternal_morbidity.convert_file(path))
        for name, mod in GENERIC.items():
            if mod.looks_like(path):
                source = name
                return Detection(path, source, "", mod.LABEL, mod.convert([path], Log()))
    except ConversionError as e:
        return Detection(path, source, label="Recognized, but could not be read", problem=str(e))
    except Exception as e:                       # unreadable, locked, corrupt
        return Detection(path, source, label="Could not be opened", problem=f"{type(e).__name__}: {e}")
    return Detection(path, label="Not recognized", problem=_why_not(path))


def _read_existing(path: Path) -> list[dict]:
    if not path.exists():
        return []
    with open(path, newline="", encoding="utf-8") as fh:
        reader = csv.DictReader(fh)
        if reader.fieldnames != STANDARD_COLUMNS:
            raise ConversionError(f"{path.name} already exists in that folder but is not in the standard layout. "
                                  f"Choose another folder, or move that file away first.")
        return list(reader)


def _file_raw(det: Detection, raw_root: Path, stamp: str) -> str:
    """Keep the project's raw folder in step: file the new raw file there and set aside
    the one it replaces, so running convert.py later gives the same result."""
    folder = raw_root / det.source
    folder.mkdir(parents=True, exist_ok=True)
    moved = []
    for old in raw_files(folder):
        if old.resolve() == det.path.resolve():
            continue
        try:
            if det.source == "cdc_wonder":
                same = cdc_wonder.looks_like_wonder(old) and cdc_wonder.convert_file(old)[0] == det.table
            elif det.source == "maternal_morbidity":
                same = maternal_morbidity.looks_like_workbook(old)
            else:
                replaces = getattr(GENERIC[det.source], "replaces", None)
                same = bool(replaces and replaces(old, det.path))
        except Exception:
            same = False
        if same:
            (folder / "_replaced").mkdir(exist_ok=True)
            shutil.move(str(old), str(folder / "_replaced" / f"{stamp}_{old.name}"))
            moved.append(old.name)
    src = det.path
    if det.source in GENERIC and hasattr(GENERIC[det.source], "raw_file"):
        src = GENERIC[det.source].raw_file(det.path) or det.path          # for a shapefile, keep the .dbf
    if src.parent.resolve() != folder.resolve():
        target, n = folder / src.name, 1
        while target.exists():
            target = folder / f"{src.stem}_{n}{src.suffix}"
            n += 1
        shutil.copy2(src, target)
    return f" (set aside: {', '.join(moved)})" if moved else ""


def convert_selected(detections: list[Detection], out_dir: Path, keep_raw: bool = True,
                     raw_root: Path = RAW_ROOT) -> tuple[bool, list[str]]:
    """Write the standard CSVs for the recognized files. Returns (all fine?, messages)."""
    out_dir = Path(out_dir)
    log, lines, fine = Log(), [], True
    stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
    for d in detections:
        if not d.ok:
            fine = False
            lines.append(f"SKIPPED  {d.path.name}: {d.problem}")
            log.add(d.source or "unknown", d.path.name, "skipped", detail=d.problem)

    for source in OUTPUT_NAMES:
        dets = [d for d in detections if d.ok and d.source == source]
        if not dets:
            continue
        target = out_dir / OUTPUT_NAMES[source]
        try:
            if source == "cdc_wonder":
                by_table = {}
                for d in dets:
                    if d.table in by_table:
                        raise ConversionError(f"{by_table[d.table].path.name} and {d.path.name} are both the "
                                              f"'{WONDER_LABELS[d.table]}' table. Select only one of them.")
                    by_table[d.table] = d
                kept = [r for r in _read_existing(target) if r["table"] not in by_table]   # other tables stay
                rows = kept + [r for d in dets for r in d.rows]
                used = dets
            elif source in GENERIC:
                mod, sub = GENERIC[source], Log()
                new_rows = mod.convert([d.path for d in dets], sub)                         # together, so cross-file checks run
                for e in sub.entries:
                    if e["status"] == "superseded":
                        lines.append(f"NOT USED {e['file']}: {e['detail']}")
                periods = {r["period"] for r in new_rows}
                kept = [r for r in _read_existing(target) if r["period"] not in periods] if mod.MERGE == "period" else []
                _read_existing(target)                                                      # layout check
                rows, used = kept + new_rows, dets
            else:
                used = [sorted(dets, key=lambda d: d.path.name)[-1]]                       # newest by name, as convert.py does
                for d in dets:
                    if d is not used[0]:
                        lines.append(f"NOT USED {d.path.name}: a later workbook was also selected ({used[0].path.name})")
                        log.add(source, d.path.name, "superseded", detail=f"later workbook selected: {used[0].path.name}")
                _read_existing(target)                                                      # layout check only
                rows = used[0].rows
            write_standard(target, rows)
        except ConversionError as e:
            fine = False
            lines.append(f"PROBLEM  {e}")
            log.add(source, "", "failed", detail=str(e))
            continue
        for d in used:
            note = _file_raw(d, raw_root, stamp) if keep_raw else ""
            extra = f", {d.skipped} row(s) without a count skipped" if d.skipped else ""
            lines.append(f"OK       {d.path.name}: {d.label}, {len(d.rows)} rows{extra}{note}")
            log.add(source, d.path.name, "converted", d.table, len(d.rows), "via convert_app" + note)
        lines.append(f"WROTE    {target}  ({len(rows)} rows in total)")
    out_dir.mkdir(parents=True, exist_ok=True)
    log.save(out_dir / "conversion_log.csv")
    return fine, lines


# ============================================================ the window
def build_app():
    """Create the window (not yet running). Kept separate from main() so tests can drive it."""
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    class App(tk.Tk):
        def __init__(self):
            super().__init__()
            self.title("CPAL data converter")
            self.geometry("1000x640")
            self.minsize(720, 560)
            self.detections: list[Detection] = []
            self.quiet = False                       # tests set this to skip pop-ups
            self.out_var = tk.StringVar(value=str(DASHBOARD_FOLDER))
            self.keep_raw = tk.BooleanVar(value=True)
            self._build(ttk)
            self._refresh_state()

        # ---- layout
        def _build(self, ttk):
            pad = dict(padx=14, pady=6)
            ttk.Label(self, text="Convert raw data files to standard CSVs", font=("Segoe UI", 15, "bold")).pack(anchor="w", padx=14, pady=(14, 0))
            ttk.Label(self, text="Pick the files as they were delivered. The type of each file is worked out from its contents.",
                      foreground="#4A4F55").pack(anchor="w", padx=14)

            one = ttk.LabelFrame(self, text=" 1. Raw files ")
            one.pack(fill="both", expand=True, **pad)
            bar = ttk.Frame(one); bar.pack(fill="x", padx=10, pady=(8, 4))
            ttk.Button(bar, text="Browse for files…", command=self.browse_files).pack(side="left")
            ttk.Button(bar, text="Clear list", command=self.clear).pack(side="left", padx=8)
            self.count = ttk.Label(bar, text="", foreground="#4A4F55"); self.count.pack(side="right")
            cols = ("file", "type", "status")
            self.tree = ttk.Treeview(one, columns=cols, show="headings", height=8)
            for c, text, w in (("file", "File", 240), ("type", "Detected as", 290), ("status", "Status", 420)):
                self.tree.heading(c, text=text); self.tree.column(c, width=w, anchor="w")
            self.tree.tag_configure("bad", foreground="#A32D2D")
            self.tree.pack(fill="both", expand=True, padx=10, pady=(0, 10))

            two = ttk.LabelFrame(self, text=" 2. Where to save the CSV ")
            two.pack(fill="x", **pad)
            row = ttk.Frame(two); row.pack(fill="x", padx=10, pady=(8, 2))
            ttk.Entry(row, textvariable=self.out_var).pack(side="left", fill="x", expand=True)
            ttk.Button(row, text="Browse…", command=self.browse_out).pack(side="left", padx=(8, 0))
            self.out_note = ttk.Label(two, text="", wraplength=800, justify="left"); self.out_note.pack(anchor="w", padx=10)
            ttk.Checkbutton(two, variable=self.keep_raw,
                            text="Also file the raw files in the project's raw folder, so convert.bat stays in step"
                            ).pack(anchor="w", padx=10, pady=(2, 8))
            self.out_var.trace_add("write", lambda *_: self._refresh_state())

            three = ttk.Frame(self); three.pack(fill="x", **pad)
            self.go = ttk.Button(three, text="Convert", command=self.run_convert); self.go.pack(side="left")
            ttk.Button(three, text="Open output folder", command=self.open_out).pack(side="left", padx=8)
            self.result = tk.Text(self, height=8, wrap="word", state="disabled", font=("Consolas", 9), background="#F6F5F2")
            self.result.pack(fill="both", expand=False, padx=14, pady=(0, 14))

        # ---- actions
        def browse_files(self):
            paths = filedialog.askopenfilenames(title="Choose raw data files", filetypes=[("All files", "*.*")])
            if paths:
                self.add_files(paths)

        def add_files(self, paths):
            known = {d.path.resolve() for d in self.detections}
            for p in map(Path, paths):
                if p.resolve() not in known:
                    known.add(p.resolve())
                    self.detections.append(detect(p))
            self._refresh_state()

        def clear(self):
            self.detections = []
            self._say([])
            self._refresh_state()

        def browse_out(self):
            folder = filedialog.askdirectory(title="Choose the output folder", initialdir=self.out_var.get() or str(ROOT))
            if folder:
                self.out_var.set(str(Path(folder)))

        def open_out(self):
            folder = Path(self.out_var.get())
            if folder.is_dir():
                os.startfile(folder)          # Windows
            elif not self.quiet:
                messagebox.showinfo("CPAL data converter", "That folder does not exist yet. It is created when you convert.")

        def run_convert(self):
            out = self.out_var.get().strip()
            if not out:
                return
            fine, lines = convert_selected(self.detections, Path(out), self.keep_raw.get())
            wrote = any(line.startswith("WROTE") for line in lines)
            if wrote and Path(out).resolve() == DASHBOARD_FOLDER.resolve():
                if LINKED:
                    lines.append("NEXT     Run refresh.bat in cpal_etl to bring the dashboard up to date.")
            self._say(lines)
            if not self.quiet:
                if wrote and fine:
                    messagebox.showinfo("CPAL data converter", "Converted. The CSV files are in the output folder.")
                elif wrote:
                    messagebox.showwarning("CPAL data converter", "Some files were converted and some were not. See the details in the window.")
                else:
                    messagebox.showerror("CPAL data converter", "Nothing was converted. See the details in the window.")

        # ---- display
        def _say(self, lines):
            self.result.configure(state="normal")
            self.result.delete("1.0", "end")
            self.result.insert("end", "\n".join(lines))
            self.result.configure(state="disabled")

        def _refresh_state(self):
            self.tree.delete(*self.tree.get_children())
            for d in self.detections:
                status = f"Ready, {len(d.rows)} rows" if d.ok else d.problem
                self.tree.insert("", "end", values=(d.path.name, d.label, status), tags=() if d.ok else ("bad",))
            ready = [d for d in self.detections if d.ok]
            self.count.configure(text=f"{len(ready)} of {len(self.detections)} file(s) ready" if self.detections else "No files chosen yet")
            names = sorted({OUTPUT_NAMES[d.source] for d in ready})
            out = self.out_var.get().strip()
            if out and Path(out).resolve() == DASHBOARD_FOLDER.resolve():
                note, colour = ("This is the converter's standard folder"
                                + (", which the dashboard reads from." if LINKED else ".")), "#3B6D11"
            else:
                note, colour = (f"This is not the converter's standard folder ({DASHBOARD_FOLDER}). Use it for a copy."
                                + (" The dashboard does not read from it." if LINKED else "")), "#854F0B"
            if names:
                note += "  Will write: " + ", ".join(names) + "."
            self.out_note.configure(text=note, foreground=colour)
            self.go.configure(state="normal" if ready and out else "disabled")

    return App()


def main() -> None:
    build_app().mainloop()


if __name__ == "__main__":
    main()
