"""Dallas Police Department NIBRS crime shapefiles -> standard CSV.

A shapefile is a set of files (.shp, .shx, .dbf, .prj, ...). The crime records are in
the .dbf file, which is read here directly, so no mapping library is needed. You can
point at either the .shp or the .dbf; the other parts are ignored.

The source has one row per victim. Violent crime is counted two ways:
  incidents     distinct incident numbers (crimes)
  victim_rows   rows (victims)
Violent crime follows DPD's own published definition: murder and nonnegligent
manslaughter, aggravated assault (family and non-family), robbery (individual and
business). Quarters are assigned by date of occurrence (Date1).

Tables written:
  violent_crime_quarterly   measures incidents, victim_rows    (City of Dallas)
  offense_quarterly         category = offense, measure victim_rows, for every offense
                            in the extracts (for reference; not all crime in Dallas)

The checks from the original script are kept, because a silent miscount is hard to
notice. Any failure stops the run and lists every problem found.
"""
from __future__ import annotations

import datetime as dt
import re
import struct
from collections import Counter, defaultdict
from pathlib import Path

from .common import ConversionError, row

SOURCE = "dpd_crime"
LABEL = "Dallas Police crime shapefile"
MERGE = "period"
PLACE_ID, PLACE = "4819000", "City of Dallas"
FIELDS = ["IncidentNu", "City", "Date1", "NIBRS_Crim"]
VIOLENT = ["MURDER & NONNEGLIGENT MANSLAUGHTER", "AGG ASSAULT - FV", "AGG ASSAULT - NFV",
           "ROBBERY-INDIVIDUAL", "ROBBERY-BUSINESS"]
KNOWN_EXCLUDED = ["JUSTIFIABLE HOMICIDE", "NEGLIGENT MANSLAUGHTER"]   # look violent, left out on purpose
VIOLENT_PATTERN = re.compile(r"AGG ASSAULT|ROBBERY|MURDER|MANSLAUGHTER|HOMICIDE")
MATERIAL_VOLUME, ABSENCE_THRESHOLD = 100, 5      # for the "same extract scope" check
SHAPEFILE_PARTS = {".shp", ".shx", ".dbf", ".prj", ".cpg", ".sbn", ".sbx", ".qpj", ".xml"}


# ------------------------------------------------------------------ reading .dbf
def _dbf_fields(path: Path):
    """[(name, type, offset, length)] and (record count, header length, record length)."""
    with open(path, "rb") as fh:
        head = fh.read(32)
        if len(head) < 32 or head[0] not in (0x02, 0x03, 0x04, 0x05, 0x30, 0x31, 0x83, 0x8B, 0xF5):
            return None, None
        n, hlen, rlen = struct.unpack("<IHH", head[4:12])
        fields, off = [], 1
        for _ in range(max(0, (hlen - 33) // 32)):
            d = fh.read(32)
            if len(d) < 32 or d[0] == 0x0D:
                break
            name = d[:11].split(b"\x00")[0].decode("ascii", "replace").strip()
            fields.append((name, chr(d[11]), off, d[16]))
            off += d[16]
    return fields, (n, hlen, rlen)


def dbf_for(path: Path):
    """The .dbf holding the records for a file the user pointed at, or None."""
    path = Path(path)
    try:
        with open(path, "rb") as fh:
            magic = fh.read(4)
    except OSError:
        return None
    if magic == b"\x00\x00\x27\x0a":                       # a .shp: use the .dbf beside it
        for cand in (path.with_suffix(".dbf"), path.with_suffix(".DBF")):
            if cand.exists():
                return cand
        return None
    try:
        fields, _ = _dbf_fields(path)
    except Exception:
        return None
    return path if fields and {f[0] for f in fields} >= set(FIELDS) else None


raw_file = dbf_for                                          # the file worth keeping in raw/


def looks_like(path: Path) -> bool:
    return dbf_for(path) is not None


def _date(text: str):
    text = text.strip()
    for fmt in ("%Y%m%d", "%Y-%m-%d", "%Y/%m/%d", "%m/%d/%Y"):
        try:
            return dt.datetime.strptime(text[:10], fmt).date()
        except ValueError:
            pass
    return None


def read_records(dbf: Path) -> list[tuple]:
    """[(incident number, city, occurrence date or None, offense)]"""
    fields, (n, hlen, rlen) = _dbf_fields(dbf)
    pos = {name: (off, length) for name, _, off, length in fields}
    cut = [pos[f] for f in FIELDS]
    out = []
    with open(dbf, "rb") as fh:
        fh.seek(hlen)
        for _ in range(n):
            rec = fh.read(rlen)
            if len(rec) < rlen:
                break
            if rec[:1] == b"*":                             # deleted record
                continue
            inc, city, date, off = (rec[o:o + ln].decode("latin-1").strip() for o, ln in cut)
            out.append((inc, city, _date(date), off))
    return out


def _window(name: str):
    """The period a filename implies, e.g. 'NIBRS_2025_Q3' -> (label, first day, last day)."""
    y = re.search(r"20\d{2}", name)
    if not y:
        return None
    year, q = int(y.group()), re.search(r"Q([1-4])", name)
    if not q:
        return str(year), dt.date(year, 1, 1), dt.date(year, 12, 31)
    m = (int(q.group(1)) - 1) * 3 + 1
    end = dt.date(year + (m + 3 > 12), (m + 3 - 1) % 12 + 1, 1) - dt.timedelta(days=1)
    return f"{year} Q{q.group(1)}", dt.date(year, m, 1), end


def _quarter(d: dt.date) -> tuple[int, int]:
    return d.year, (d.month - 1) // 3 + 1


# ------------------------------------------------------------------ converting
def convert(files: list[Path], log) -> list[dict]:
    dbfs = {}
    for path in files:
        d = dbf_for(path)
        if d is not None:
            dbfs[d.resolve()] = d
        elif Path(path).suffix.lower() not in SHAPEFILE_PARTS:
            log.add(SOURCE, Path(path).name, "ignored", detail="not a crime shapefile")
    if not dbfs:
        return []

    problems, data = [], {}
    for d in sorted(dbfs.values(), key=lambda p: p.name):
        try:
            recs = read_records(d)
        except Exception as e:
            problems.append(f"{d.name}: could not be read ({type(e).__name__}: {e})")
            continue
        data[d.name] = recs
        offenses = {r[3] for r in recs}
        missing = [v for v in VIOLENT if v not in offenses]
        if missing:
            problems.append(f"{d.name}: missing offense name(s) {'; '.join(missing)}. DPD may have changed the wording.")
        no_date = sum(1 for r in recs if r[2] is None)
        if no_date:
            problems.append(f"{d.name}: {no_date} row(s) have no usable Date1")
        win = _window(d.name)
        if win:
            outside = sum(1 for r in recs if r[2] is not None and not (win[1] <= r[2] <= win[2]))
            if outside:
                problems.append(f"{d.name}: {outside} row(s) are dated outside {win[0]}, the period its name implies")
        if any(r[1] and r[1].lower() != "dallas" for r in recs):
            problems.append(f"{d.name}: has rows with a City other than Dallas")
    if not data:
        raise ConversionError("No crime file could be read:\n  - " + "\n  - ".join(problems))

    everything = [r for recs in data.values() for r in recs]
    seen = {r[3] for r in everything if VIOLENT_PATTERN.search(r[3])}
    unexpected = sorted(seen - set(VIOLENT) - set(KNOWN_EXCLUDED))
    if unexpected:
        problems.append("unexpected violent-looking offense name(s): " + "; ".join(unexpected))

    # same extract scope: a sizeable offense category should not be absent from one file
    totals, per_file = Counter(r[3] for r in everything), {f: Counter(r[3] for r in recs) for f, recs in data.items()}
    scope = sorted(cat for cat, tot in totals.items() if tot >= MATERIAL_VOLUME and any(
        per_file[f][cat] == 0 and tot * len(recs) / len(everything) >= ABSENCE_THRESHOLD for f, recs in data.items()))
    if scope:
        problems.append("extract scope differs across files; missing from at least one file: " + "; ".join(scope))

    files_of = defaultdict(set)
    for f, recs in data.items():
        for r in recs:
            files_of[r[0]].add(f)
    twice = sum(1 for v in files_of.values() if len(v) > 1)
    if twice:
        problems.append(f"{twice} incident(s) appear in more than one file, so they would be counted twice")

    violent = [r for r in everything if r[3] in VIOLENT and r[2] is not None]
    dates = defaultdict(set)
    for r in violent:
        dates[r[0]].add(r[2])
    if any(len(v) > 1 for v in dates.values()):
        problems.append("some violent incidents carry more than one Date1")

    victims, incidents = Counter(), defaultdict(set)
    for inc, _, date, _ in violent:
        victims[_quarter(date)] += 1
        incidents[_quarter(date)].add(inc)
    if not victims:
        problems.append("no violent crime rows were found")
    if problems:
        raise ConversionError("The crime files did not pass the checks:\n  - " + "\n  - ".join(problems))

    def base(q):
        year, n = q
        return (PLACE_ID, PLACE, f"{year}Q{n}", f"{year}-{(n - 1) * 3 + 1:02d}-01", "quarterly")

    rows = []
    for q in sorted(victims):
        rows.append(row(SOURCE, "violent_crime_quarterly", *base(q), "", "incidents", len(incidents[q]), "(all files)"))
        rows.append(row(SOURCE, "violent_crime_quarterly", *base(q), "", "victim_rows", victims[q], "(all files)"))
    by_offense = Counter((_quarter(r[2]), r[3]) for r in everything if r[2] is not None)
    for (q, offense), n in sorted(by_offense.items()):
        rows.append(row(SOURCE, "offense_quarterly", *base(q), offense, "victim_rows", n, "(all files)"))
    for f, recs in data.items():
        v = [r for r in recs if r[3] in VIOLENT]
        log.add(SOURCE, f, "converted", "violent_crime_quarterly", len(recs),
                f"{len({r[0] for r in v})} violent crimes, {len(v)} victim rows")
    return rows


def find_files(folder: Path) -> list[Path]:
    """Crime files are often kept in year subfolders, so look in those too."""
    if not folder.is_dir():
        return []
    return sorted(p for p in folder.rglob("*") if p.is_file() and p.suffix.lower() == ".dbf"
                  and "_replaced" not in p.parts and not p.name.startswith(("~$", ".")))
