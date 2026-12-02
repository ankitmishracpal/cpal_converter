"""convert.py - turn raw data files into standard CSVs.

    python convert.py                  convert every source
    python convert.py cdc_wonder       convert one source

Drop raw files, exactly as delivered, into raw/<source>/. Filenames and extensions do
not matter: each converter recognizes its files by what is inside them. Results go to
standard/<source>.csv, all in the same layout, and every file handled is recorded in
standard/conversion_log.csv.

If a file cannot be converted, that source's CSV is left as it was and the problem is
printed. Needs Python 3.9+ and the openpyxl package.
"""
from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))

from converters import CONVERTERS                                   # noqa: E402
from converters.common import ConversionError, Log, raw_files, write_standard   # noqa: E402


def main(argv: list[str]) -> int:
    wanted = argv or list(CONVERTERS)
    unknown = [s for s in wanted if s not in CONVERTERS]
    if unknown:
        print(f"Unknown source: {', '.join(unknown)}. Choose from: {', '.join(CONVERTERS)}")
        return 2
    raw_root, out_root = ROOT / "raw", ROOT / "standard"
    log, failed = Log(), False
    for source in wanted:
        folder = raw_root / source
        module = CONVERTERS[source]
        files = module.find_files(folder) if hasattr(module, "find_files") else raw_files(folder)   # crime looks in subfolders
        print(f"\n{source}: {len(files)} file(s) in {folder.relative_to(ROOT)}")
        if not files:
            print("  nothing to convert")
            log.add(source, "", "warning", detail="drop folder is empty or missing")
            continue
        try:
            rows = CONVERTERS[source].convert(files, log)
        except ConversionError as e:
            failed = True
            log.add(source, "", "failed", detail=str(e))
            print(f"  PROBLEM  {e}")
            print(f"  standard/{source}.csv was left unchanged.")
            continue
        for e in log.entries:
            if e["source"] == source:
                what = f"{e['table']}: {e['rows']} rows" if e["status"] == "converted" else e["detail"]
                print(f"  {e['status']:<12} {e['file'] or '-':<55} {what}")
        if rows:
            write_standard(out_root / f"{source}.csv", rows)
            print(f"  wrote standard/{source}.csv ({len(rows)} rows)")
        else:
            print("  no recognized files, nothing written")
    log.save(out_root / "conversion_log.csv")
    print("\nSome sources failed. See the problems above." if failed else "\nDone.")
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
