"""Run by GitHub Actions (or locally): merge EOD files waiting in eod/incoming/ into the master.

    python process_eod_cli.py [--dry-run] [--keep-dates]
"""
from __future__ import annotations

import argparse
import shutil
import sys
from datetime import date
from pathlib import Path

import config
import freight
from master_writer import append_claims


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--keep-dates", action="store_true")
    a = ap.parse_args()
    files = sorted(p for p in Path(config.INCOMING_DIR).glob("*.xlsx") if not p.name.startswith("~$"))
    if not files:
        print("No EOD files in", config.INCOMING_DIR)
        return 0
    master = Path(config.MASTER_PATH)
    mb = master.read_bytes()
    rep = freight.build_report([(p.name, str(p)) for p in files], mb, fix_dates=not a.keep_dates)
    print(f"files {len(files)} | report date {rep.report_date} | new {len(rep.new_rows)} | already in master {len(rep.duplicates)}")
    for w in rep.warnings: print("WARNING:", w)
    for e in rep.errors:   print("ERROR:  ", e)
    if rep.errors:
        print("Fix the errors and push again. Nothing was written.")
        return 1
    if a.dry_run:
        return 0
    if rep.new_rows:
        master.write_bytes(append_claims(mb, rep.new_rows))
    done = Path(config.PROCESSED_DIR) / date.today().isoformat()
    done.mkdir(parents=True, exist_ok=True)
    for p in files:
        shutil.move(str(p), done / p.name)
    return 0


if __name__ == "__main__":
    sys.exit(main())
