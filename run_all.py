"""Run the whole pipeline: ETL -> SQL -> stats -> charts -> Excel -> verify -> reports.

Usage:  python run_all.py      (from the project folder, with the venv's Python)
"""
from __future__ import annotations

import subprocess
import sys
import time
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent
RAW = ROOT / "data" / "raw"
STEPS = [
    ("ETL + data quality", "scripts/etl.py"),
    ("SQL analysis (DuckDB)", "scripts/run_sql.py"),
    ("Statistical tests", "scripts/stats_tests.py"),
    ("Charts", "scripts/make_charts.py"),
    ("Excel workbook", "scripts/build_excel.py"),
    ("Excel formula verification", "scripts/verify_excel.py"),
    ("Memo, README findings, resume bullets", "scripts/write_reports.py"),
]


def ensure_raw_data() -> None:
    RAW.mkdir(parents=True, exist_ok=True)
    if list(RAW.glob("*.csv")):
        return
    for z in (RAW / "archive.zip", ROOT / "archive.zip", ROOT.parent / "archive.zip"):
        if z.exists():
            with zipfile.ZipFile(z) as zf:
                members = [m for m in zf.namelist() if m.lower().endswith(".csv")]
                for m in members:
                    target = RAW / Path(m).name
                    target.write_bytes(zf.read(m))
            print(f"[run_all] extracted {', '.join(Path(m).name for m in members)} from {z}")
            return
    sys.exit("[run_all] No CSV in data/raw and no archive.zip found. Download the Kaggle dataset "
             "faviovaz/marketing-ab-testing and put marketing_AB.csv in data/raw/.")


def main() -> None:
    ensure_raw_data()
    t0 = time.time()
    for i, (name, script) in enumerate(STEPS, start=1):
        print(f"\n=== [{i}/{len(STEPS)}] {name} ===", flush=True)
        t = time.time()
        res = subprocess.run([sys.executable, str(ROOT / script)], cwd=ROOT / "scripts")
        if res.returncode != 0:
            sys.exit(f"[run_all] step failed: {script} (exit {res.returncode})")
        print(f"    done in {time.time() - t:.1f}s")
    print(f"\n[run_all] pipeline finished in {time.time() - t0:.1f}s")


if __name__ == "__main__":
    main()
