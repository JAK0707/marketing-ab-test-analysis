"""Shared paths, constants and helpers used by every pipeline step."""
from __future__ import annotations

import json
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
RAW_DIR = ROOT / "data" / "raw"
PROC_DIR = ROOT / "data" / "processed"
SQL_DIR = ROOT / "sql"
DOCS_DIR = ROOT / "docs"
CHARTS_DIR = DOCS_DIR / "charts"
EXCEL_DIR = ROOT / "excel"

RAW_CSV_NAME = "marketing_AB.csv"
CLEAN_CSV = PROC_DIR / "ab_clean.csv"
CLEAN_PARQUET = PROC_DIR / "ab_clean.parquet"
DQ_JSON = PROC_DIR / "data_quality.json"
STATS_JSON = PROC_DIR / "stats_results.json"
SQL_RESULTS_DIR = PROC_DIR / "sql_results"
WORKBOOK = EXCEL_DIR / "AB_Test_Campaign_Analysis.xlsx"

# --------------------------------------------------------------------------
# ROI ASSUMPTIONS (NOT DATA). The dataset contains no cost or revenue fields.
# These defaults seed the yellow input cells on the Excel "Assumptions" sheet
# and the scenario numbers quoted in the memo/README. Change them there.
# --------------------------------------------------------------------------
ASSUMED_CPM_INR = 150.0            # cost per 1,000 ad impressions (INR)
ASSUMED_REVENUE_PER_CONV_INR = 800.0  # revenue per conversion (INR)
SENSITIVITY_CPM = [100, 150, 200, 250]
SENSITIVITY_REVENUE = [400, 600, 800, 1000]

ALPHA = 0.05
TARGET_POWER = 0.80
SLOT_MIN_USERS = 1000

DAY_ORDER = {
    "Monday": 1, "Tuesday": 2, "Wednesday": 3, "Thursday": 4,
    "Friday": 5, "Saturday": 6, "Sunday": 7,
}

# (label, lower bound inclusive, upper bound inclusive)
ADS_BUCKETS = [
    ("1-9", 1, 9),
    ("10-24", 10, 24),
    ("25-49", 25, 49),
    ("50-99", 50, 99),
    ("100-249", 100, 249),
    ("250+", 250, None),
]

DAYPARTS = [  # (label, first hour, last hour)
    ("night", 0, 5),
    ("morning", 6, 11),
    ("afternoon", 12, 17),
    ("evening", 18, 23),
]


def ensure_dirs() -> None:
    for d in (RAW_DIR, PROC_DIR, DOCS_DIR, CHARTS_DIR, EXCEL_DIR, SQL_RESULTS_DIR):
        d.mkdir(parents=True, exist_ok=True)


def find_raw_csv() -> Path:
    """Return the raw CSV. Prefer marketing_AB.csv, else the only CSV present."""
    preferred = RAW_DIR / RAW_CSV_NAME
    if preferred.exists():
        return preferred
    csvs = sorted(RAW_DIR.glob("*.csv"))
    if len(csvs) == 1:
        return csvs[0]
    raise FileNotFoundError(
        f"Expected {RAW_CSV_NAME} (or exactly one CSV) in {RAW_DIR}; found {csvs}. "
        "Unzip archive.zip into data/raw first."
    )


def load_clean():
    import pandas as pd

    df = pd.read_parquet(CLEAN_PARQUET)
    return df


def write_json(path: Path, obj) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(obj, indent=2, default=_json_default), encoding="utf-8")


def read_json(path: Path):
    return json.loads(path.read_text(encoding="utf-8"))


def _json_default(o):
    import numpy as np

    if isinstance(o, (np.integer,)):
        return int(o)
    if isinstance(o, (np.floating,)):
        return float(o)
    if isinstance(o, (np.bool_,)):
        return bool(o)
    raise TypeError(type(o))


def roi_scenario(n_audience: float, avg_ads_per_user: float, abs_lift: float,
                 cpm: float = ASSUMED_CPM_INR,
                 revenue_per_conv: float = ASSUMED_REVENUE_PER_CONV_INR) -> dict:
    """Same arithmetic as the Excel ROI_Scenario sheet (kept in one place)."""
    impressions = n_audience * avg_ads_per_user
    ad_cost = impressions / 1000.0 * cpm
    incr_conv = n_audience * abs_lift
    incr_rev = incr_conv * revenue_per_conv
    roi = (incr_rev - ad_cost) / ad_cost
    breakeven_rev = ad_cost / incr_conv
    return {
        "audience": n_audience,
        "impressions": impressions,
        "ad_cost": ad_cost,
        "incremental_conversions": incr_conv,
        "incremental_revenue": incr_rev,
        "net_return": incr_rev - ad_cost,
        "roi": roi,
        "breakeven_revenue_per_conversion": breakeven_rev,
        "cost_per_incremental_conversion": ad_cost / incr_conv,
        "cpm": cpm,
        "revenue_per_conversion": revenue_per_conv,
    }


def fmt_int(x) -> str:
    return f"{int(round(x)):,}"


def fmt_pct(x, d: int = 2) -> str:
    return f"{x * 100:.{d}f}%"


def fmt_inr(x, d: int = 0) -> str:
    return f"₹{x:,.{d}f}"


def fmt_power(x: float) -> str:
    """Power as a percentage; never rounds up to a misleading 100%."""
    return "> 99.9%" if x > 0.999 else f"{x * 100:.1f}%"


def fmt_p(p: float) -> str:
    """Readable p-value without scientific notation."""
    if p < 0.0001:
        return "< 0.0001"
    return f"{p:.4f}"
