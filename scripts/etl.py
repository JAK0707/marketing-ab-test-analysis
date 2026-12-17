"""Step 1 - ETL + data quality.

Reads the raw Kaggle CSV, cleans column names, validates the data, adds derived
columns and writes data/processed/ab_clean.{csv,parquet} plus
docs/data_quality_report.md.
"""
from __future__ import annotations

import re
import sys

import numpy as np
import pandas as pd

from common import (ADS_BUCKETS, CLEAN_CSV, CLEAN_PARQUET, DAY_ORDER, DAYPARTS,
                    DOCS_DIR, DQ_JSON, ensure_dirs, find_raw_csv, fmt_int, write_json)

RENAME = {
    "user id": "user_id",
    "test group": "test_group",
    "converted": "converted",
    "total ads": "total_ads",
    "most ads day": "most_ads_day",
    "most ads hour": "most_ads_hour",
}
EXPECTED_SPLIT = {"ad": 0.96, "psa": 0.04}


def snake(name: str) -> str:
    name = name.strip().lower()
    name = re.sub(r"[^0-9a-z]+", "_", name)
    return name.strip("_")


def bucket_ads(total_ads: pd.Series) -> tuple[pd.Series, pd.Series]:
    labels = pd.Series(pd.NA, index=total_ads.index, dtype="object")
    order = pd.Series(pd.NA, index=total_ads.index, dtype="Int64")
    for i, (label, lo, hi) in enumerate(ADS_BUCKETS, start=1):
        mask = total_ads >= lo if hi is None else total_ads.between(lo, hi)
        labels[mask] = label
        order[mask] = i
    return labels, order


def daypart(hour: pd.Series) -> pd.Series:
    out = pd.Series(pd.NA, index=hour.index, dtype="object")
    for label, lo, hi in DAYPARTS:
        out[hour.between(lo, hi)] = label
    return out


def main() -> dict:
    ensure_dirs()
    raw_path = find_raw_csv()
    raw = pd.read_csv(raw_path)
    raw_cols = list(raw.columns)
    print(f"[etl] read {raw_path.name}: {len(raw):,} rows, columns={raw_cols}")

    # ---- column cleaning -------------------------------------------------
    index_cols = [c for c in raw.columns if c.startswith("Unnamed") or c.strip() == ""]
    df = raw.drop(columns=index_cols)
    df.columns = [snake(c) for c in df.columns]
    expected = list(RENAME.values())
    missing = [c for c in expected if c not in df.columns]
    if missing:
        sys.exit(f"[etl] missing expected columns after cleaning: {missing}")
    df = df[expected]

    # ---- data quality checks ---------------------------------------------
    n_rows = len(df)
    nulls = df.isna().sum().to_dict()
    dup_user_ids = int(df["user_id"].duplicated().sum())
    dup_rows = int(df.duplicated().sum())

    conv_values = sorted(map(str, df["converted"].unique()))
    groups = df["test_group"].value_counts().to_dict()
    split = {g: n / n_rows for g, n in groups.items()}
    days_found = sorted(df["most_ads_day"].unique(), key=lambda d: DAY_ORDER.get(d, 99))
    unknown_days = [d for d in days_found if d not in DAY_ORDER]

    impossible = {
        "total_ads <= 0": int((df["total_ads"] <= 0).sum()),
        "most_ads_hour outside 0-23": int((~df["most_ads_hour"].between(0, 23)).sum()),
        "most_ads_day not a weekday name": int(df["most_ads_day"].isin(unknown_days).sum()),
        "test_group not in {ad, psa}": int((~df["test_group"].isin(["ad", "psa"])).sum()),
        "converted not boolean": int((~df["converted"].isin([True, False])).sum()),
        "user_id <= 0": int((df["user_id"] <= 0).sum()),
    }

    ads_desc = df["total_ads"].describe(percentiles=[0.25, 0.5, 0.75, 0.9, 0.99]).to_dict()
    hour_range = (int(df["most_ads_hour"].min()), int(df["most_ads_hour"].max()))
    n_hours = int(df["most_ads_hour"].nunique())

    # Remove rows that fail validation (none expected; logged either way).
    bad = (
        df.isna().any(axis=1)
        | (df["total_ads"] <= 0)
        | ~df["most_ads_hour"].between(0, 23)
        | ~df["most_ads_day"].isin(DAY_ORDER)
        | ~df["test_group"].isin(["ad", "psa"])
    )
    n_bad = int(bad.sum())
    df = df[~bad].drop_duplicates(subset="user_id", keep="first").copy()
    n_removed_dups = n_rows - n_bad - len(df)

    # ---- derived columns ---------------------------------------------------
    df["converted"] = df["converted"].astype(bool)
    df["converted_int"] = df["converted"].astype("int8")
    df["ads_bucket"], df["ads_bucket_order"] = bucket_ads(df["total_ads"])
    df["day_order"] = df["most_ads_day"].map(DAY_ORDER).astype("int8")
    df["daypart"] = daypart(df["most_ads_hour"])
    assert df["ads_bucket"].notna().all() and df["daypart"].notna().all()

    df = df.reset_index(drop=True)  # keep the original file order
    df.to_csv(CLEAN_CSV, index=False)
    df.to_parquet(CLEAN_PARQUET, index=False)
    print(f"[etl] wrote {CLEAN_CSV.name} and {CLEAN_PARQUET.name}: {len(df):,} rows")

    dq = {
        "raw_file": raw_path.name,
        "raw_columns": raw_cols,
        "dropped_index_columns": index_cols,
        "clean_columns": list(df.columns),
        "rows_raw": n_rows,
        "rows_clean": len(df),
        "rows_removed_invalid": n_bad,
        "rows_removed_duplicate_user_id": n_removed_dups,
        "nulls": {k: int(v) for k, v in nulls.items()},
        "duplicate_user_ids": dup_user_ids,
        "duplicate_rows": dup_rows,
        "converted_values": conv_values,
        "group_counts": {k: int(v) for k, v in groups.items()},
        "group_split": split,
        "days_found": days_found,
        "hour_range": hour_range,
        "n_distinct_hours": n_hours,
        "impossible_values": impossible,
        "total_ads_describe": ads_desc,
        "ads_bucket_counts": df["ads_bucket"].value_counts().reindex([b[0] for b in ADS_BUCKETS]).to_dict(),
        "daypart_counts": df["daypart"].value_counts().reindex([d[0] for d in DAYPARTS]).to_dict(),
    }
    write_json(DQ_JSON, dq)
    write_report(dq)
    return dq


def write_report(dq: dict) -> None:
    def status(ok: bool) -> str:
        return "PASS" if ok else "CHECK"

    n = dq["rows_raw"]
    split = dq["group_split"]
    split_dev = max(abs(split.get(g, 0) - e) for g, e in EXPECTED_SPLIT.items())
    desc = dq["total_ads_describe"]
    lines = [
        "# Data Quality Report",
        "",
        "_Generated by `scripts/etl.py`. All figures are computed from the raw file._",
        "",
        f"- **Source file:** `data/raw/{dq['raw_file']}` (Kaggle: faviovaz/marketing-ab-testing)",
        f"- **Raw rows:** {fmt_int(n)} | **Clean rows:** {fmt_int(dq['rows_clean'])}",
        f"- **Raw columns:** {', '.join(f'`{c}`' for c in dq['raw_columns'])}",
        f"- **Dropped index column(s):** {', '.join(f'`{c}`' for c in dq['dropped_index_columns']) or 'none'}",
        f"- **Clean columns:** {', '.join(f'`{c}`' for c in dq['clean_columns'])}",
        "",
        "## Checks",
        "",
        "| Check | Result | Status |",
        "|---|---|---|",
        f"| Null values (all columns) | {sum(dq['nulls'].values()):,} | {status(sum(dq['nulls'].values()) == 0)} |",
        f"| Duplicate `user_id`s | {dq['duplicate_user_ids']:,} | {status(dq['duplicate_user_ids'] == 0)} |",
        f"| Fully duplicated rows | {dq['duplicate_rows']:,} | {status(dq['duplicate_rows'] == 0)} |",
    ]
    for k, v in dq["impossible_values"].items():
        lines.append(f"| Impossible values: {k} | {v:,} | {status(v == 0)} |")
    lines += [
        f"| `converted` distinct values | {', '.join(dq['converted_values'])} | {status(set(dq['converted_values']) <= {'True', 'False'})} |",
        f"| `most_ads_hour` range | {dq['hour_range'][0]}-{dq['hour_range'][1]} ({dq['n_distinct_hours']} distinct hours) | {status(dq['hour_range'] == (0, 23))} |",
        f"| `most_ads_day` values | {', '.join(dq['days_found'])} | {status(len(dq['days_found']) == 7)} |",
        f"| Group split vs expected 96/4 | ad {split.get('ad', 0) * 100:.2f}% / psa {split.get('psa', 0) * 100:.2f}% (max deviation {split_dev * 100:.3f} pp) | {status(split_dev < 0.005)} |",
        f"| Rows removed (invalid / duplicate) | {dq['rows_removed_invalid']:,} / {dq['rows_removed_duplicate_user_id']:,} | {status(dq['rows_removed_invalid'] + dq['rows_removed_duplicate_user_id'] == 0)} |",
        "",
        "## Group sizes",
        "",
        "| Group | Users | Share |",
        "|---|---:|---:|",
    ]
    for g, c in dq["group_counts"].items():
        lines.append(f"| {g} | {c:,} | {split[g] * 100:.2f}% |")
    lines += [
        "",
        "The 96/4 split is the experiment's intended allocation (most users see the real ad; a small",
        "holdout sees a public-service announcement). It is not a sample-ratio mismatch; see",
        "`docs/statistical_tests.md` for the formal check against the planned ratio.",
        "",
        "## `total_ads` distribution",
        "",
        "| Stat | Value |",
        "|---|---:|",
    ]
    for k in ["min", "25%", "50%", "75%", "90%", "99%", "max", "mean", "std"]:
        lines.append(f"| {k} | {desc[k]:,.2f} |")
    lines += [
        "",
        "The distribution is heavily right-skewed (a few users saw well over a thousand ads), which is why",
        "the analysis uses exposure buckets and `log(total_ads)` rather than the raw count.",
        "",
        "## Derived columns",
        "",
        "| Column | Definition |",
        "|---|---|",
        "| `converted_int` | 1 if `converted` is True, else 0 |",
        "| `ads_bucket` | " + ", ".join(b[0] for b in ADS_BUCKETS) + " (bins of `total_ads`) |",
        "| `ads_bucket_order` | 1-6, sort key for `ads_bucket` |",
        "| `day_order` | Monday = 1 ... Sunday = 7 |",
        "| `daypart` | night 0-5, morning 6-11, afternoon 12-17, evening 18-23 (from `most_ads_hour`) |",
        "",
        "| Ads bucket | Users |",
        "|---|---:|",
    ]
    for k, v in dq["ads_bucket_counts"].items():
        lines.append(f"| {k} | {int(v):,} |")
    lines += ["", "| Daypart | Users |", "|---|---:|"]
    for k, v in dq["daypart_counts"].items():
        lines.append(f"| {k} | {int(v):,} |")
    lines += [
        "",
        "## Caveats",
        "",
        "- `most_ads_day` / `most_ads_hour` record when a user saw the *most* ads, not when they converted.",
        "- There is no timestamp, cost, revenue or demographic field; ROI therefore relies on explicit assumptions.",
        "",
    ]
    (DOCS_DIR / "data_quality_report.md").write_text("\n".join(lines), encoding="utf-8")
    print("[etl] wrote docs/data_quality_report.md")


if __name__ == "__main__":
    main()
