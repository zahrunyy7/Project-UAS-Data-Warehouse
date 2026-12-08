"""Automated Data Warehouse & ETL Verification Suite for Specialty Coffee.

Validates:
1. Minimum record volume (>= 250) and uniqueness of natural keys (review_slug_nk).
2. Referential integrity across all Star Schema CSV files (zero orphan FKs, zero NaN keys).
3. Numerical reconciliation between cleaned dataset and fact table.
4. Date dimension multi-month health.
5. SQLite foreign key check, table parity, and database integrity check.
"""

from __future__ import annotations

import sqlite3
import sys
from pathlib import Path

import pandas as pd

BASE_DIR = Path(__file__).resolve().parent.parent
CLEANED_PATH = BASE_DIR / "data" / "processed" / "dataset_cleaned.csv"
WAREHOUSE_DIR = BASE_DIR / "data" / "warehouse"
SQLITE_PATH = WAREHOUSE_DIR / "dw_specialty_coffee.sqlite"


def main() -> int:
    """Run all coffee warehouse integrity assertions."""
    df_clean = pd.read_csv(CLEANED_PATH)
    dim_date = pd.read_csv(WAREHOUSE_DIR / "dim_date.csv")
    dim_roaster = pd.read_csv(WAREHOUSE_DIR / "dim_roaster.csv")
    dim_origin = pd.read_csv(WAREHOUSE_DIR / "dim_origin.csv")
    dim_prof = pd.read_csv(WAREHOUSE_DIR / "dim_coffee_profile.csv")
    fact = pd.read_csv(WAREHOUSE_DIR / "fact_coffee_review.csv")

    # 1. Volume & natural key uniqueness
    assert len(df_clean) >= 250, f"Expected >= 250 cleaned rows, got {len(df_clean)}"
    dup_nk = int(df_clean["review_slug_nk"].duplicated().sum())
    assert dup_nk == 0, f"Found {dup_nk} duplicate review_slug_nk in dataset_cleaned.csv"

    # 2. Referential integrity across CSV Star Schema
    key_pairs = [
        ("date_key", dim_date, "date_key"),
        ("roaster_key", dim_roaster, "roaster_key"),
        ("origin_key", dim_origin, "origin_key"),
        ("coffee_profile_key", dim_prof, "coffee_profile_key"),
    ]
    assert fact["review_fact_id"].isna().sum() == 0, "Null review_fact_id in fact_coffee_review"
    assert fact["review_fact_id"].duplicated().sum() == 0, "Duplicate review_fact_id"

    for fk_col, dim_df, pk_col in key_pairs:
        assert dim_df[pk_col].isna().sum() == 0, f"Null PK {pk_col} in dimension"
        assert dim_df[pk_col].duplicated().sum() == 0, f"Duplicate PK {pk_col} in dimension"
        assert fact[fk_col].isna().sum() == 0, f"Null FK {fk_col} in fact_coffee_review"
        orphan_count = int((~fact[fk_col].isin(dim_df[pk_col])).sum())
        assert orphan_count == 0, f"Found {orphan_count} orphan foreign keys for {fk_col}"

    # 3. Numerical reconciliation
    assert len(fact) == len(df_clean), f"Fact rows ({len(fact)}) != cleaned rows ({len(df_clean)})"
    clean_p_sum = float(df_clean["price_per_100g_usd"].fillna(0).sum())
    fact_p_sum = float(fact["price_per_100g_usd"].fillna(0).sum())
    assert abs(clean_p_sum - fact_p_sum) < 0.01, (
        f"Price reconciliation mismatch: clean={clean_p_sum}, fact={fact_p_sum}"
    )
    clean_r_sum = int(df_clean["rating_score"].sum())
    fact_r_sum = int(fact["rating_score"].sum())
    assert clean_r_sum == fact_r_sum, f"Rating sum mismatch: clean={clean_r_sum}, fact={fact_r_sum}"
    assert int(fact["review_count"].sum()) == len(fact), "review_count must equal 1 per row"

    # 4. Date dimension health
    assert len(dim_date) > 1, f"Expected > 1 distinct months in dim_date, got {len(dim_date)}"

    # 5. SQLite Integrity & Foreign Key Check
    assert SQLITE_PATH.exists(), f"SQLite database missing at {SQLITE_PATH}"
    conn = sqlite3.connect(SQLITE_PATH)
    try:
        conn.execute("PRAGMA foreign_keys = ON;")
        fk_errors = conn.execute("PRAGMA foreign_key_check;").fetchall()
        assert len(fk_errors) == 0, f"SQLite foreign_key_check failed: {fk_errors}"

        integrity_res = conn.execute("PRAGMA integrity_check;").fetchone()
        assert integrity_res and integrity_res[0] == "ok", f"SQLite integrity_check failed: {integrity_res}"

        expected_counts = {
            "dim_date": len(dim_date),
            "dim_roaster": len(dim_roaster),
            "dim_origin": len(dim_origin),
            "dim_coffee_profile": len(dim_prof),
            "fact_coffee_review": len(fact),
        }
        for table, expected in expected_counts.items():
            actual = conn.execute(f"SELECT COUNT(*) FROM {table};").fetchone()[0]
            assert actual == expected, f"SQLite table {table} count {actual} != CSV {expected}"
    finally:
        conn.close()

    print("ALL COFFEE WAREHOUSE VERIFICATION CHECKS PASSED!")
    print(f"- Clean & Fact rows     : {len(fact)}")
    print(f"- Distinct months       : {len(dim_date)}")
    print(f"- Roasters / Origins    : {len(dim_roaster)} / {len(dim_origin)}")
    print(f"- Coffee Profiles       : {len(dim_prof)}")
    print(f"- Avg Rating Score      : {fact['rating_score'].mean():.2f}")
    print(f"- Price/100g Sum (USD)  : {fact_p_sum:,.2f}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
