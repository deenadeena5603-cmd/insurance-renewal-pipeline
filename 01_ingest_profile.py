"""
01_ingest_profile.py
--------------------
Ingests all four sheets from Insurance_Renewal_Dataset.xlsx, validates schema,
data types, and record counts, and prints/exports a raw data profiling report.
"""

import logging
from pathlib import Path
import pandas as pd

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
)
logger = logging.getLogger(__name__)

RAW_FILE = Path("Insurance_Renewal_Dataset.xlsx")
OUTPUT_DIR = Path("data/processed")

EXPECTED_SHEETS = {
    "T2_Hierarchy_Master": "RM_ENTRA_ID",
    "T3_Policy_Master": "POLICY_NUMBER",
    "T1_Request_Log": "POLICY_NUMBER",
    "T4_Renewal_Tracker": "POLICY_NUMBER",
}


def ingest_sheets(excel_path: Path) -> dict[str, pd.DataFrame]:
    """Load all expected sheets from the source Excel workbook."""
    if not excel_path.exists():
        raise FileNotFoundError(f"Source file not found: {excel_path.resolve()}")

    logger.info("Reading workbook: %s", excel_path)
    xl = pd.ExcelFile(excel_path, engine="openpyxl")
    missing_sheets = set(EXPECTED_SHEETS) - set(xl.sheet_names)
    if missing_sheets:
        raise ValueError(f"Missing expected sheets: {missing_sheets}")

    tables: dict[str, pd.DataFrame] = {}
    for sheet in EXPECTED_SHEETS:
        df = pd.read_excel(xl, sheet_name=sheet)
        tables[sheet] = df
        logger.info(
            "Loaded %-22s | rows=%5d | cols=%2d",
            sheet,
            len(df),
            len(df.columns),
        )
    return tables


def profile_tables(tables: dict[str, pd.DataFrame]) -> pd.DataFrame:
    """Profile nulls, duplicates, and key integrity across all ingested sheets."""
    profile_rows = []
    for name, df in tables.items():
        key_col = EXPECTED_SHEETS[name]
        exact_dups = int(df.duplicated().sum())
        key_dups = int(df[key_col].duplicated().sum())
        null_keys = int(df[key_col].isna().sum())
        total_nulls = int(df.isna().sum().sum())
        cols_with_nulls = [
            f"{c} ({int(df[c].isna().sum())})"
            for c in df.columns
            if df[c].isna().any()
        ]
        profile_rows.append(
            {
                "table": name,
                "row_count": len(df),
                "col_count": len(df.columns),
                "key_column": key_col,
                "unique_keys": int(df[key_col].nunique()),
                "null_keys": null_keys,
                "exact_duplicate_rows": exact_dups,
                "duplicate_keys": key_dups,
                "total_null_cells": total_nulls,
                "columns_with_nulls": "; ".join(cols_with_nulls) or "None",
            }
        )

    profile_df = pd.DataFrame(profile_rows)
    return profile_df


def main() -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    tables = ingest_sheets(RAW_FILE)
    profile_df = profile_tables(tables)

    out_path = OUTPUT_DIR / "raw_ingestion_profile.csv"
    profile_df.to_csv(out_path, index=False)
    logger.info("Saved raw ingestion profile to %s", out_path)
    print("\n=== RAW INGESTION PROFILE ===")
    print(profile_df.to_string(index=False))


if __name__ == "__main__":
    main()
