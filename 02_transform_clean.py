"""
02_transform_clean.py
---------------------
Cleans, standardizes, flags data quality issues BEFORE fixing them,
deduplicates (without dropping non-duplicate records), joins all four
sheets into RENEWAL_MASTER.csv (one row per policy), generates a
data_quality_report.csv, and exports Star Schema tables for Power BI.
"""

import logging
from pathlib import Path
import numpy as np
import pandas as pd

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
)
logger = logging.getLogger(__name__)

RAW_FILE = Path("Insurance_Renewal_Dataset.xlsx")
OUT_DIR = Path("data/processed")
STAR_DIR = OUT_DIR / "star_schema"

RD_TO_REGION = {
    "RDNOR001": "North",
    "RDSOU001": "South",
    "RDEAS001": "East",
    "RDWES001": "West",
    "RDCEN001": "Central",
}


def _strip_strings(df: pd.DataFrame) -> pd.DataFrame:
    """Trim leading/trailing whitespace from all string columns."""
    out = df.copy()
    for col in out.select_dtypes(include=["object", "string"]).columns:
        out[col] = out[col].where(out[col].isna(), out[col].astype(str).str.strip())
    return out


def _deduplicate(df: pd.DataFrame, key: str, sort_cols: list[str], table_name: str) -> tuple[pd.DataFrame, dict]:
    """Remove exact duplicates, then deduplicate on key keeping the most complete/latest row."""
    start_rows = len(df)
    df = df.drop_duplicates().copy()
    after_exact = len(df)

    df["_non_null_cnt"] = df.notna().sum(axis=1)
    order_cols = [c for c in sort_cols if c in df.columns] + ["_non_null_cnt"]
    df = df.sort_values(by=order_cols, ascending=False, na_position="last")
    df = df.drop_duplicates(subset=[key], keep="first").drop(columns=["_non_null_cnt"])
    end_rows = len(df)

    logger.info(
        "%-20s | start=%5d | after_exact_dedup=%5d | after_key_dedup=%5d | dropped=%d",
        table_name, start_rows, after_exact, end_rows, start_rows - end_rows,
    )
    stats = {
        "table": table_name,
        "exact_dups_removed": start_rows - after_exact,
        "key_dups_removed": after_exact - end_rows,
    }
    return df.reset_index(drop=True), stats


def clean_t2_hierarchy(df: pd.DataFrame, dq_records: list[dict]) -> pd.DataFrame:
    """Standardize and deduplicate T2_Hierarchy_Master."""
    df = _strip_strings(df)
    # Flag issues before fixing
    missing_geo = df["REGION"].isna() | df["BRANCH"].isna()
    bad_case = df["REGION"].notna() & (df["REGION"] != df["REGION"].str.title())
    dq_records.append({"table": "T2_Hierarchy_Master", "issue": "Missing REGION or BRANCH", "count": int(missing_geo.sum()), "action": "Imputed REGION from RD_ENTRA_ID; filled missing BRANCH with 'Unknown'"})
    dq_records.append({"table": "T2_Hierarchy_Master", "issue": "Inconsistent REGION casing", "count": int(bad_case.sum()), "action": "Standardized REGION to Title Case"})

    # Standardize & fix
    df["REGION"] = df["REGION"].str.title()
    df["REGION"] = df["REGION"].fillna(df["RD_ENTRA_ID"].map(RD_TO_REGION)).fillna("Unknown")
    df["BRANCH"] = df["BRANCH"].fillna("Unknown")

    df, dup_stats = _deduplicate(df, "RM_ENTRA_ID", [], "T2_Hierarchy_Master")
    dq_records.append({"table": "T2_Hierarchy_Master", "issue": "Duplicate rows / RM_ENTRA_ID", "count": dup_stats["exact_dups_removed"] + dup_stats["key_dups_removed"], "action": "Removed exact & key duplicates"})
    return df


def clean_t3_policy(df: pd.DataFrame, dq_records: list[dict]) -> pd.DataFrame:
    """Flag, standardize, and deduplicate T3_Policy_Master."""
    df = _strip_strings(df)
    df, dup_stats = _deduplicate(df, "POLICY_NUMBER", ["LOAD_DATE"], "T3_Policy_Master")
    dq_records.append({"table": "T3_Policy_Master", "issue": "Duplicate rows / POLICY_NUMBER", "count": dup_stats["exact_dups_removed"] + dup_stats["key_dups_removed"], "action": "Removed exact & key duplicates"})

    # Flag before fixing
    status_map = {"OVER DUE": "OVERDUE", "DUE": "DUE", "UPCOMING": "UPCOMING", "RENEWED": "RENEWED"}
    norm_status = df["STATUS1"].str.upper().str.replace(r"\s+", " ", regex=True).replace(status_map)
    df["DQ_T3_STATUS_CASING"] = df["STATUS1"] != norm_status
    df["DQ_T3_MISSING_RENEWAL_DATE"] = df["RENEWAL_DATE"].isna()
    df["DQ_T3_INVALID_PREMIUM"] = df["PREMIUM_AT_RENEWAL"].isna() | (df["PREMIUM_AT_RENEWAL"] <= 0)

    dq_records.append({"table": "T3_Policy_Master", "issue": "Inconsistent STATUS1 casing/spacing", "count": int(df["DQ_T3_STATUS_CASING"].sum()), "action": "Normalized STATUS1 to uppercase standard"})
    dq_records.append({"table": "T3_Policy_Master", "issue": "Missing RENEWAL_DATE", "count": int(df["DQ_T3_MISSING_RENEWAL_DATE"].sum()), "action": "Flagged and retained record"})
    dq_records.append({"table": "T3_Policy_Master", "issue": "Missing or non-positive PREMIUM_AT_RENEWAL", "count": int(df["DQ_T3_INVALID_PREMIUM"].sum()), "action": "Flagged; non-positive values set to NaN for safe aggregation"})

    # Fix
    df["STATUS1"] = norm_status
    df.loc[df["PREMIUM_AT_RENEWAL"] <= 0, "PREMIUM_AT_RENEWAL"] = np.nan
    return df


def clean_t1_requests(df: pd.DataFrame, t2: pd.DataFrame, dq_records: list[dict]) -> pd.DataFrame:
    """Flag, standardize, and deduplicate T1_Request_Log."""
    df = _strip_strings(df)
    df, dup_stats = _deduplicate(df, "POLICY_NUMBER", ["UPDATED_TIME", "REQUESTED_TIME"], "T1_Request_Log")
    dq_records.append({"table": "T1_Request_Log", "issue": "Duplicate rows / POLICY_NUMBER", "count": dup_stats["exact_dups_removed"] + dup_stats["key_dups_removed"], "action": "Kept latest request per policy"})

    # Flag before fixing
    df["DQ_T1_DATE_ANOMALY"] = df["UPDATED_TIME"] < df["REQUESTED_TIME"]
    df["DQ_T1_MISSING_RM_NAME"] = df["RM_NAME"].isna()
    df["DQ_T1_UNKNOWN_STATUS"] = df["UPDATED_STATUS"].isna() | (df["UPDATED_STATUS"].str.upper() == "UNKNOWN")

    dq_records.append({"table": "T1_Request_Log", "issue": "UPDATED_TIME earlier than REQUESTED_TIME", "count": int(df["DQ_T1_DATE_ANOMALY"].sum()), "action": "Flagged and retained record"})
    dq_records.append({"table": "T1_Request_Log", "issue": "Missing RM_NAME", "count": int(df["DQ_T1_MISSING_RM_NAME"].sum()), "action": "Backfilled from T2_Hierarchy_Master where available, else 'Unknown'"})
    dq_records.append({"table": "T1_Request_Log", "issue": "Missing or UNKNOWN UPDATED_STATUS", "count": int(df["DQ_T1_UNKNOWN_STATUS"].sum()), "action": "Standardized to 'UNKNOWN'"})

    # Fix
    rm_lookup = t2.set_index("RM_ENTRA_ID")["RELATIONSHIP_MANAGER"].to_dict()
    df["RM_NAME"] = df["RM_NAME"].fillna(df["RM_ENTRA_ID"].map(rm_lookup)).fillna("Unknown")
    df["UPDATED_STATUS"] = df["UPDATED_STATUS"].fillna("UNKNOWN").str.upper()
    df["COMMENTS"] = df["COMMENTS"].fillna("No comments")
    return df


def clean_t4_tracker(df: pd.DataFrame, t2: pd.DataFrame, dq_records: list[dict]) -> pd.DataFrame:
    """Flag, standardize, and deduplicate T4_Renewal_Tracker."""
    df = _strip_strings(df)
    df, dup_stats = _deduplicate(df, "POLICY_NUMBER", ["MODIFIED_DATE"], "T4_Renewal_Tracker")
    dq_records.append({"table": "T4_Renewal_Tracker", "issue": "Duplicate rows / POLICY_NUMBER", "count": dup_stats["exact_dups_removed"] + dup_stats["key_dups_removed"], "action": "Kept latest modified record per policy"})

    # Flag BEFORE fixing
    valid_rms = set(t2["RM_ENTRA_ID"])
    df["DQ_T4_ORPHAN_RM"] = ~df["RM_ENTRA_ID"].isin(valid_rms)
    df["DQ_T4_CURRENCY_FORMAT"] = df["CURRENCY"].isin(["Rs", "usd"])
    df["DQ_T4_NEGATIVE_NEW_PREMIUM"] = df["NEW_PREMIUM"] < 0
    df["DQ_T4_INVALID_PR_RATIO"] = (df["PR_RATIO"] < 0) | (df["PR_RATIO"] > 5) | (
        (df["PREMIUM_AT_RENEWAL"] > 0) & (abs(df["PR_RATIO"] - (df["NEW_PREMIUM"] / df["PREMIUM_AT_RENEWAL"])) > 0.02)
    )
    df["DQ_T4_INVALID_PHONE"] = df["CLIENT_PHONE_NUMBER"].astype(str).str.len() != 12
    df["DQ_T4_MISSING_CLIENT_INFO"] = df["CLIENT_NAME"].isna() | df["CLIENT_EMAIL_ADDRESS"].isna()
    df["DQ_T4_MISSING_EDIT_APPROVAL"] = df["EDIT_APPROVAL"].isna()

    dq_records.append({"table": "T4_Renewal_Tracker", "issue": "RM_ENTRA_ID missing from T2_Hierarchy_Master", "count": int(df["DQ_T4_ORPHAN_RM"].sum()), "action": "Flagged orphan RM; retained hierarchy columns from T4"})
    dq_records.append({"table": "T4_Renewal_Tracker", "issue": "Non-standard CURRENCY ('Rs', 'usd')", "count": int(df["DQ_T4_CURRENCY_FORMAT"].sum()), "action": "Standardized to 'INR' and 'USD'"})
    dq_records.append({"table": "T4_Renewal_Tracker", "issue": "Negative NEW_PREMIUM", "count": int(df["DQ_T4_NEGATIVE_NEW_PREMIUM"].sum()), "action": "Restored from positive PREMIUM column where available"})
    dq_records.append({"table": "T4_Renewal_Tracker", "issue": "PR_RATIO out of [0, 5] or formula mismatch", "count": int(df["DQ_T4_INVALID_PR_RATIO"].sum()), "action": "Recalculated PR_RATIO = NEW_PREMIUM / PREMIUM_AT_RENEWAL; capped/flagged outliers"})
    dq_records.append({"table": "T4_Renewal_Tracker", "issue": "Invalid CLIENT_PHONE_NUMBER length (!= 12 digits)", "count": int(df["DQ_T4_INVALID_PHONE"].sum()), "action": "Flagged and retained record"})
    dq_records.append({"table": "T4_Renewal_Tracker", "issue": "Missing CLIENT_NAME or CLIENT_EMAIL_ADDRESS", "count": int(df["DQ_T4_MISSING_CLIENT_INFO"].sum()), "action": "Filled with 'Unknown'"})
    dq_records.append({"table": "T4_Renewal_Tracker", "issue": "Missing EDIT_APPROVAL", "count": int(df["DQ_T4_MISSING_EDIT_APPROVAL"].sum()), "action": "Filled with 'Pending'"})

    # Apply fixes
    df["CURRENCY"] = df["CURRENCY"].replace({"Rs": "INR", "usd": "USD"}).str.upper()
    neg_mask = df["NEW_PREMIUM"] < 0
    df.loc[neg_mask & (df["PREMIUM"] > 0), "NEW_PREMIUM"] = df.loc[neg_mask & (df["PREMIUM"] > 0), "PREMIUM"]
    df.loc[df["NEW_PREMIUM"] < 0, "NEW_PREMIUM"] = np.nan

    # Recompute PR_RATIO, LAC_PREMIUM, PREMIUM_DIFF cleanly
    valid_den = df["PREMIUM_AT_RENEWAL"] > 0
    df.loc[valid_den, "PR_RATIO_CLEAN"] = (df.loc[valid_den, "NEW_PREMIUM"] / df.loc[valid_den, "PREMIUM_AT_RENEWAL"]).round(4)
    df.loc[(df["PR_RATIO_CLEAN"] < 0) | (df["PR_RATIO_CLEAN"] > 5), "PR_RATIO_CLEAN"] = np.nan
    df["LAC_PREMIUM"] = (df["PREMIUM"] / 100000.0).round(4)
    df["PREMIUM_DIFF"] = (df["NEW_PREMIUM"] - df["PREMIUM_AT_RENEWAL"]).round(2)

    df["CLIENT_NAME"] = df["CLIENT_NAME"].fillna("Unknown")
    df["CLIENT_EMAIL_ADDRESS"] = df["CLIENT_EMAIL_ADDRESS"].fillna("Unknown")
    df["EDIT_APPROVAL"] = df["EDIT_APPROVAL"].fillna("Pending")
    df["REASON"] = df["REASON"].fillna("Not Applicable")
    df["COMMENTS"] = df["COMMENTS"].fillna("No comments")
    return df


def build_renewal_master(t2: pd.DataFrame, t3: pd.DataFrame, t1: pd.DataFrame, t4: pd.DataFrame) -> pd.DataFrame:
    """Combine cleaned tables into RENEWAL_MASTER (one row per policy)."""
    t1_sel = t1[[
        "POLICY_NUMBER", "REQUESTED_TIME", "UPDATED_TIME", "UPDATED_STATUS",
        "COMMENTS", "DQ_T1_DATE_ANOMALY", "DQ_T1_MISSING_RM_NAME", "DQ_T1_UNKNOWN_STATUS",
    ]].rename(columns={"COMMENTS": "REQUEST_COMMENTS", "UPDATED_STATUS": "REQUEST_STATUS"})

    t3_sel = t3[[
        "POLICY_NUMBER", "RENEWAL_DATE", "STATUS1", "POL_CURRENT_STATUS", "POL_POLICY_STATUS",
        "PREMIUM_AT_RENEWAL", "LOAD_DATE", "DAYS_TO_RENEWAL",
        "DQ_T3_STATUS_CASING", "DQ_T3_MISSING_RENEWAL_DATE", "DQ_T3_INVALID_PREMIUM",
    ]].rename(columns={"RENEWAL_DATE": "T3_RENEWAL_DATE", "PREMIUM_AT_RENEWAL": "T3_PREMIUM_AT_RENEWAL", "STATUS1": "T3_STATUS1"})

    # Merge T4 (base tracker) + T3 + T1
    master = t4.merge(t3_sel, on="POLICY_NUMBER", how="outer")
    master = master.merge(t1_sel, on="POLICY_NUMBER", how="left")

    # Fill missing T3 renewal date / premium from T4 if needed
    master["RENEWAL_DATE"] = master["RENEWAL_DATE"].fillna(master["T3_RENEWAL_DATE"])
    master["PREMIUM_AT_RENEWAL"] = master["PREMIUM_AT_RENEWAL"].fillna(master["T3_PREMIUM_AT_RENEWAL"])

    # Aggregate DQ flags into overall audit columns
    dq_cols = [c for c in master.columns if c.startswith("DQ_")]
    master[dq_cols] = master[dq_cols].fillna(False)
    master["DQ_ISSUE_FLAG"] = master[dq_cols].any(axis=1)
    master["DQ_ISSUE_COUNT"] = master[dq_cols].sum(axis=1).astype(int)
    master["DQ_ISSUE_DETAILS"] = master.apply(
        lambda r: ", ".join([c.replace("DQ_", "") for c in dq_cols if r[c]]) or "Clean",
        axis=1,
    )

    assert len(master) == master["POLICY_NUMBER"].nunique(), "RENEWAL_MASTER must have 1 row per policy!"
    logger.info("Built RENEWAL_MASTER | rows=%d | cols=%d | dq_flagged=%d", len(master), len(master.columns), int(master["DQ_ISSUE_FLAG"].sum()))
    return master


def export_star_schema(master: pd.DataFrame, t2: pd.DataFrame) -> None:
    """Split RENEWAL_MASTER into Star Schema Fact and Dimension tables for Power BI."""
    STAR_DIR.mkdir(parents=True, exist_ok=True)

    # Dim_Hierarchy: T2 + any orphan RMs from T4 so referential integrity holds
    orphan_rms = master.loc[~master["RM_ENTRA_ID"].isin(t2["RM_ENTRA_ID"]), [
        "RELATIONSHIP_MANAGER", "RM_ENTRA_ID", "BRANCH_MANAGER", "BM_ENTRA_ID",
        "BUSINESS_OFFICE_MANAGER", "BOM_ENTRA_ID", "REGIONAL_DIRECTOR", "RD_ENTRA_ID",
        "REGION", "BRANCH",
    ]].drop_duplicates(subset=["RM_ENTRA_ID"])
    dim_hierarchy = pd.concat([t2, orphan_rms], ignore_index=True).drop_duplicates(subset=["RM_ENTRA_ID"])
    dim_hierarchy.to_csv(STAR_DIR / "Dim_Hierarchy.csv", index=False)

    # Dim_Geography
    dim_geo = dim_hierarchy[["REGION", "BRANCH"]].drop_duplicates().reset_index(drop=True)
    dim_geo["GEO_KEY"] = dim_geo["REGION"] + "|" + dim_geo["BRANCH"]
    dim_geo.to_csv(STAR_DIR / "Dim_Geography.csv", index=False)

    # Dim_Product
    dim_prod = master[["PRODUCT"]].drop_duplicates().dropna().reset_index(drop=True)
    dim_prod["PRODUCT_KEY"] = ["PROD_" + str(i + 1).zfill(3) for i in range(len(dim_prod))]
    dim_prod.to_csv(STAR_DIR / "Dim_Product.csv", index=False)

    # Dim_Date
    min_d = pd.to_datetime(master["RENEWAL_DATE"].min())
    max_d = pd.to_datetime(master["RENEWAL_DATE"].max())
    dates = pd.date_range(min_d, max_d, freq="D")
    dim_date = pd.DataFrame({
        "DATE": dates,
        "YEAR": dates.year,
        "QUARTER": "Q" + dates.quarter.astype(str),
        "MONTH_NUM": dates.month,
        "MONTH_NAME": dates.strftime("%b"),
        "YEAR_MONTH": dates.strftime("%Y-%m"),
    })
    dim_date.to_csv(STAR_DIR / "Dim_Date.csv", index=False)

    # Fact_Policy_Renewals
    prod_map = dim_prod.set_index("PRODUCT")["PRODUCT_KEY"].to_dict()
    fact = master.copy()
    fact["GEO_KEY"] = fact["REGION"] + "|" + fact["BRANCH"]
    fact["PRODUCT_KEY"] = fact["PRODUCT"].map(prod_map)
    fact_cols = [
        "POLICY_NUMBER", "NEW_POLICY_NUMBER", "RM_ENTRA_ID", "GEO_KEY", "PRODUCT_KEY",
        "RENEWAL_DATE", "LOAD_DATE", "POLICY_COVER_TILL", "DAYS_TO_RENEWAL",
        "STATUS1", "STATUS", "POL_CURRENT_STATUS", "POL_POLICY_STATUS", "REQUEST_STATUS",
        "CURRENCY", "PREMIUM_AT_RENEWAL", "NEW_PREMIUM", "PREMIUM", "LAC_PREMIUM",
        "GROSS_PREMIUM", "PREMIUM_DIFF", "PR_RATIO", "PR_RATIO_CLEAN",
        "EDIT_APPROVAL", "CLIENT_CONTACTED", "CLIENT_CONTACTED_DATE", "DAYS_SINCE_CONTACTED",
        "REASON", "AGENT_NAME", "DQ_ISSUE_FLAG", "DQ_ISSUE_COUNT", "DQ_ISSUE_DETAILS",
    ] + [c for c in fact.columns if c.startswith("DQ_T")]
    fact[fact_cols].to_csv(STAR_DIR / "Fact_Policy_Renewals.csv", index=False)
    logger.info("Exported Star Schema tables to %s", STAR_DIR)


def main() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    xl = pd.ExcelFile(RAW_FILE, engine="openpyxl")
    t2_raw = pd.read_excel(xl, "T2_Hierarchy_Master")
    t3_raw = pd.read_excel(xl, "T3_Policy_Master")
    t1_raw = pd.read_excel(xl, "T1_Request_Log")
    t4_raw = pd.read_excel(xl, "T4_Renewal_Tracker")

    dq_records: list[dict] = []
    t2 = clean_t2_hierarchy(t2_raw, dq_records)
    t3 = clean_t3_policy(t3_raw, dq_records)
    t1 = clean_t1_requests(t1_raw, t2, dq_records)
    t4 = clean_t4_tracker(t4_raw, t2, dq_records)

    master = build_renewal_master(t2, t3, t1, t4)
    master.to_csv(OUT_DIR / "RENEWAL_MASTER.csv", index=False)
    pd.DataFrame(dq_records).to_csv(OUT_DIR / "data_quality_report.csv", index=False)
    export_star_schema(master, t2)
    logger.info("Pipeline completed successfully.")


if __name__ == "__main__":
    main()
