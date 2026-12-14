# Insurance Renewal Pipeline: End-to-End Data Engineering Case Study

## Project Structure
- `src/01_ingest_profile.py` — Loads all 4 sheets from `Insurance_Renewal_Dataset.xlsx`, validates schema/row counts, and outputs `data/processed/raw_ingestion_profile.csv`.
- `src/02_transform_clean.py` — Standardizes formats, flags data quality issues **before** fixing them, deduplicates without dropping non-duplicate rows, joins into `data/processed/RENEWAL_MASTER.csv` (8,000 rows, 1 per policy), generates `data/processed/data_quality_report.csv`, and exports Star Schema tables under `data/processed/star_schema/`.

## How to Run
```bash
pip install -r requirements.txt
python src/01_ingest_profile.py
python src/02_transform_clean.py
```

## Key Data Quality Findings (from `data_quality_report.csv`)
- **Duplicates**: 4 in `T2_Hierarchy_Master` (85 → 81), 30 in `T3_Policy_Master` (8,030 → 8,000), 50 in `T1_Request_Log` (8,050 → 8,000), 40 in `T4_Renewal_Tracker` (8,040 → 8,000).
- **Orphan RMs**: 3 RM IDs (`RM0030`, `RM0065`, `RM0078`, 289 policies) appear in T1/T4 but are missing from `T2_Hierarchy_Master`.
- **Negative / Invalid Premiums & PR_RATIO**: 25 negative `NEW_PREMIUM` values in T4; 40 `PR_RATIO` values out of `[0, 5]` or mismatched with `NEW_PREMIUM / PREMIUM_AT_RENEWAL`; 168 missing/non-positive `PREMIUM_AT_RENEWAL` in T3.
- **Date & Format Anomalies**: 30 `T1_Request_Log` rows with `UPDATED_TIME < REQUESTED_TIME`; 80 missing `RENEWAL_DATE` in T3; mixed `STATUS1` casing (`Over Due`, `due`, `Upcoming`); mixed `CURRENCY` (`Rs`, `usd`); 39 invalid `CLIENT_PHONE_NUMBER` lengths.
- **Overall Flagged Policies**: 998 of 8,000 policies flagged (`DQ_ISSUE_FLAG = True`) and retained for full auditability.

## Power BI Star Schema Setup
Load the 5 CSVs from `data/processed/star_schema/` into Power BI Desktop and configure **1-to-Many (`1:*`)** single-direction relationships:
1. `Dim_Hierarchy[RM_ENTRA_ID]` → `Fact_Policy_Renewals[RM_ENTRA_ID]`
2. `Dim_Geography[GEO_KEY]` → `Fact_Policy_Renewals[GEO_KEY]`
3. `Dim_Product[PRODUCT_KEY]` → `Fact_Policy_Renewals[PRODUCT_KEY]`
4. `Dim_Date[DATE]` → `Fact_Policy_Renewals[RENEWAL_DATE]`

## Core DAX Measures
```dax
Total Policies = COUNTROWS(Fact_Policy_Renewals)

Renewed Policies =
CALCULATE([Total Policies], Fact_Policy_Renewals[STATUS1] = "RENEWED")

Renewal Rate % =
DIVIDE([Renewed Policies], [Total Policies], 0)

Overdue Policies =
CALCULATE([Total Policies], Fact_Policy_Renewals[STATUS1] = "OVERDUE")

At-Risk Policies =
CALCULATE(
    [Total Policies],
    Fact_Policy_Renewals[STATUS1] IN {"DUE", "UPCOMING"},
    Fact_Policy_Renewals[DAYS_TO_RENEWAL] <= 30,
    Fact_Policy_Renewals[DAYS_TO_RENEWAL] >= 0
)

Total Premium (Lakhs) =
SUM(Fact_Policy_Renewals[LAC_PREMIUM])

Avg PR Ratio (Valid) =
CALCULATE(
    AVERAGE(Fact_Policy_Renewals[PR_RATIO_CLEAN]),
    Fact_Policy_Renewals[PR_RATIO_CLEAN] >= 0,
    Fact_Policy_Renewals[PR_RATIO_CLEAN] <= 5
)

Contact Coverage % =
DIVIDE(
    CALCULATE([Total Policies], Fact_Policy_Renewals[CLIENT_CONTACTED] = "Yes"),
    [Total Policies],
    0
)

DQ Issue Rate % =
DIVIDE(
    CALCULATE([Total Policies], Fact_Policy_Renewals[DQ_ISSUE_FLAG] = TRUE()),
    [Total Policies],
    0
)
```
