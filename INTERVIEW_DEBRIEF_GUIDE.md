# End-to-End Walkthrough & NeoStats Interview Debrief Guide

This guide explains **every step** we executed on `Insurance_Renewal_Dataset.xlsx`, **why** each engineering choice was made, **how** to complete the Power BI `.pbix` dashboard, and **how to defend your work** in the NeoStats interview debrief.

---

## Part 1: End-to-End Pipeline Walkthrough (What We Built & Why)

### Step 1: Data Ingestion & Profiling (`src/01_ingest_profile.py`)
**What happens in code:**
1. Loads all 4 sheets from `Insurance_Renewal_Dataset.xlsx` using `pandas.read_excel(..., engine="openpyxl")`:
   - `T2_Hierarchy_Master`: **85 rows, 10 cols** (Key: `RM_ENTRA_ID`)
   - `T3_Policy_Master`: **8,030 rows, 8 cols** (Key: `POLICY_NUMBER`)
   - `T1_Request_Log`: **8,050 rows, 9 cols** (Key: `POLICY_NUMBER`)
   - `T4_Renewal_Tracker`: **8,040 rows, 38 cols** (Key: `POLICY_NUMBER`)
2. Logs row/column counts and validates that all expected sheets exist.
3. Profiles nulls, exact duplicates, and primary-key duplicates into `data/processed/raw_ingestion_profile.csv`.

**Why this matters in an interview:**
> "In production pipelines, you never blindly transform data before profiling. Separating ingestion/profiling from transformation gives us an immutable baseline (`raw_ingestion_profile.csv`) so we can prove row-count reconciliation at every stage."

---

### Step 2: Standardization, DQ Flagging & Deduplication (`src/02_transform_clean.py`)

We followed the assessment's golden rule: **Flag issues BEFORE fixing them, and do not drop records other than duplicates.**

#### A. Deduplication Strategy (`_deduplicate`)
1. **Exact duplicate rows** are dropped first (`drop_duplicates()`).
2. **Duplicate primary keys** (same `POLICY_NUMBER` or `RM_ENTRA_ID` with slightly different fields) are sorted by timestamp (`LOAD_DATE`, `UPDATED_TIME`/`REQUESTED_TIME`, `MODIFIED_DATE`) and non-null completeness (`_non_null_cnt`), keeping the **latest and most complete** record.
3. **Row-count reconciliation**:
   - `T2_Hierarchy_Master`: 85 → 81 (dropped 4 duplicates)
   - `T3_Policy_Master`: 8,030 → 8,000 (dropped 30 duplicates)
   - `T1_Request_Log`: 8,050 → 8,000 (dropped 50 duplicates)
   - `T4_Renewal_Tracker`: 8,040 → 8,000 (dropped 40 duplicates)

#### B. Table-by-Table Issues Found, Flagged & Fixed
| Table | Issue Found | Count | Flag Column | Fix Applied |
|---|---|---:|---|---|
| `T2_Hierarchy_Master` | Missing `REGION` or `BRANCH` | 10 | — | Imputed `REGION` from `RD_ENTRA_ID` (`RDNOR001`→`North`, etc.); filled `BRANCH` with `'Unknown'` |
| `T2_Hierarchy_Master` | Inconsistent `REGION` casing (`north`, `east`) | 5 | — | Standardized to Title Case |
| `T3_Policy_Master` | Inconsistent `STATUS1` (`Over Due`, `due`, `Upcoming`) | 48 | `DQ_T3_STATUS_CASING` | Normalized to uppercase (`OVERDUE`, `DUE`, `UPCOMING`, `RENEWED`) |
| `T3_Policy_Master` | Missing `RENEWAL_DATE` | 80 | `DQ_T3_MISSING_RENEWAL_DATE` | Flagged and retained; backfilled from `T4` during master join |
| `T3_Policy_Master` | Missing or `<= 0` `PREMIUM_AT_RENEWAL` | 168 | `DQ_T3_INVALID_PREMIUM` | Flagged; non-positive set to `NaN` so averages/sums aren't corrupted |
| `T1_Request_Log` | `UPDATED_TIME < REQUESTED_TIME` | 30 | `DQ_T1_DATE_ANOMALY` | Flagged and retained |
| `T1_Request_Log` | Missing `RM_NAME` | 60 | `DQ_T1_MISSING_RM_NAME` | Backfilled from `T2_Hierarchy_Master` using `RM_ENTRA_ID`, else `'Unknown'` |
| `T1_Request_Log` | Missing or `'UNKNOWN'` `UPDATED_STATUS` | 29 | `DQ_T1_UNKNOWN_STATUS` | Standardized to `'UNKNOWN'` |
| `T4_Renewal_Tracker` | `RM_ENTRA_ID` missing from `T2_Hierarchy_Master` (`RM0030`, `RM0065`, `RM0078`) | 289 | `DQ_T4_ORPHAN_RM` | Flagged orphan RM; kept hierarchy columns from T4 and added them to `Dim_Hierarchy` |
| `T4_Renewal_Tracker` | Non-standard `CURRENCY` (`Rs`, `usd`) | 30 | `DQ_T4_CURRENCY_FORMAT` | Standardized to `'INR'` and `'USD'` |
| `T4_Renewal_Tracker` | Negative `NEW_PREMIUM` | 25 | `DQ_T4_NEGATIVE_NEW_PREMIUM` | Restored from positive `PREMIUM` column |
| `T4_Renewal_Tracker` | `PR_RATIO` out of `[0, 5]` or formula mismatch | 40 | `DQ_T4_INVALID_PR_RATIO` | Recalculated `PR_RATIO_CLEAN = NEW_PREMIUM / PREMIUM_AT_RENEWAL`; out-of-range set to `NaN` |
| `T4_Renewal_Tracker` | Invalid `CLIENT_PHONE_NUMBER` (`!= 12` digits) | 39 | `DQ_T4_INVALID_PHONE` | Flagged and retained |
| `T4_Renewal_Tracker` | Missing `CLIENT_NAME` / `CLIENT_EMAIL_ADDRESS` | 180 | `DQ_T4_MISSING_CLIENT_INFO` | Filled with `'Unknown'` |
| `T4_Renewal_Tracker` | Missing `EDIT_APPROVAL` | 60 | `DQ_T4_MISSING_EDIT_APPROVAL` | Filled with `'Pending'` |

---

### Step 3: Building `RENEWAL_MASTER.csv` & Star Schema Tables
1. Joined `T4_Renewal_Tracker`, `T3_Policy_Master`, and `T1_Request_Log` on `POLICY_NUMBER` (outer join on T4+T3, left join T1) → **8,000 rows, 66 columns**.
2. Added summary audit columns:
   - `DQ_ISSUE_FLAG` (`True` for **998** policies / **12.48%**)
   - `DQ_ISSUE_COUNT` (number of flags triggered per policy)
   - `DQ_ISSUE_DETAILS` (human-readable list of issues, or `'Clean'`)
3. Exported **5 Star Schema tables** to `data/processed/star_schema/` so Power BI does **not** use a flat table:
   - `Fact_Policy_Renewals.csv` (8,000 rows — metrics, dates, status, DQ flags, foreign keys)
   - `Dim_Hierarchy.csv` (84 rows — 81 from T2 + 3 orphan RMs so referential integrity is 100% preserved)
   - `Dim_Geography.csv` (unique `REGION`, `BRANCH`, `GEO_KEY`)
   - `Dim_Product.csv` (8 products with `PRODUCT_KEY`)
   - `Dim_Date.csv` (calendar table covering `RENEWAL_DATE` range)

---

## Part 2: Step-by-Step Power BI Desktop Instructions

1. **Load Data**:
   - Open Power BI Desktop → **Get Data → Text/CSV**.
   - Load all 5 files from `data/processed/star_schema/`.
   - In **Power Query**, verify data types (`RENEWAL_DATE` and `DATE` as Date, `LAC_PREMIUM`/`PR_RATIO_CLEAN` as Decimal Number, `DQ_ISSUE_FLAG` as True/False). Close & Apply.
2. **Build Star Schema (Model View)**:
   - Create **1-to-Many (`1:*`)** single-direction relationships:
     - `Dim_Hierarchy[RM_ENTRA_ID]` → `Fact_Policy_Renewals[RM_ENTRA_ID]`
     - `Dim_Geography[GEO_KEY]` → `Fact_Policy_Renewals[GEO_KEY]`
     - `Dim_Product[PRODUCT_KEY]` → `Fact_Policy_Renewals[PRODUCT_KEY]`
     - `Dim_Date[DATE]` → `Fact_Policy_Renewals[RENEWAL_DATE]`
   - Mark `Dim_Date` as the Date Table (**Table tools → Mark as date table → `DATE`**).
3. **Create DAX Measures** (create a `_Measures` table or add to `Fact_Policy_Renewals` — see `README.md` for all formulas).
4. **Build the 5 Dashboard Pages**:
   - **Page 1 — Executive Summary**: KPI cards (`Total Policies`, `Renewal Rate %`, `Total Premium (Lakhs)`, `Overdue Policies`, `At-Risk Policies`), Donut chart (`STATUS1`), Line chart (Monthly Renewal Trend by `Dim_Date[YEAR_MONTH]`), Slicers (`REGION`, `PRODUCT`, `STATUS1`).
   - **Page 2 — Regional Analysis**: Clustered bar/column chart (`Renewal Rate %` and `Total Premium (Lakhs)` by `REGION` and `BRANCH`), Matrix of `REGION → BRANCH` with `Overdue Policies` & `At-Risk Policies`.
   - **Page 3 — RM Performance**: Matrix with hierarchy drill-down (`REGIONAL_DIRECTOR → BUSINESS_OFFICE_MANAGER → BRANCH_MANAGER → RELATIONSHIP_MANAGER`), Scatter plot (`Contact Coverage %` vs `Renewal Rate %` by RM), Top/Bottom 10 RM bar chart.
   - **Page 4 — Premium Analysis**: `PR_RATIO_CLEAN` distribution by `PRODUCT` and `REGION`, `Total Premium (Lakhs)` by `EDIT_APPROVAL` and `CURRENCY`, table of high-value `OVERDUE` policies.
   - **Page 5 — Data Quality Audit**: KPI cards (`DQ Issue Rate %`, Count of Flagged Policies = 998), Bar chart breaking down each `DQ_T*` flag count, Detail table (`POLICY_NUMBER`, `RM_ENTRA_ID`, `DQ_ISSUE_COUNT`, `DQ_ISSUE_DETAILS`) so stakeholders can inspect affected records.

---

## Part 3: NeoStats Interview / Debrief Q&A Prep

**Q1: Why did you flag issues before fixing them instead of just cleaning the data?**
> "Because business stakeholders need to trust the numbers. If I silently overwrite a negative `NEW_PREMIUM` or an invalid `PR_RATIO`, nobody knows how much raw data was corrupted. By adding `DQ_*` boolean flags *before* applying fixes, I preserve full lineage and can power a dedicated Data Quality Audit page in Power BI."

**Q2: How did you decide which duplicate rows to keep?**
> "First I removed exact row-level duplicates. For remaining duplicate keys (e.g., same `POLICY_NUMBER` appearing twice with different timestamps or missing fields), I sorted by the latest timestamp (`LOAD_DATE`, `MODIFIED_DATE`, `UPDATED_TIME`) and non-null field count, keeping the most recent and complete record—and logged exact before/after counts at every step."

**Q3: Why didn't you drop the 289 policies whose `RM_ENTRA_ID` (`RM0030`, `RM0065`, `RM0078`) wasn't in `T2_Hierarchy_Master`?**
> "The rule is not to drop non-duplicate records, and dropping 289 policies would understate total premiums and renewal rates. Instead, I flagged them with `DQ_T4_ORPHAN_RM` and appended those 3 RMs (using their hierarchy attributes from `T4_Renewal_Tracker`) into `Dim_Hierarchy` so the Star Schema maintains 100% referential integrity without blank dimension rows."

**Q4: Why did you split `RENEWAL_MASTER.csv` into a Star Schema for Power BI?**
> "A flat 66-column table causes redundant dimension storage, slower VertiPaq compression, and ambiguous filter propagation. Splitting into `Fact_Policy_Renewals` + `Dim_Hierarchy`, `Dim_Geography`, `Dim_Product`, and `Dim_Date` gives clean 1-to-Many relationships, enables proper time-intelligence via `Dim_Date`, and supports hierarchy drill-down (`RD → BOM → BM → RM`)."

**Q5: How would you run this pipeline on Azure Cloud?**
> "In Azure, I would land the raw Excel/CSV in **ADLS Gen2 (Bronze)**, run an **Azure Data Factory** pipeline calling an **Azure Databricks (PySpark)** notebook (or Azure Functions Python) to execute the exact DQ flagging and cleaning logic into **Silver (`RENEWAL_MASTER`)**, and write the Star Schema tables to **Gold (Delta Lake / Azure Synapse Serverless SQL)** for Power BI DirectQuery/Import."
