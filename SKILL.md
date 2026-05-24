---
name: fpa-standardizer
description: This skill should be used when the user asks to "run the app", "show the app", "launch the FP&A standardizer", "process financial files", "standardize Excel data", "add a feature", "fix a bug", or discusses any changes to the FPA Standardizer Streamlit application.
version: 2.0.0
---

# FP&A Data Standardizer — Skill Guide

A Streamlit app that ingests any Excel financial workbook (Actuals, Budget, Forecast) and produces a single clean, standardized output.

---

## How to Run

```bash
cd "D:\Sample app\files\fpa_standardizer\fpa_standardizer"
streamlit run app.py
```

Opens at **http://localhost:8501**

---

## Project Structure

```
fpa_standardizer/
├── app.py                    # Streamlit UI — 6-page navigation
├── requirements.txt
├── utils/
│   ├── detector.py           # Fuzzy sheet/column matching, month normalization
│   ├── transformer.py        # Core transformation engine, Excel export
│   └── sample_generator.py  # Generates demo .xlsx files
└── sample_files/
    ├── sample_actual_wide.xlsx   # Wide format: month columns
    ├── sample_budget_long.xlsx   # Long format: one row per month
    └── sample_multi_sheet.xlsx  # Two-sheet workbook (Actual + Budget)
```

---

## The 10 Pages

### 1. Home & Upload (`app.py:186`)
- Multi-file `.xlsx/.xls` uploader (drag-and-drop, multiple files)
- Optional mapping file uploader — detects source/standard columns automatically
- "Process & Standardize" button triggers `process_workbook()` for each file
- Progress bar and status updates during processing
- Sample file downloads (Wide Actual, Long Budget, Multi-Sheet) in the sidebar

### 2. Sheet Classification (`app.py:317`)
- Shows every sheet from every uploaded workbook
- Displays auto-detected scenario label with colour-coded pill (Actual=blue, Budget=green, Forecast=amber)
- Override dropdown per sheet: `(auto) | Actual | Budget | Forecast | Mapping | Skip`
- Expandable "Column detection detail" showing raw→standard mappings and confidence %

### 3. Column Mapping (`app.py:385`)
- Table of every raw column name → detected standard name + confidence score
- Scores coloured: green ≥80%, amber ≥60%, red <60%
- Override selectbox per column
- Manual account mapping editor: pick a source account, type the target, click Add
- Current mapping table shown live

### 4. Validation (`app.py:456`)
- Quality checks with pass/fail indicators:
  - Total rows loaded
  - Rows with missing Amount
  - Rows with missing Account
  - Duplicate rows (same Entity+Dept+Account+Month+Year+Scenario key)
  - Scenarios detected
  - Rows with zero amount (warns if >10% of rows)
- Processing error log (red banners per error)
- Reconciliation summary: Amount totals and row counts grouped by Scenario
- Data preview (first 100 rows)

### 5. Dashboard (`app.py:551`)
- KPI cards: Total Actual, Total Budget, Forecast, Variance (A-B), Rows Processed
- Chart 1: Actual vs Budget grouped bar by Entity
- Chart 2: Amount by Scenario (pie)
- Chart 3: Monthly trend line (Actual vs Budget)
- Chart 4: Top 10 Accounts by absolute Actual amount (horizontal bar)
- Variance table: by Department — Actual, Budget, Variance, Var% with green/red colouring
  - Uses `df.style.map()` (pandas >= 2.1 API; replaces deprecated `applymap`) — `app.py:665`

### 6. Revenue Analysis (`app.py`) — NEW
- Auto-detects revenue accounts via fuzzy keyword match (threshold 65)
- KPI cards: Actual, Budget, Forecast totals + variance
- Charts: monthly clustered bar, MoM% line, YoY bar, entity pie, YTD cumulative line
- Data table tabs alongside every chart

### 7. Forecasting (`app.py`) — NEW
- Method selector: 3MA / 6MA / Holt-Winters / Regression / All
- `build_forecast_table()` returns historical + 12-month forward columns
- HW requires statsmodels; gracefully disabled if not installed
- Accuracy metrics (MAE, RMSE, MAPE) computed on last 6 Actual periods
- 12-month projection table shown separately

### 8. Gross Margin (`app.py`) — NEW
- Auto-detects Revenue and COGS accounts separately
- Shows Revenue / COGS / Gross Profit grouped bar + GM% trend line
- GM% data table with expander

### 9. BI Insurance (`app.py`) — NEW
- Revenue Loss = max(0, Budget − Actual) per period
- Risk Score (0–100) = average of loss frequency % + severity %
- Charts: Actual vs Budget bar, Revenue Loss bar, Recovery Rate line, Seasonal avg loss bar
- Requires Budget scenario in data

### 10. Export (`app.py`)
- Summary stats before download (rows, scenarios, error count)
- "Regenerate Output" button to re-apply latest account mappings
- Download Standardized Excel (9 sheets):
  - **Clean Data** — all rows in standard schema, frozen header, number formatting
  - **Summary Dashboard** — KPI boxes + entity-level Actual/Budget/Variance table
  - **Revenue Analysis** — monthly/YoY/YTD/MoM tables + 5 charts
  - **Forecasting** — 4-method forecast table + overlay chart + accuracy metrics
  - **Gross Margin** — monthly GM table, combo chart, GM% heatmap, entity breakdown
  - **BI Insurance** — loss table, KPI cards, seasonal heatmap, risk score
  - **Charts** — 4 overview charts
  - **Error Log** — all processing warnings and errors
  - **Unmapped Items** — rows missing Account, Department, or with zero Amount
- Download as CSV (Power BI-ready flat file)

---

## Standard Output Schema

| Entity | Department | Account | Description | Month | Year | Scenario | Amount | Currency | Source |

---

## Core Logic

### Sheet Classification (`utils/detector.py:30`)
- `classify_sheet(name)` — fuzzy `partial_ratio` against keyword lists
- Labels: `Actual | Budget | Forecast | Mapping | Unknown`
- Threshold: score >= 65 to assign a label

### Column Auto-Mapping (`utils/detector.py:77`)
- `auto_map_columns(df)` — maps each raw column to a standard name
- Skips columns whose names are month abbreviations/numbers (those are data, not metadata)
- `match_column(name)` uses `token_sort_ratio`, threshold >= 60
- **Entity synonyms** include: `entity, company, business unit, bu, legal entity, org, branch`

### Format Detection (`utils/transformer.py:45`)
- `_detect_wide_format(df, col_map)` — returns True if >= 2 columns are month names
- Wide path: `_pivot_wide_to_long()` uses `pd.melt()` to unpivot month columns
- Long path: `_map_long_format()` renames columns to standard names

### Header Row Detection (`utils/detector.py:100`)
- `find_header_row(df_raw)` — scans first 15 rows; picks the first row with >= 3 non-null cells where string count >= numeric count

### Month Normalization (`utils/detector.py:134`)
- `standardize_month(val)` — handles abbreviations, full names, numbers 1-12, date objects, and fuzzy fallback (>=70% ratio)
- Output: 3-letter abbreviation e.g. `Jan`, `Feb`

### Excel Chart Export (`utils/transformer.py:354`)
- Adds a **Charts** sheet to the output workbook when data is present
- 4 charts, each backed by a compact data table written to columns A-C:
  1. **Actual vs Budget by Entity** — grouped horizontal bar (`type: bar`)
  2. **Monthly Trend** — dual line chart with markers, Budget as dashed line (`type: line`)
  3. **Amount by Scenario** — pie with % + category labels (`type: pie`)
  4. **Top 10 Accounts by Actual** — horizontal bar, absolute values (`type: bar`)
- Data tables stack vertically (rows computed dynamically from data lengths); charts sit in column E alongside each table
- All charts use xlsxwriter native chart API — no external image dependencies
- Only generated when `combined` is non-empty; safe to call with empty data

### Numeric Cleaning (`utils/detector.py:159`)
- `clean_numeric(val)` — strips commas, handles `(1,234.56)` accounting negatives

---

## Session State Keys

| Key | Type | Description |
|---|---|---|
| `results` | list of dicts | Per-workbook output from `process_workbook()` |
| `combined` | DataFrame | All workbooks concatenated |
| `all_errors` | list | All error strings across files |
| `account_map` | dict | source→standard account mappings |
| `dept_map` | dict | source→standard department mappings |
| `sheet_overrides` | dict | sheet name→scenario overrides from UI |
| `output_bytes` | bytes | Generated Excel file ready for download |
| `processed` | bool | Whether processing has run at least once |

---

## Common Modification Points

| Task | Where to edit |
|---|---|
| Add new scenario type | `SCENARIO_KEYWORDS` in `utils/detector.py:11` |
| Add column synonym | `COLUMN_SYNONYMS` in `utils/detector.py:44` |
| Change fuzzy thresholds | `classify_sheet` (line 39), `match_column` (line 68), `standardize_month` (line 154) |
| Add a new output Excel sheet | `generate_output_excel()` in `utils/transformer.py:241` |
| Add/modify a chart in the Charts sheet | `generate_output_excel()` — Charts section, `utils/transformer.py:354` |
| Add revenue account keyword | `REVENUE_KEYWORDS` list in `utils/analytics_gross_margin.py` |
| Add COGS account keyword | `COGS_KEYWORDS` list in `utils/analytics_gross_margin.py` |
| Add exclusion phrase (e.g. "income tax") | `REVENUE_FALSE_POSITIVES` list in `utils/analytics_gross_margin.py` |
| Add broad exclusion category (e.g. "asset") | `EXCLUDE_CATEGORIES` list in `utils/analytics_gross_margin.py` |
| Change fuzzy fallback threshold | `classify_accounts(threshold=72)` — only affects step 6/7; steps 1-5 are exact match |
| Add GL code range mapping | `_GL_RANGES` list in `utils/analytics_gross_margin.py` |
| Add/change forecast method | `utils/analytics_forecasting.py` — add function + column in `build_forecast_table()` |
| Change BI loss threshold | `compute_bi_kpis(loss_threshold_pct=0.20)` in `utils/analytics_bi_insurance.py` |
| Add a new UI page | Sidebar radio in `app.py:152`, then add `elif page ==` block |
| Add a new validation check | `checks` list in `app.py:465` |
| Change standard output columns | `STANDARD_COLS` in `utils/transformer.py:16` |

---

## Dependencies

```
streamlit>=1.32.0
pandas>=2.1.0
openpyxl>=3.1.2
fuzzywuzzy>=0.18.0
python-Levenshtein>=0.25.0
plotly>=5.18.0
xlsxwriter>=3.1.9
statsmodels>=0.14.0   # optional — Holt-Winters forecasting; app works without it
```

Install: `pip install -r requirements.txt`
