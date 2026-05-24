# FP&A Data Standardizer

A production-ready Streamlit application that automatically transforms any Excel financial data (Actuals, Budget, Forecast) into a single standardized output — regardless of format differences.

---

## Features

| Feature | Description |
|---|---|
| **Multi-file upload** | Upload multiple .xlsx / .xls workbooks simultaneously |
| **Intelligent sheet detection** | Fuzzy-matches sheet names like ACT, BUD, FY26 Actual, Plan → Actual / Budget / Forecast |
| **Wide & long format support** | Automatically detects and pivots wide (month-column) formats |
| **Column auto-mapping** | Maps GL, Dept, Period, Value → Account, Department, Month, Amount with confidence scores |
| **Manual override** | Override any sheet classification or column mapping through the UI |
| **Account mapping** | Upload a mapping file or add mappings interactively |
| **Validation & reconciliation** | Missing amounts, duplicates, zero rows, scenario checks |
| **Dashboard** | Actual vs Budget charts, entity breakdown, monthly trend, variance table |
| **Excel export** | Clean Data + Summary Dashboard + Error Log + Unmapped Items sheets |
| **CSV / Power BI export** | Power BI-ready flat CSV |

---

## Folder Structure

```
fpa_standardizer/
├── app.py                      # Main Streamlit application
├── requirements.txt
├── README.md
├── utils/
│   ├── __init__.py
│   ├── detector.py             # Sheet/column fuzzy matching
│   ├── transformer.py          # Core transformation engine
│   └── sample_generator.py    # Demo sample file generator
└── sample_files/
    ├── sample_actual_wide.xlsx  # Wide format: month columns
    ├── sample_budget_long.xlsx  # Long format: one row per month
    └── sample_multi_sheet.xlsx  # Two-sheet workbook (Actual + Budget)
```

---

## Setup Instructions

### 1. Prerequisites
- Python 3.10 or later
- pip

### 2. Install dependencies

```bash
pip install -r requirements.txt
```

### 3. Run the app

```bash
streamlit run app.py
```

The app opens at http://localhost:8501

---

## Input Format Examples

The app handles **any** of these automatically:

### Wide format (months as columns)
| Dept | GL Account | Account Description | Jan | Feb | Mar |
|---|---|---|---|---|---|
| Finance | 4000 | Revenue | 100,000 | 110,000 | 95,000 |

### Long format (one row per period)
| Business Unit | Department Name | Account | Period | FY | Value |
|---|---|---|---|---|---|
| UAE | Finance | Revenue | Jan | 2026 | 100,000 |

### Multi-sheet workbook
- Sheet "Actuals" or "ACT" or "FY26 Actual" → classified as Actual
- Sheet "Budget" or "BUD" or "Plan" → classified as Budget

---

## Output Format

All inputs are standardized to:

| Entity | Department | Account | Description | Month | Year | Scenario | Amount | Currency | Source |
|---|---|---|---|---|---|---|---|---|---|

---

## Mapping File Format

Upload an Excel file with at minimum two columns:

| Source Account | Standard Account |
|---|---|
| Revenue - Products | Revenue |
| COGS | Cost of Goods Sold |

Column names are detected automatically (source/from/original → standard/to/mapped).

---

## Supported Column Name Variations

| Standard | Accepted variations |
|---|---|
| Entity | company, business unit, BU, legal entity, org |
| Department | dept, cost center, CC, division, team |
| Account | GL, GL account, ledger, account code, acc, natural account |
| Month | period, mth, mo, date, fiscal period |
| Amount | value, total, amt, sum, balance, figure |
| Year | FY, fiscal year, yr, calendar year |

---

## Technology Stack

- **Python 3.10+**
- **Streamlit** — UI framework
- **Pandas** — data transformation
- **OpenPyXL / XlsxWriter** — Excel I/O
- **FuzzyWuzzy / python-Levenshtein** — fuzzy column/sheet matching
- **Plotly** — interactive charts
- **NumPy** — numeric processing
