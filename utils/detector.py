"""
Sheet and column detection logic using fuzzy matching.
"""
import re
import pandas as pd
from fuzzywuzzy import fuzz


# ── Sheet name classification ──────────────────────────────────────────────

SCENARIO_KEYWORDS = {
    "Actual": [
        "actual", "act", "actuals", "real", "reported",
        "fy26 actual", "fy25 actual", "ytd actual",
    ],
    "Budget": [
        "budget", "bud", "budgets", "plan", "annual plan",
        "approved budget", "original budget",
    ],
    "Forecast": [
        "forecast", "fc", "fcst", "fcast", "projection",
        "latest estimate", "le", "revised forecast",
    ],
    "Mapping": [
        "mapping", "map", "chart of accounts", "coa", "reference",
        "lookup", "master", "dimension", "codebook",
    ],
}

def classify_sheet(sheet_name: str) -> str:
    """Return scenario label or 'Unknown' for a given sheet name."""
    name = sheet_name.lower().strip()
    best_label, best_score = "Unknown", 0
    for label, keywords in SCENARIO_KEYWORDS.items():
        for kw in keywords:
            score = fuzz.partial_ratio(name, kw)
            if score > best_score:
                best_score, best_label = score, label
    return best_label if best_score >= 65 else "Unknown"


# ── Column name mapping ────────────────────────────────────────────────────

COLUMN_SYNONYMS = {
    "Entity":      ["entity", "company", "business unit", "bu", "legal entity", "org", "branch"],
    "Department":  ["department", "dept", "cost center", "cc", "division", "team", "section"],
    "Account":     ["account", "gl", "gl account", "ledger", "account code", "acc", "account no",
                    "account name", "natural account", "chart of accounts"],
    "Month":       ["month", "period", "mth", "mo", "date", "fiscal period", "reporting period"],
    "Year":        ["year", "fy", "fiscal year", "yr", "calendar year"],
    "Scenario":    ["scenario", "type", "version", "category"],
    "Amount":      ["amount", "value", "total", "amt", "sum", "balance", "figure", "usd", "aed",
                    "actual amount", "budget amount"],
    "Description": ["description", "desc", "name", "account description", "gl description",
                    "account name", "line item"],
    "Currency":    ["currency", "ccy", "curr", "fx"],
}

def match_column(col_name: str) -> tuple[str, int]:
    """Return (standard_name, confidence_score) for a raw column name."""
    raw = str(col_name).lower().strip()
    best_std, best_score = col_name, 0
    for std, synonyms in COLUMN_SYNONYMS.items():
        for syn in synonyms:
            score = fuzz.token_sort_ratio(raw, syn)
            if score > best_score:
                best_score, best_std = score, std
    return (best_std, best_score) if best_score >= 60 else (col_name, best_score)


MONTH_COL_NAMES = {
    "jan","feb","mar","apr","may","jun","jul","aug","sep","sept","oct","nov","dec",
    "january","february","march","april","june","july","august",
    "september","october","november","december",
}

def _looks_numeric(series: pd.Series) -> bool:
    """True if >70% of non-null values in the series are numeric."""
    non_null = series.dropna()
    if len(non_null) == 0:
        return False
    if pd.api.types.is_numeric_dtype(series):
        return True
    count = 0
    for v in non_null:
        try:
            s = str(v).strip().replace(",", "").replace(" ", "")
            if s.startswith("(") and s.endswith(")"):
                s = "-" + s[1:-1]
            float(s)
            count += 1
        except (ValueError, TypeError):
            pass
    return count / len(non_null) >= 0.7


def auto_map_columns(df: pd.DataFrame) -> dict:
    """Return dict mapping raw column names to standard names. Skips month-named columns.
    Unmapped columns whose data is >=70% numeric default to Amount.
    """
    mapping = {}
    for col in df.columns:
        s = str(col).strip().lower()
        # Skip columns that are clearly month names
        try:
            n = int(s)
            if 1 <= n <= 12:
                mapping[col] = {"standard": str(col), "score": 0}
                continue
        except ValueError:
            pass
        if s in MONTH_COL_NAMES:
            mapping[col] = {"standard": str(col), "score": 0}
            continue
        std, score = match_column(col)
        if score < 60 and _looks_numeric(df[col]):
            mapping[col] = {"standard": "Amount", "score": 0}
        else:
            mapping[col] = {"standard": std, "score": score}
    return mapping


# ── Header row detection ───────────────────────────────────────────────────

def find_header_row(df_raw: pd.DataFrame, max_search: int = 15) -> int:
    """Heuristic: find the row that looks most like a header."""
    for i, row in df_raw.head(max_search).iterrows():
        non_null = row.dropna()
        if len(non_null) >= 3:
            str_count = sum(1 for v in non_null if isinstance(v, str) and len(str(v).strip()) > 0)
            num_count = sum(1 for v in non_null if isinstance(v, (int, float)))
            if str_count >= 2 and str_count >= num_count:
                return i
    return 0


# ── Month standardization ─────────────────────────────────────────────────

MONTH_MAP = {
    "jan": 1, "january": 1, "01": 1, "1": 1,
    "feb": 2, "february": 2, "02": 2, "2": 2,
    "mar": 3, "march": 3, "03": 3, "3": 3,
    "apr": 4, "april": 4, "04": 4, "4": 4,
    "may": 5, "05": 5, "5": 5,
    "jun": 6, "june": 6, "06": 6, "6": 6,
    "jul": 7, "july": 7, "07": 7, "7": 7,
    "aug": 8, "august": 8, "08": 8, "8": 8,
    "sep": 9, "september": 9, "sept": 9, "09": 9, "9": 9,
    "oct": 10, "october": 10, "10": 10,
    "nov": 11, "november": 11, "11": 11,
    "dec": 12, "december": 12, "12": 12,
}

MONTH_NAMES = {
    1: "Jan", 2: "Feb", 3: "Mar", 4: "Apr", 5: "May", 6: "Jun",
    7: "Jul", 8: "Aug", 9: "Sep", 10: "Oct", 11: "Nov", 12: "Dec",
}

def standardize_month(val) -> str:
    """Convert any month representation to 3-letter abbreviation."""
    if pd.isna(val):
        return "Unknown"
    s = str(val).lower().strip()
    # Try direct lookup
    if s in MONTH_MAP:
        return MONTH_NAMES[MONTH_MAP[s]]
    # Try parsing as date
    try:
        dt = pd.to_datetime(val, dayfirst=False, errors="raise")
        return MONTH_NAMES[dt.month]
    except Exception:
        pass
    # Fuzzy fallback
    best_key, best_score = s, 0
    for k in MONTH_MAP:
        score = fuzz.ratio(s, k)
        if score > best_score:
            best_score, best_key = score, k
    if best_score >= 70:
        return MONTH_NAMES[MONTH_MAP[best_key]]
    return str(val)


def clean_numeric(val) -> float | None:
    """Parse a value into float, handling strings like '(1,234.56)'."""
    if pd.isna(val):
        return None
    s = str(val).strip().replace(",", "").replace(" ", "")
    # Parentheses = negative
    if s.startswith("(") and s.endswith(")"):
        s = "-" + s[1:-1]
    try:
        return float(s)
    except ValueError:
        return None
