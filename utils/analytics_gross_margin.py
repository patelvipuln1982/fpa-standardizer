"""
Gross Margin analysis + shared account classification used by all analytics modules.
"""
import re
import numpy as np
import pandas as pd
from fuzzywuzzy import fuzz
from .detector import MONTH_MAP, MONTH_NAMES

MONTH_ORDER = ["Jan","Feb","Mar","Apr","May","Jun",
               "Jul","Aug","Sep","Oct","Nov","Dec"]

CHART_ROW_HEIGHT = 22

# ── Revenue keywords (exact substring match; all lowercase) ───────────────
REVENUE_KEYWORDS = [
    # Core
    "revenue", "sales", "turnover",
    # Income variants — kept AFTER exclusions rule out non-operating income
    "service income", "product income", "trading income", "operating income",
    "underwriting income", "business income",
    # Named revenue types
    "service revenue", "product revenue", "subscription revenue",
    "license revenue", "consulting revenue", "contract revenue",
    "rental revenue", "lease revenue", "maintenance revenue",
    "professional fees revenue", "management fees revenue",
    "project revenue", "recurring revenue",
    # Insurance / financial services
    "premium income", "earned premium", "net premium",
    "gross written premium", "insurance revenue", "reinsurance revenue",
    "fee income", "commission income", "brokerage income",
    "advisory income", "fund management fee",
    # Other operating revenue
    "net sales", "gross sales", "gross revenue", "net revenue",
    "operating revenue", "total revenue",
]

# ── COGS keywords ──────────────────────────────────────────────────────────
COGS_KEYWORDS = [
    "cogs", "cost of goods sold", "cost of goods", "cost of sales",
    "cost of revenue", "cost of services", "cost of production",
    "direct cost", "direct costs", "direct labour", "direct labor",
    "direct material", "direct expenses", "manufacturing cost",
    "production cost", "variable cost", "cost of contracts",
    "claims expense", "claims incurred", "loss incurred",
    "reinsurance cost",
]

# ── Exclusion patterns — checked BEFORE revenue matching ──────────────────
# If any of these appear in the account text the account is NEVER Revenue.

# Specific phrases that contain revenue-like words but are NOT revenue
REVENUE_FALSE_POSITIVES = [
    "income tax", "tax on income", "deferred income tax", "current tax",
    "income tax payable", "income tax receivable", "income tax expense",
    "income tax provision", "corporate income tax",
    "sales tax", "vat on sales", "gst on sales", "tax on sales",
    "interest expense", "interest payable", "finance cost",
    "gain on sale", "loss on sale", "gain on disposal", "loss on disposal",
    "other comprehensive income", "oci",
    "unrealised gain", "unrealised loss", "foreign exchange gain", "fx gain",
    "intercompany revenue", "intercompany sales", "elimination",
    "contra revenue", "revenue reversal",
]

# Broad categories that are never revenue
EXCLUDE_CATEGORIES = [
    # Expenses
    "expense", "expenditure", "overhead", "opex",
    "depreciation", "amortisation", "amortization", "impairment",
    "write-off", "write-down", "write off", "bad debt",
    "provision for", "allowance for",
    # COGS handled separately above
    # Balance-sheet: assets
    "cash and cash", "cash equivalents", "bank balance",
    "accounts receivable", "trade receivable", "notes receivable",
    "other receivable", "accrued income", "prepaid",
    "advance payment", "advance to",
    "inventory", "stock in trade", "raw material", "work in progress",
    "property and equipment", "fixed asset", "capital work",
    "right-of-use", "lease asset", "goodwill", "intangible asset",
    "investment in subsidiaries", "investment in associates",
    "long-term investment", "short-term investment",
    "deferred tax asset",
    # Balance-sheet: liabilities
    "accounts payable", "trade payable", "notes payable",
    "accrued liabilities", "accrued expenses", "accrued payable",
    "deferred revenue", "unearned revenue", "contract liability",
    "loans payable", "bonds payable", "long-term debt", "short-term debt",
    "lease liability", "finance lease",
    "income tax payable", "tax payable", "vat payable", "gst payable",
    "deferred tax liability",
    # Equity
    "common stock", "ordinary shares", "share capital", "paid-in capital",
    "retained earnings", "retained profit", "accumulated losses",
    "shareholders equity", "stockholders equity", "owners equity",
    "treasury stock", "revaluation reserve", "general reserve",
    # Intercompany / eliminations
    "intercompany", "intracompany", "elimination", "consolidation adj",
    # Tax-specific
    "withholding tax", "payroll tax", "social security",
]

# ── GL account number → class mapping (common chart of accounts ranges) ───
_GL_RANGES: list[tuple[int, int, str]] = [
    (4000, 4999, "Revenue"),
    (5000, 5999, "COGS"),
    (6000, 8999, "Other"),   # operating expenses
    (1000, 1999, "Other"),   # assets
    (2000, 2999, "Other"),   # liabilities
    (3000, 3999, "Other"),   # equity
]


def _gl_class(text: str) -> str | None:
    """Return class from leading GL account number, or None if not detectable."""
    m = re.match(r"^(\d{4,6})", text.strip())
    if not m:
        return None
    n = int(m.group(1))
    for lo, hi, cls in _GL_RANGES:
        if lo <= n <= hi:
            return cls
    return None


def _contains_any(text: str, keywords: list) -> bool:
    """True if text contains any keyword as an exact substring."""
    for kw in keywords:
        if kw in text:
            return True
    return False


def _fuzzy_matches_any(text: str, keywords: list, threshold: int) -> bool:
    """True if fuzz.partial_ratio >= threshold against any keyword."""
    for kw in keywords:
        if fuzz.partial_ratio(text, kw) >= threshold:
            return True
    return False


def classify_accounts(df: pd.DataFrame, threshold: int = 72) -> dict:
    """
    Return {account_name: 'Revenue'|'COGS'|'Other'} for every unique Account.

    Classification order (first match wins):
      1. Exclusion false-positive phrases  → Other
      2. Broad exclusion categories        → Other
      3. GL account number range           → Revenue / COGS / Other
      4. Exact substring revenue match     → Revenue
      5. Exact substring COGS match        → COGS
      6. Fuzzy revenue match (≥ threshold) → Revenue
      7. Fuzzy COGS match (≥ threshold)    → COGS
      8. Default                           → Other

    Both Account and Description columns are checked when available.
    """
    result = {}
    if "Account" not in df.columns:
        return result

    desc_map: dict = {}
    if "Description" in df.columns:
        desc_map = (
            df[["Account", "Description"]]
            .dropna(subset=["Account"])
            .drop_duplicates("Account")
            .set_index("Account")["Description"]
            .to_dict()
        )

    for acct in df["Account"].dropna().unique():
        acct_str = str(acct)
        acct_lo  = acct_str.lower().strip()
        desc_lo  = str(desc_map.get(acct, "")).lower().strip()
        combined = f"{acct_lo} {desc_lo}".strip()

        # ── 1 & 2: Exclusions ────────────────────────────────────────────
        if (_contains_any(combined, REVENUE_FALSE_POSITIVES) or
                _contains_any(combined, EXCLUDE_CATEGORIES)):
            result[acct] = "Other"
            continue

        # ── 3: GL code range ─────────────────────────────────────────────
        gl_cls = _gl_class(acct_str)
        if gl_cls == "Revenue":
            result[acct] = "Revenue"
            continue
        if gl_cls == "COGS":
            result[acct] = "COGS"
            continue
        if gl_cls == "Other":
            # GL says non-revenue; still allow keyword override for clarity
            pass

        # ── 4 & 5: Exact substring match ─────────────────────────────────
        if _contains_any(combined, REVENUE_KEYWORDS):
            result[acct] = "Revenue"
            continue
        if _contains_any(combined, COGS_KEYWORDS):
            result[acct] = "COGS"
            continue

        # ── 6 & 7: Fuzzy fallback ────────────────────────────────────────
        if _fuzzy_matches_any(combined, REVENUE_KEYWORDS, threshold):
            result[acct] = "Revenue"
            continue
        if _fuzzy_matches_any(combined, COGS_KEYWORDS, threshold):
            result[acct] = "COGS"
            continue

        result[acct] = "Other"

    return result


def classification_summary(df: pd.DataFrame) -> pd.DataFrame:
    """
    Return a DataFrame showing every account, its classification,
    and the signal that drove the decision (for UI transparency).
    """
    if "Account" not in df.columns:
        return pd.DataFrame()

    desc_map: dict = {}
    if "Description" in df.columns:
        desc_map = (
            df[["Account", "Description"]]
            .dropna(subset=["Account"])
            .drop_duplicates("Account")
            .set_index("Account")["Description"]
            .to_dict()
        )

    rows = []
    classifications = classify_accounts(df)
    for acct, cls in classifications.items():
        acct_lo  = str(acct).lower().strip()
        desc_lo  = str(desc_map.get(acct, "")).lower().strip()
        combined = f"{acct_lo} {desc_lo}".strip()

        signal = "Default → Other"
        if _contains_any(combined, REVENUE_FALSE_POSITIVES):
            signal = "Excluded: revenue false-positive phrase"
        elif _contains_any(combined, EXCLUDE_CATEGORIES):
            signal = "Excluded: non-revenue category keyword"
        elif _gl_class(str(acct)) in ("Revenue", "COGS", "Other"):
            signal = f"GL code range → {_gl_class(str(acct))}"
        elif _contains_any(combined, REVENUE_KEYWORDS):
            matched = next(k for k in REVENUE_KEYWORDS if k in combined)
            signal = f"Exact keyword match: '{matched}'"
        elif _contains_any(combined, COGS_KEYWORDS):
            matched = next(k for k in COGS_KEYWORDS if k in combined)
            signal = f"Exact COGS keyword: '{matched}'"
        elif cls == "Revenue":
            signal = "Fuzzy keyword match (revenue)"
        elif cls == "COGS":
            signal = "Fuzzy keyword match (COGS)"

        rows.append({
            "Account": acct,
            "Description": desc_map.get(acct, ""),
            "Classification": cls,
            "Signal": signal,
        })

    return pd.DataFrame(rows).sort_values(["Classification", "Account"])


def sort_key(df: pd.DataFrame) -> pd.Series:
    """Numeric sort key from Year + Month so rows are chronological."""
    yr = pd.to_numeric(df["Year"], errors="coerce").fillna(0).astype(int)
    mo = df["Month"].str.lower().map(MONTH_MAP).fillna(0).astype(int)
    return yr * 100 + mo


def next_row(data_start: int, data_rows: int) -> int:
    return data_start + max(data_rows + 1, CHART_ROW_HEIGHT) + 3


def _write_header(ws, row: int, title: str, ncols: int, fmt) -> None:
    ws.merge_range(row, 0, row, max(ncols - 1, 1), title, fmt)


def compute_gross_margin(df: pd.DataFrame,
                         rev_accts: list, cogs_accts: list,
                         scenario: str = "Actual") -> pd.DataFrame:
    sub = df[df["Scenario"] == scenario].copy()
    sub["_sk"] = sort_key(sub)
    sub = sub.sort_values("_sk")

    rev  = (sub[sub["Account"].isin(rev_accts)].groupby(["Year","Month"])["Amount"].sum()
            if rev_accts else pd.Series(dtype=float))
    cogs = (sub[sub["Account"].isin(cogs_accts)].groupby(["Year","Month"])["Amount"].sum()
            if cogs_accts else pd.Series(dtype=float))

    all_keys = sorted(set(rev.index) | set(cogs.index),
                      key=lambda t: int(str(t[0])) * 100 + MONTH_MAP.get(str(t[1]).lower(), 0))
    rows = []
    for yr, mo in all_keys:
        r  = float(rev.get((yr, mo), 0))
        c  = float(cogs.get((yr, mo), 0))
        gp = r - c
        rows.append({
            "Year": str(yr), "Month": mo, "Revenue": r, "COGS": c,
            "Gross Profit": gp,
            "GM %": (gp / r * 100) if r != 0 else np.nan,
        })
    return pd.DataFrame(rows)


def write_gross_margin_sheet(wb, combined: pd.DataFrame, fmt: dict,
                              rev_accts: list, cogs_accts: list) -> None:
    ws = wb.add_worksheet("Gross Margin")
    ws.set_column("A:B", 12)
    ws.set_column("C:G", 16)

    sub_fmt  = wb.add_format({"bold": True, "bg_color": "#1B3A6B", "font_color": "white",
                               "border": 1, "font_size": 11})
    pct_pos  = wb.add_format({"num_format": "0.0%", "font_color": "#006400", "border": 1})
    pct_neg  = wb.add_format({"num_format": "0.0%", "font_color": "red",     "border": 1})
    pct_na   = wb.add_format({"align": "center", "border": 1, "italic": True,
                               "font_color": "#9CA3AF"})
    kpi_lbl  = wb.add_format({"bold": True, "font_size": 9, "bg_color": "#F9FAFB",
                               "font_color": "#6B7280", "border": 1, "align": "center"})
    kpi_val  = wb.add_format({"bold": True, "font_size": 15, "bg_color": "white",
                               "font_color": "#0D1B3E", "border": 2, "align": "center",
                               "num_format": "#,##0"})
    kpi_pct  = wb.add_format({"bold": True, "font_size": 15, "bg_color": "white",
                               "font_color": "#0D1B3E", "border": 2, "align": "center",
                               "num_format": "0.0%"})

    ws.write(0, 0, "Gross Margin Analysis", fmt["title"])

    warn_col = combined["Currency"].nunique() > 1 if "Currency" in combined.columns else False
    if warn_col:
        ws.write(1, 0, "Warning: multiple currencies detected — amounts may not be comparable",
                 wb.add_format({"bold": True, "font_color": "#B45309", "italic": True}))

    if not rev_accts and not cogs_accts:
        ws.write(2, 0, "No Revenue or COGS accounts detected. Check Account column values.",
                 wb.add_format({"font_color": "#EF4444", "bold": True}))
        return

    gm_df = compute_gross_margin(combined, rev_accts, cogs_accts)
    if gm_df.empty:
        ws.write(2, 0, "Insufficient data for Gross Margin calculation.", fmt["str"])
        return

    # KPI summary
    tot_rev  = gm_df["Revenue"].sum()
    tot_cogs = gm_df["COGS"].sum()
    tot_gp   = gm_df["Gross Profit"].sum()
    avg_gm   = (tot_gp / tot_rev) if tot_rev != 0 else 0

    kpi_row = 2
    for i, (label, val, is_pct) in enumerate([
        ("Total Revenue",    tot_rev,  False),
        ("Total COGS",       tot_cogs, False),
        ("Gross Profit",     tot_gp,   False),
        ("Avg GM %",         avg_gm,   True),
    ]):
        ws.write(kpi_row,     i, label, kpi_lbl)
        ws.write(kpi_row + 1, i, float(val), kpi_pct if is_pct else kpi_val)

    # Monthly GM table
    cur = kpi_row + 4
    _write_header(ws, cur, "Monthly Gross Margin Analysis", 6, sub_fmt)
    cur += 1

    cols = ["Year", "Month", "Revenue", "COGS", "Gross Profit", "GM %"]
    for ci, col in enumerate(cols):
        ws.write(cur, ci, col, fmt["hdr"])
    for ri, row in gm_df.iterrows():
        for ci, col in enumerate(cols):
            val = row[col]
            if col == "GM %":
                if pd.isna(val):
                    ws.write(cur + 1 + ri, ci, "N/A", pct_na)
                else:
                    ws.write(cur + 1 + ri, ci, val / 100,
                             pct_pos if val >= 0 else pct_neg)
            elif col in ("Revenue", "COGS", "Gross Profit"):
                ws.write(cur + 1 + ri, ci, float(val) if pd.notna(val) else 0,
                         fmt["grn"] if col == "Gross Profit" and pd.notna(val) and val >= 0
                         else fmt["red"] if col == "Gross Profit" else fmt["num"])
            else:
                ws.write(cur + 1 + ri, ci, str(val) if pd.notna(val) else "", fmt["str"])

    n = len(gm_df)
    rev_ci  = cols.index("Revenue")
    cogs_ci = cols.index("COGS")
    gp_ci   = cols.index("Gross Profit")

    # Combo chart: Revenue + COGS + Gross Profit bars
    c1 = wb.add_chart({"type": "column"})
    for col_i, color, name in [
        (rev_ci,  "#1B3A6B", "Revenue"),
        (cogs_ci, "#EF4444", "COGS"),
        (gp_ci,   "#10B981", "Gross Profit"),
    ]:
        c1.add_series({
            "name": name,
            "categories": ["Gross Margin", cur + 1, 1, cur + n, 1],
            "values":     ["Gross Margin", cur + 1, col_i, cur + n, col_i],
            "fill": {"color": color},
        })
    c1.set_title({"name": "Revenue vs COGS vs Gross Profit"})
    c1.set_x_axis({"name": "Month"})
    c1.set_y_axis({"name": "Amount"})
    c1.set_style(10)
    ws.insert_chart(cur, 7, c1, {"x_scale": 1.8, "y_scale": 1.4})

    # GM % trend line chart
    gm_ci = cols.index("GM %")
    c2 = wb.add_chart({"type": "line"})
    c2.add_series({
        "name": "GM %",
        "categories": ["Gross Margin", cur + 1, 1, cur + n, 1],
        "values":     ["Gross Margin", cur + 1, gm_ci, cur + n, gm_ci],
        "line": {"color": "#8B5CF6", "width": 2.5},
        "marker": {"type": "circle", "size": 5, "fill": {"color": "#8B5CF6"}},
    })
    c2.set_title({"name": "Gross Margin % Trend"})
    c2.set_y_axis({"name": "GM %", "num_format": "0%"})
    c2.set_style(10)
    ws.insert_chart(cur + CHART_ROW_HEIGHT, 7, c2, {"x_scale": 1.8, "y_scale": 1.2})

    cur = next_row(cur, n)

    # Entity-level GM
    if "Entity" in combined.columns and rev_accts:
        _write_header(ws, cur, "Gross Margin by Business Unit", 5, sub_fmt)
        cur += 1
        for scenario in ["Actual", "Budget"]:
            sub = combined[combined["Scenario"] == scenario]
            rev_e  = sub[sub["Account"].isin(rev_accts)].groupby("Entity")["Amount"].sum()
            cogs_e = (sub[sub["Account"].isin(cogs_accts)].groupby("Entity")["Amount"].sum()
                      if cogs_accts else pd.Series(dtype=float))
            entities = sorted(set(list(rev_e.index)))
            if not entities:
                continue
            ws.write(cur, 0, f"Scenario: {scenario}", fmt["hdr"])
            for ci, h in enumerate(["Entity","Revenue","COGS","Gross Profit","GM %"], 0):
                ws.write(cur, ci, h, fmt["hdr"])
            for ri, ent in enumerate(entities):
                r = float(rev_e.get(ent, 0))
                c_ = float(cogs_e.get(ent, 0))
                gp_ = r - c_
                gm_pct = gp_ / r if r != 0 else np.nan
                ws.write(cur + 1 + ri, 0, str(ent), fmt["str"])
                ws.write(cur + 1 + ri, 1, r,  fmt["num"])
                ws.write(cur + 1 + ri, 2, c_, fmt["num"])
                ws.write(cur + 1 + ri, 3, gp_, fmt["grn"] if gp_ >= 0 else fmt["red"])
                ws.write(cur + 1 + ri, 4,
                         gm_pct if not np.isnan(gm_pct) else "N/A",
                         pct_pos if not np.isnan(gm_pct) and gm_pct >= 0
                         else pct_neg if not np.isnan(gm_pct)
                         else pct_na)
            cur += len(entities) + 3

    # Conditional formatting heatmap on GM % column
    if n > 0:
        gm_data_first = kpi_row + 5  # approximate
        ws.conditional_format(kpi_row + 5, gm_ci, kpi_row + 5 + n - 1, gm_ci, {
            "type": "3_color_scale",
            "min_color": "#FCA5A5",
            "mid_color": "#FDE68A",
            "max_color": "#6EE7B7",
        })
