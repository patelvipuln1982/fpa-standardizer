"""
Transform raw Excel sheets into the standardized output format.

Output schema:
  Entity | Department | Account | Description | Month | Year | Scenario | Amount | Currency
"""
import io
import re
import numpy as np
import pandas as pd
from .detector import (
    classify_sheet, auto_map_columns, find_header_row,
    standardize_month, clean_numeric, MONTH_NAMES,
)

STANDARD_COLS = ["Entity", "Department", "Account", "Description",
                 "Month", "Year", "Scenario", "Amount", "Currency", "Source"]


def read_sheet_smart(xl: pd.ExcelFile, sheet: str) -> pd.DataFrame:
    """Read a sheet, detect header row, return clean DataFrame."""
    raw = xl.parse(sheet, header=None, dtype=str)
    raw = raw.dropna(how="all").reset_index(drop=True)

    hrow = find_header_row(raw)
    df = xl.parse(sheet, header=hrow, dtype=str)
    df = df.dropna(how="all").reset_index(drop=True)

    # Drop fully-empty columns
    df = df.loc[:, df.notna().any()]

    # Rename Unnamed columns
    df.columns = [
        c if not str(c).startswith("Unnamed") else f"_col{i}"
        for i, c in enumerate(df.columns)
    ]
    return df


MONTH_ABBREVS = {"jan","feb","mar","apr","may","jun",
                  "jul","aug","sep","sept","oct","nov","dec"}
MONTH_FULL    = {"january","february","march","april","june","july","august",
                 "september","october","november","december"}

def _detect_wide_format(df: pd.DataFrame, col_map: dict) -> bool:
    """True if data looks wide (months as column headers)."""
    month_cols = 0
    for raw_col in df.columns:
        std = col_map.get(raw_col, {}).get("standard", raw_col)
        if std == "Month":
            return False   # already has a Month column → long format
        # check if column header itself is a month name/abbrev or integer 1-12
        s = str(raw_col).strip().lower()
        if s in MONTH_ABBREVS or s in MONTH_FULL:
            month_cols += 1
        else:
            try:
                n = int(s)
                if 1 <= n <= 12:
                    month_cols += 1
            except Exception:
                pass
    return month_cols >= 2


def _pivot_wide_to_long(df: pd.DataFrame, col_map: dict,
                        scenario: str, entity: str) -> pd.DataFrame:
    """Unpivot wide (month-column) format into long rows."""
    id_cols, month_cols = [], []
    for raw_col in df.columns:
        std = col_map.get(raw_col, {}).get("standard", raw_col)
        if std in ("Account", "Description", "Department", "Entity", "Currency", "Year"):
            id_cols.append(raw_col)
        else:
            s = str(raw_col).strip().lower()
            is_month = s in MONTH_ABBREVS or s in MONTH_FULL
            if not is_month:
                try:
                    n = int(s)
                    is_month = (1 <= n <= 12)
                except Exception:
                    pass
            if is_month:
                month_cols.append(raw_col)
            else:
                id_cols.append(raw_col)

    if not month_cols:
        return pd.DataFrame()

    melted = df.melt(id_vars=id_cols, value_vars=month_cols,
                     var_name="_raw_month", value_name="_amount")
    melted["Month"] = melted["_raw_month"].apply(standardize_month)
    melted["Amount"] = melted["_amount"].apply(clean_numeric)
    melted.drop(columns=["_raw_month", "_amount"], inplace=True)

    # Rename id columns
    rename = {}
    for c in id_cols:
        std = col_map.get(c, {}).get("standard", c)
        if std in ("Account", "Description", "Department", "Entity", "Currency", "Year"):
            rename[c] = std
    melted.rename(columns=rename, inplace=True)

    melted["Scenario"] = scenario
    if "Entity" not in melted.columns:
        melted["Entity"] = entity
    return melted


def _map_long_format(df: pd.DataFrame, col_map: dict,
                     scenario: str, entity: str) -> pd.DataFrame:
    """Map already-long format using column mapping."""
    rename = {}
    used_targets = set()
    for raw, info in col_map.items():
        std = info["standard"]
        if std in STANDARD_COLS and raw in df.columns and std not in used_targets:
            rename[raw] = std
            used_targets.add(std)
    df = df.rename(columns=rename)

    if "Month" in df.columns:
        df["Month"] = df["Month"].apply(standardize_month)
    if "Amount" in df.columns:
        df["Amount"] = df["Amount"].apply(clean_numeric)

    df["Scenario"] = scenario
    if "Entity" not in df.columns:
        df["Entity"] = entity
    return df


def transform_sheet(xl: pd.ExcelFile, sheet: str,
                    scenario: str, entity: str,
                    extra_mappings: dict | None = None) -> tuple[pd.DataFrame, list]:
    """
    Transform one sheet → standard rows.
    Returns (standardized_df, error_list).
    """
    errors = []
    try:
        df = read_sheet_smart(xl, sheet)
    except Exception as e:
        return pd.DataFrame(), [f"Sheet '{sheet}': read error – {e}"]

    if df.empty or df.shape[0] < 2:
        return pd.DataFrame(), [f"Sheet '{sheet}': not enough data rows"]

    col_map = auto_map_columns(df)

    if _detect_wide_format(df, col_map):
        out = _pivot_wide_to_long(df, col_map, scenario, entity)
    else:
        out = _map_long_format(df, col_map, scenario, entity)

    if out.empty:
        return out, [f"Sheet '{sheet}': could not extract rows"]

    # Apply external account / dept mappings
    if extra_mappings:
        if "account_map" in extra_mappings and "Account" in out.columns:
            out["Account"] = out["Account"].map(extra_mappings["account_map"]).fillna(out["Account"])
        if "dept_map" in extra_mappings and "Department" in out.columns:
            out["Department"] = out["Department"].map(extra_mappings["dept_map"]).fillna(out["Department"])

    # Deduplicate columns (keep first occurrence)
    out = out.loc[:, ~out.columns.duplicated(keep="first")]

    # Ensure all standard columns exist
    for col in STANDARD_COLS:
        if col not in out.columns:
            out[col] = None

    out["Source"] = f"{entity} / {sheet}"

    # Keep only standard cols
    out = out.reindex(columns=STANDARD_COLS).copy()

    # Drop rows with no amount
    out = out[out["Amount"].notna()]

    # Default currency
    if out["Currency"].isna().all():
        out["Currency"] = "USD"

    return out.reset_index(drop=True), errors


def process_workbook(file_bytes: bytes, filename: str,
                     extra_mappings: dict | None = None,
                     sheet_overrides: dict | None = None) -> dict:
    """
    Process an entire workbook.
    Returns {
      "data": DataFrame,
      "errors": list,
      "sheet_classifications": dict,
      "col_mappings": dict,
    }
    """
    entity = re.sub(r"\.(xlsx?|xls)$", "", filename, flags=re.I)
    all_frames, all_errors = [], []
    sheet_classifications = {}
    col_mappings = {}

    xl = pd.ExcelFile(io.BytesIO(file_bytes))

    for sheet in xl.sheet_names:
        # Determine scenario
        if sheet_overrides and sheet in sheet_overrides:
            scenario = sheet_overrides[sheet]
        else:
            scenario = classify_sheet(sheet)

        sheet_classifications[sheet] = scenario

        if scenario in ("Mapping", "Unknown"):
            continue

        df, errs = transform_sheet(xl, sheet, scenario, entity, extra_mappings)
        all_errors.extend(errs)
        if not df.empty:
            all_frames.append(df)
            # Store col mappings for UI display
            try:
                raw_df = read_sheet_smart(xl, sheet)
                col_mappings[sheet] = auto_map_columns(raw_df)
            except Exception:
                pass

    combined = pd.concat(all_frames, ignore_index=True) if all_frames else pd.DataFrame(columns=STANDARD_COLS)
    return {
        "data": combined,
        "errors": all_errors,
        "sheet_classifications": sheet_classifications,
        "col_mappings": col_mappings,
    }


def generate_output_excel(combined: pd.DataFrame, errors: list) -> bytes:
    """Build the final output workbook as bytes."""
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="xlsxwriter") as writer:
        wb = writer.book

        # ── Formats ──
        hdr_fmt   = wb.add_format({"bold": True, "bg_color": "#1B3A6B", "font_color": "white",
                                    "border": 1, "font_size": 11})
        num_fmt   = wb.add_format({"num_format": "#,##0.00", "border": 1})
        str_fmt   = wb.add_format({"border": 1})
        title_fmt = wb.add_format({"bold": True, "font_size": 14, "font_color": "#1B3A6B"})
        pct_fmt   = wb.add_format({"num_format": "0.0%", "border": 1})
        red_fmt   = wb.add_format({"font_color": "red",     "border": 1,
                                    "num_format": "#,##0.00"})
        grn_fmt   = wb.add_format({"font_color": "#006400", "border": 1,
                                    "num_format": "#,##0.00"})
        fmt = {
            "hdr": hdr_fmt, "num": num_fmt, "str": str_fmt,
            "title": title_fmt, "pct": pct_fmt,
            "red": red_fmt, "grn": grn_fmt,
        }

        # ── 1. Clean Data ──
        if not combined.empty:
            combined.to_excel(writer, sheet_name="Clean Data", index=False, startrow=1)
            ws = writer.sheets["Clean Data"]
            ws.write(0, 0, "Standardized Financial Data", title_fmt)
            for col_num, col_name in enumerate(combined.columns):
                ws.write(1, col_num, col_name, hdr_fmt)
            for row_num in range(len(combined)):
                for col_num, col_name in enumerate(combined.columns):
                    val = combined.iloc[row_num][col_name]
                    if col_name == "Amount":
                        ws.write(row_num + 2, col_num, val if pd.notna(val) else 0, num_fmt)
                    else:
                        ws.write(row_num + 2, col_num, "" if pd.isna(val) else str(val), str_fmt)
            ws.set_column("A:J", 18)
            ws.freeze_panes(2, 0)

        # ── 2. Summary Dashboard ──
        ws2 = wb.add_worksheet("Summary Dashboard")
        ws2.write("A1", "FP&A Standardization Summary", title_fmt)
        ws2.set_column("A:F", 22)

        if not combined.empty:
            actual  = combined[combined["Scenario"] == "Actual"]["Amount"].sum()
            budget  = combined[combined["Scenario"] == "Budget"]["Amount"].sum()
            forecast = combined[combined["Scenario"] == "Forecast"]["Amount"].sum()
            variance = actual - budget
            rows    = len(combined)
            unmapped = combined["Account"].isna().sum() + (combined["Account"] == "Account").sum()

            kpis = [
                ("Total Actual",    actual,   "#1B3A6B"),
                ("Total Budget",    budget,   "#2E6DA4"),
                ("Forecast",        forecast, "#3A86C8"),
                ("Variance (A-B)",  variance, "#C0392B" if variance < 0 else "#27AE60"),
                ("Rows Processed",  rows,     "#555555"),
                ("Unmapped Accounts", unmapped, "#E67E22"),
            ]

            for i, (label, val, color) in enumerate(kpis):
                box_fmt = wb.add_format({"bold": True, "bg_color": color,
                                          "font_color": "white", "border": 2,
                                          "font_size": 12, "align": "center"})
                val_fmt = wb.add_format({"bg_color": "#F0F4F8", "border": 2,
                                          "num_format": "#,##0.00" if i < 4 else "#,##0",
                                          "font_size": 12, "align": "center"})
                ws2.write(2, i, label, box_fmt)
                ws2.write(3, i, val, val_fmt)

            # Entity summary
            if "Entity" in combined.columns:
                ws2.write("A6", "Entity Summary", hdr_fmt)
                ws2.write("B6", "Actual", hdr_fmt)
                ws2.write("C6", "Budget", hdr_fmt)
                ws2.write("D6", "Variance", hdr_fmt)

                entity_actual  = combined[combined["Scenario"] == "Actual"].groupby("Entity")["Amount"].sum()
                entity_budget  = combined[combined["Scenario"] == "Budget"].groupby("Entity")["Amount"].sum()
                entities = sorted(set(list(entity_actual.index) + list(entity_budget.index)))

                for j, ent in enumerate(entities):
                    a = entity_actual.get(ent, 0)
                    b = entity_budget.get(ent, 0)
                    v = a - b
                    ws2.write(6 + j, 0, str(ent), str_fmt)
                    ws2.write(6 + j, 1, a, num_fmt)
                    ws2.write(6 + j, 2, b, num_fmt)
                    ws2.write(6 + j, 3, v, red_fmt if v < 0 else grn_fmt)

        # ── 3. Error Log ──
        ws3 = wb.add_worksheet("Error Log")
        ws3.write("A1", "Transformation Errors & Warnings", title_fmt)
        ws3.write("A2", "Error", hdr_fmt)
        ws3.set_column("A:A", 80)
        for i, err in enumerate(errors):
            ws3.write(2 + i, 0, err, str_fmt)
        if not errors:
            ws3.write("A3", "✓ No errors found", grn_fmt)

        # ── 4. Unmapped Items ──
        ws4 = wb.add_worksheet("Unmapped Items")
        ws4.write("A1", "Rows with Missing Mappings", title_fmt)
        if not combined.empty:
            unmapped_df = combined[
                combined["Account"].isna() |
                combined["Department"].isna() |
                (combined["Amount"] == 0)
            ].copy()
            if not unmapped_df.empty:
                unmapped_df.to_excel(writer, sheet_name="Unmapped Items",
                                     index=False, startrow=1)
                for col_num, col_name in enumerate(unmapped_df.columns):
                    ws4.write(1, col_num, col_name, hdr_fmt)
            else:
                ws4.write("A3", "✓ All rows mapped successfully", grn_fmt)
        ws4.set_column("A:J", 18)

        # ── 5–8. Advanced Analytics Sheets ──
        if not combined.empty:
            try:
                from .analytics_gross_margin import classify_accounts
                from .analytics_revenue      import write_revenue_sheet
                from .analytics_forecasting  import write_forecast_sheet
                from .analytics_gross_margin import write_gross_margin_sheet
                from .analytics_bi_insurance import write_bi_insurance_sheet

                acct_cls   = classify_accounts(combined)
                rev_accts  = [a for a, c in acct_cls.items() if c == "Revenue"]
                cogs_accts = [a for a, c in acct_cls.items() if c == "COGS"]

                write_revenue_sheet(wb, combined, fmt, rev_accts)
                write_forecast_sheet(wb, combined, fmt, rev_accts)
                write_gross_margin_sheet(wb, combined, fmt, rev_accts, cogs_accts)
                write_bi_insurance_sheet(wb, combined, fmt, rev_accts)
            except Exception as _ae:
                ws_err = wb.add_worksheet("Analytics Error")
                ws_err.write("A1", f"Analytics sheets failed: {_ae}", fmt["str"])

        # ── 10. Overview Charts ──
        if not combined.empty:
            ws5 = wb.add_worksheet("Charts")
            ws5.write("A1", "Financial Charts", title_fmt)
            ws5.set_column("A:C", 22)

            # ─ Data block 1: Actual vs Budget by Entity ─
            act_by_ent = combined[combined["Scenario"] == "Actual"].groupby("Entity")["Amount"].sum()
            bud_by_ent = combined[combined["Scenario"] == "Budget"].groupby("Entity")["Amount"].sum()
            entities = sorted(set(list(act_by_ent.index) + list(bud_by_ent.index)))

            d1 = 2  # 0-indexed start row for first data block
            ws5.write(d1, 0, "Entity", hdr_fmt)
            ws5.write(d1, 1, "Actual", hdr_fmt)
            ws5.write(d1, 2, "Budget", hdr_fmt)
            for j, ent in enumerate(entities):
                ws5.write(d1 + 1 + j, 0, str(ent), str_fmt)
                ws5.write(d1 + 1 + j, 1, float(act_by_ent.get(ent, 0)), num_fmt)
                ws5.write(d1 + 1 + j, 2, float(bud_by_ent.get(ent, 0)), num_fmt)
            if entities:
                c1 = wb.add_chart({"type": "bar"})
                c1.add_series({
                    "name": "Actual",
                    "categories": ["Charts", d1 + 1, 0, d1 + len(entities), 0],
                    "values":     ["Charts", d1 + 1, 1, d1 + len(entities), 1],
                    "fill": {"color": "#1B3A6B"},
                })
                c1.add_series({
                    "name": "Budget",
                    "categories": ["Charts", d1 + 1, 0, d1 + len(entities), 0],
                    "values":     ["Charts", d1 + 1, 2, d1 + len(entities), 2],
                    "fill": {"color": "#3B82F6"},
                })
                c1.set_title({"name": "Actual vs Budget by Entity"})
                c1.set_x_axis({"name": "Amount"})
                c1.set_style(10)
                ws5.insert_chart(d1, 4, c1, {"x_scale": 1.8, "y_scale": 1.4})

            # ─ Data block 2: Monthly Trend ─
            month_order = ["Jan","Feb","Mar","Apr","May","Jun",
                           "Jul","Aug","Sep","Oct","Nov","Dec"]
            act_by_mo = combined[combined["Scenario"] == "Actual"].groupby("Month")["Amount"].sum()
            bud_by_mo = combined[combined["Scenario"] == "Budget"].groupby("Month")["Amount"].sum()
            present_months = [m for m in month_order
                              if m in act_by_mo.index or m in bud_by_mo.index]

            d2 = d1 + max(len(entities), 1) + 3
            ws5.write(d2, 0, "Month",  hdr_fmt)
            ws5.write(d2, 1, "Actual", hdr_fmt)
            ws5.write(d2, 2, "Budget", hdr_fmt)
            for j, mo in enumerate(present_months):
                ws5.write(d2 + 1 + j, 0, mo, str_fmt)
                ws5.write(d2 + 1 + j, 1, float(act_by_mo.get(mo, 0)), num_fmt)
                ws5.write(d2 + 1 + j, 2, float(bud_by_mo.get(mo, 0)), num_fmt)
            if present_months:
                c2 = wb.add_chart({"type": "line"})
                c2.add_series({
                    "name": "Actual",
                    "categories": ["Charts", d2 + 1, 0, d2 + len(present_months), 0],
                    "values":     ["Charts", d2 + 1, 1, d2 + len(present_months), 1],
                    "line":   {"color": "#1B3A6B", "width": 2.25},
                    "marker": {"type": "circle", "size": 5,
                               "fill": {"color": "#1B3A6B"}, "border": {"color": "#1B3A6B"}},
                })
                c2.add_series({
                    "name": "Budget",
                    "categories": ["Charts", d2 + 1, 0, d2 + len(present_months), 0],
                    "values":     ["Charts", d2 + 1, 2, d2 + len(present_months), 2],
                    "line":   {"color": "#3B82F6", "width": 2.25, "dash_type": "dash"},
                    "marker": {"type": "circle", "size": 5,
                               "fill": {"color": "#3B82F6"}, "border": {"color": "#3B82F6"}},
                })
                c2.set_title({"name": "Monthly Trend: Actual vs Budget"})
                c2.set_x_axis({"name": "Month"})
                c2.set_y_axis({"name": "Amount"})
                c2.set_style(10)
                ws5.insert_chart(d2, 4, c2, {"x_scale": 1.8, "y_scale": 1.4})

            # ─ Data block 3: Amount by Scenario ─
            sc_totals = combined.groupby("Scenario")["Amount"].sum()
            scenarios_list = list(sc_totals.index)

            d3 = d2 + max(len(present_months), 1) + 3
            ws5.write(d3, 0, "Scenario", hdr_fmt)
            ws5.write(d3, 1, "Amount",   hdr_fmt)
            for j, sc in enumerate(scenarios_list):
                ws5.write(d3 + 1 + j, 0, sc, str_fmt)
                ws5.write(d3 + 1 + j, 1, float(sc_totals[sc]), num_fmt)
            if scenarios_list:
                c3 = wb.add_chart({"type": "pie"})
                c3.add_series({
                    "name": "Amount by Scenario",
                    "categories": ["Charts", d3 + 1, 0, d3 + len(scenarios_list), 0],
                    "values":     ["Charts", d3 + 1, 1, d3 + len(scenarios_list), 1],
                    "data_labels": {"percentage": True, "category": True},
                })
                c3.set_title({"name": "Amount by Scenario"})
                c3.set_style(10)
                ws5.insert_chart(d3, 4, c3, {"x_scale": 1.5, "y_scale": 1.4})

            # ─ Data block 4: Top 10 Accounts by Actual ─
            top_accts = (
                combined[combined["Scenario"] == "Actual"]
                .groupby("Account")["Amount"].sum()
                .abs().nlargest(10)
            )
            acct_names = list(top_accts.index)

            d4 = d3 + max(len(scenarios_list), 1) + 3
            ws5.write(d4, 0, "Account", hdr_fmt)
            ws5.write(d4, 1, "Amount",  hdr_fmt)
            for j, acct in enumerate(acct_names):
                ws5.write(d4 + 1 + j, 0, str(acct), str_fmt)
                ws5.write(d4 + 1 + j, 1, float(top_accts[acct]), num_fmt)
            if acct_names:
                c4 = wb.add_chart({"type": "bar"})
                c4.add_series({
                    "name": "Actual Amount",
                    "categories": ["Charts", d4 + 1, 0, d4 + len(acct_names), 0],
                    "values":     ["Charts", d4 + 1, 1, d4 + len(acct_names), 1],
                    "fill": {"color": "#1B3A6B"},
                })
                c4.set_title({"name": "Top 10 Accounts by Actual Amount"})
                c4.set_x_axis({"name": "Amount"})
                c4.set_style(10)
                ws5.insert_chart(d4, 4, c4, {"x_scale": 1.8, "y_scale": 1.4})

    buf.seek(0)
    return buf.read()
