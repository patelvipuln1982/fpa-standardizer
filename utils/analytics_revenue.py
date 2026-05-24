"""
Revenue Analysis: monthly, YoY, YTD, MoM, entity breakdown, Excel sheet generation.
"""
import numpy as np
import pandas as pd
from .analytics_gross_margin import (
    MONTH_ORDER, CHART_ROW_HEIGHT, next_row, sort_key, _write_header,
)
from .detector import MONTH_MAP


def _rev(df: pd.DataFrame, rev_accts: list) -> pd.DataFrame:
    return df[df["Account"].isin(rev_accts)].copy() if rev_accts else df.copy()


def monthly_revenue(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty or "Month" not in df.columns:
        return pd.DataFrame()
    grp = df.groupby(["Month", "Scenario"])["Amount"].sum().reset_index()
    pivot = grp.pivot(index="Month", columns="Scenario", values="Amount").fillna(0)
    pivot.columns.name = None
    pivot = pivot.reindex([m for m in MONTH_ORDER if m in pivot.index])
    if "Actual" in pivot.columns:
        pivot["MoM %"] = (pivot["Actual"].pct_change() * 100).round(1)
    if "Actual" in pivot.columns and "Budget" in pivot.columns:
        pivot["Variance"] = (pivot["Actual"] - pivot["Budget"]).round(2)
        pivot["Var %"]    = (pivot["Variance"] / pivot["Budget"].replace(0, np.nan) * 100).round(1)
    return pivot.reset_index()


def yearly_revenue(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty or "Year" not in df.columns:
        return pd.DataFrame()
    grp = df.groupby(["Year", "Scenario"])["Amount"].sum().reset_index()
    pivot = grp.pivot(index="Year", columns="Scenario", values="Amount").fillna(0)
    pivot.columns.name = None
    pivot = pivot.sort_index()
    if "Actual" in pivot.columns:
        pivot["YoY %"] = (pivot["Actual"].pct_change() * 100).round(1)
    return pivot.reset_index()


def entity_revenue(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty or "Entity" not in df.columns:
        return pd.DataFrame()
    grp = df.groupby(["Entity", "Scenario"])["Amount"].sum().reset_index()
    pivot = grp.pivot(index="Entity", columns="Scenario", values="Amount").fillna(0)
    pivot.columns.name = None
    num_cols = [c for c in pivot.columns]
    total = pivot[num_cols].sum(axis=1)
    grand = total.sum()
    pivot["Contribution %"] = ((total / grand * 100).round(1)
                                if grand != 0 else 0)
    return pivot.reset_index()


def ytd_revenue(df: pd.DataFrame) -> pd.DataFrame:
    present = [m for m in MONTH_ORDER
               if m in df["Month"].values] if "Month" in df.columns else []
    if not present:
        return pd.DataFrame()
    rows = []
    for mo in present:
        idx = MONTH_ORDER.index(mo)
        months_so_far = MONTH_ORDER[:idx + 1]
        row = {"Month": mo}
        for sc in df["Scenario"].unique():
            val = df[(df["Scenario"] == sc) & (df["Month"].isin(months_so_far))]["Amount"].sum()
            row[f"YTD {sc}"] = val
        rows.append(row)
    return pd.DataFrame(rows)


def _write_tbl(ws, start: int, df: pd.DataFrame, fmt: dict, wb,
               pct_cols: tuple = (), num_cols: tuple = ()) -> None:
    pct_pos = wb.add_format({"num_format": "+0.0%;-0.0%;0.0%", "border": 1,
                              "font_color": "#059669"})
    pct_neg = wb.add_format({"num_format": "+0.0%;-0.0%;0.0%", "border": 1,
                              "font_color": "#DC2626"})
    cols = list(df.columns)
    for ci, col in enumerate(cols):
        ws.write(start, ci, col, fmt["hdr"])
    for ri, (_, row) in enumerate(df.iterrows()):
        for ci, col in enumerate(cols):
            v = row[col]
            if col in pct_cols:
                fval = float(v) / 100 if pd.notna(v) else 0
                ws.write(start + 1 + ri, ci, fval,
                         pct_pos if pd.notna(v) and v >= 0 else pct_neg)
            elif col in num_cols or (col not in ("Month","Year","Entity","Scenario","Account")):
                try:
                    fval = float(v) if pd.notna(v) else 0
                    ws.write(start + 1 + ri, ci, fval,
                             fmt["grn"] if col == "Variance" and fval >= 0
                             else fmt["red"] if col == "Variance" and fval < 0
                             else fmt["num"])
                except (TypeError, ValueError):
                    ws.write(start + 1 + ri, ci, str(v) if pd.notna(v) else "", fmt["str"])
            else:
                ws.write(start + 1 + ri, ci, str(v) if pd.notna(v) else "", fmt["str"])


def write_revenue_sheet(wb, combined: pd.DataFrame, fmt: dict, rev_accts: list) -> None:
    ws = wb.add_worksheet("Revenue Analysis")
    ws.set_column("A:A", 14)
    ws.set_column("B:J", 16)

    sub_fmt = wb.add_format({"bold": True, "bg_color": "#1B3A6B", "font_color": "white",
                              "border": 1, "font_size": 11})
    kpi_lbl = wb.add_format({"bold": True, "font_size": 9, "bg_color": "#F9FAFB",
                              "font_color": "#6B7280", "border": 1, "align": "center"})
    kpi_val = wb.add_format({"bold": True, "font_size": 14, "bg_color": "white",
                              "font_color": "#0D1B3E", "border": 2, "align": "center",
                              "num_format": "#,##0"})
    kpi_pct = wb.add_format({"bold": True, "font_size": 14, "bg_color": "white",
                              "font_color": "#0D1B3E", "border": 2, "align": "center",
                              "num_format": "+0.0%;-0.0%;0.0%"})

    ws.write(0, 0, "Revenue Analysis Dashboard", fmt["title"])
    note = ("Revenue accounts: " + ", ".join(str(a) for a in rev_accts[:6])
            if rev_accts else "All accounts used (no revenue accounts auto-detected)")
    ws.write(1, 0, note, wb.add_format({"italic": True, "font_color": "#9CA3AF",
                                         "font_size": 9}))

    rev_df = _rev(combined, rev_accts)

    # KPI row
    act = rev_df[rev_df["Scenario"] == "Actual"]["Amount"].sum()
    bud = rev_df[rev_df["Scenario"] == "Budget"]["Amount"].sum()
    fct = rev_df[rev_df["Scenario"] == "Forecast"]["Amount"].sum()
    var = act - bud
    var_pct = (var / bud) if bud != 0 else 0

    kpi_row = 3
    for i, (lbl, val, is_pct) in enumerate([
        ("Total Actual Revenue", act,     False),
        ("Total Budget Revenue", bud,     False),
        ("Forecast Revenue",     fct,     False),
        ("Variance (A-B)",       var,     False),
        ("Variance %",           var_pct, True),
    ]):
        ws.write(kpi_row,     i, lbl, kpi_lbl)
        ws.write(kpi_row + 1, i, float(val), kpi_pct if is_pct else kpi_val)

    cur = kpi_row + 4

    # ── Section 1: Monthly Revenue ──────────────────────────────────────────
    _write_header(ws, cur, "Monthly Revenue Analysis (Actual vs Budget)", 8, sub_fmt)
    cur += 1
    mo_tbl = monthly_revenue(rev_df)
    if not mo_tbl.empty:
        scenario_cols = [c for c in mo_tbl.columns
                         if c not in ("Month","MoM %","Var %","Variance")]
        _write_tbl(ws, cur, mo_tbl, fmt, wb,
                   pct_cols=("MoM %","Var %"),
                   num_cols=tuple(scenario_cols + ["Variance"]))
        n, cols = len(mo_tbl), list(mo_tbl.columns)
        # Clustered column chart
        c1 = wb.add_chart({"type": "column"})
        for sc, col in [("Actual","#1B3A6B"),("Budget","#3B82F6"),("Forecast","#60A5FA")]:
            if sc in cols:
                ci = cols.index(sc)
                c1.add_series({
                    "name": sc,
                    "categories": ["Revenue Analysis", cur + 1, 0, cur + n, 0],
                    "values":     ["Revenue Analysis", cur + 1, ci, cur + n, ci],
                    "fill": {"color": col},
                })
        c1.set_title({"name": "Monthly Revenue: Actual vs Budget"})
        c1.set_x_axis({"name": "Month"})
        c1.set_y_axis({"name": "Amount"})
        c1.set_style(10)
        ws.insert_chart(cur, len(cols) + 1, c1, {"x_scale": 2.0, "y_scale": 1.4})
        # MoM trend
        if "MoM %" in cols:
            mom_ci = cols.index("MoM %")
            c_mom = wb.add_chart({"type": "line"})
            c_mom.add_series({
                "name": "MoM Growth %",
                "categories": ["Revenue Analysis", cur + 1, 0, cur + n, 0],
                "values":     ["Revenue Analysis", cur + 1, mom_ci, cur + n, mom_ci],
                "line": {"color": "#10B981", "width": 2},
                "marker": {"type": "diamond", "size": 5},
            })
            c_mom.set_title({"name": "Month-over-Month Growth %"})
            c_mom.set_y_axis({"name": "Growth %"})
            c_mom.set_style(10)
            ws.insert_chart(cur + 16, len(cols) + 1, c_mom, {"x_scale": 2.0, "y_scale": 1.2})
        cur = next_row(cur, n)

    # ── Section 2: YoY Revenue ──────────────────────────────────────────────
    _write_header(ws, cur, "Year-over-Year Revenue Analysis", 6, sub_fmt)
    cur += 1
    yr_tbl = yearly_revenue(rev_df)
    if not yr_tbl.empty:
        sc_cols = [c for c in yr_tbl.columns if c not in ("Year","YoY %")]
        _write_tbl(ws, cur, yr_tbl, fmt, wb,
                   pct_cols=("YoY %",), num_cols=tuple(sc_cols))
        n2, cols2 = len(yr_tbl), list(yr_tbl.columns)
        c2 = wb.add_chart({"type": "column"})
        for sc, col in [("Actual","#1B3A6B"),("Budget","#3B82F6")]:
            if sc in cols2:
                ci2 = cols2.index(sc)
                c2.add_series({
                    "name": sc,
                    "categories": ["Revenue Analysis", cur + 1, 0, cur + n2, 0],
                    "values":     ["Revenue Analysis", cur + 1, ci2, cur + n2, ci2],
                    "fill": {"color": col},
                })
        c2.set_title({"name": "Year-over-Year Revenue"})
        c2.set_style(10)
        ws.insert_chart(cur, len(cols2) + 1, c2, {"x_scale": 1.8, "y_scale": 1.3})
        cur = next_row(cur, n2)

    # ── Section 3: Entity Revenue ────────────────────────────────────────────
    _write_header(ws, cur, "Revenue by Business Unit / Entity", 6, sub_fmt)
    cur += 1
    ent_tbl = entity_revenue(rev_df)
    if not ent_tbl.empty:
        sc_cols3 = [c for c in ent_tbl.columns
                    if c not in ("Entity","Contribution %")]
        _write_tbl(ws, cur, ent_tbl, fmt, wb,
                   pct_cols=("Contribution %",), num_cols=tuple(sc_cols3))
        n3, cols3 = len(ent_tbl), list(ent_tbl.columns)
        if "Actual" in cols3:
            act_ci = cols3.index("Actual")
            c3 = wb.add_chart({"type": "pie"})
            c3.add_series({
                "name": "Revenue by Entity",
                "categories": ["Revenue Analysis", cur + 1, 0, cur + n3, 0],
                "values":     ["Revenue Analysis", cur + 1, act_ci, cur + n3, act_ci],
                "data_labels": {"percentage": True, "category": True},
            })
            c3.set_title({"name": "Revenue Contribution by Entity"})
            c3.set_style(10)
            ws.insert_chart(cur, len(cols3) + 1, c3, {"x_scale": 1.8, "y_scale": 1.5})
        cur = next_row(cur, n3)

    # ── Section 4: YTD Revenue ───────────────────────────────────────────────
    _write_header(ws, cur, "Year-to-Date (YTD) Revenue", 5, sub_fmt)
    cur += 1
    ytd_tbl = ytd_revenue(rev_df)
    if not ytd_tbl.empty:
        ytd_num = [c for c in ytd_tbl.columns if c != "Month"]
        _write_tbl(ws, cur, ytd_tbl, fmt, wb, num_cols=tuple(ytd_num))
        n4, cols4 = len(ytd_tbl), list(ytd_tbl.columns)
        c4 = wb.add_chart({"type": "line"})
        colors = ["#1B3A6B","#3B82F6","#60A5FA"]
        for idx, col_nm in enumerate(cols4[1:]):
            c4.add_series({
                "name": col_nm,
                "categories": ["Revenue Analysis", cur + 1, 0, cur + n4, 0],
                "values":     ["Revenue Analysis", cur + 1, idx + 1, cur + n4, idx + 1],
                "line": {"color": colors[idx % len(colors)], "width": 2},
                "marker": {"type": "circle", "size": 4},
            })
        c4.set_title({"name": "YTD Revenue Progress"})
        c4.set_x_axis({"name": "Month"})
        c4.set_y_axis({"name": "Cumulative Amount"})
        c4.set_style(10)
        ws.insert_chart(cur, len(cols4) + 1, c4, {"x_scale": 2.0, "y_scale": 1.4})
