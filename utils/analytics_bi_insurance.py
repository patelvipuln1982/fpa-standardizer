"""
Business Interruption Insurance analytics: revenue loss, risk KPIs, seasonal analysis.
"""
import numpy as np
import pandas as pd
from .analytics_gross_margin import (
    MONTH_ORDER, CHART_ROW_HEIGHT, next_row, sort_key, _write_header,
)
from .detector import MONTH_MAP


def compute_bi_metrics(df: pd.DataFrame, rev_accts: list) -> pd.DataFrame:
    """
    Build monthly loss table comparing Actual vs Budget revenue.
    Returns: Month | Year | Actual | Budget | Revenue Loss | Loss Rate | Recovery Rate
    """
    sub = df[df["Account"].isin(rev_accts)].copy() if rev_accts else df.copy()
    sub["_sk"] = sort_key(sub)
    sub = sub.sort_values("_sk")

    act = sub[sub["Scenario"] == "Actual"].groupby(["Year","Month"])["Amount"].sum()
    bud = sub[sub["Scenario"] == "Budget"].groupby(["Year","Month"])["Amount"].sum()

    all_keys = sorted(set(act.index) | set(bud.index),
                      key=lambda t: int(str(t[0])) * 100 + MONTH_MAP.get(str(t[1]).lower(), 0))
    rows = []
    for yr, mo in all_keys:
        a = float(act.get((yr, mo), 0))
        b = float(bud.get((yr, mo), 0))
        loss = max(0.0, b - a)
        recovery = (a / b) if b != 0 else 1.0
        rows.append({
            "Year": str(yr), "Month": mo,
            "Actual Revenue": a, "Budget Revenue": b,
            "Revenue Loss": loss,
            "Loss Rate": (loss / b) if b != 0 else 0.0,
            "Recovery Rate": min(recovery, 1.0),
        })
    return pd.DataFrame(rows)


def compute_bi_kpis(loss_df: pd.DataFrame) -> dict:
    if loss_df.empty:
        return {}
    total_loss      = loss_df["Revenue Loss"].sum()
    max_loss        = loss_df["Revenue Loss"].max()
    avg_recovery    = loss_df["Recovery Rate"].mean()
    periods_at_risk = (loss_df["Revenue Loss"] > 0).sum()
    total_budget    = loss_df["Budget Revenue"].sum()
    loss_rate_pct   = (total_loss / total_budget * 100) if total_budget != 0 else 0
    # Risk score: 0-100 based on loss rate and frequency
    freq_score    = min(periods_at_risk / max(len(loss_df), 1) * 100, 100)
    severity_score = min(loss_rate_pct, 100)
    risk_score    = round((freq_score + severity_score) / 2, 1)
    return {
        "Total Revenue Loss":  total_loss,
        "Max Monthly Loss":    max_loss,
        "Avg Recovery Rate":   avg_recovery,
        "Periods at Risk":     int(periods_at_risk),
        "Overall Loss Rate %": loss_rate_pct,
        "Risk Score (0-100)":  risk_score,
    }


def seasonal_analysis(loss_df: pd.DataFrame) -> pd.DataFrame:
    if loss_df.empty or "Month" not in loss_df.columns:
        return pd.DataFrame()
    grp = loss_df.groupby("Month").agg(
        Avg_Loss=("Revenue Loss", "mean"),
        Max_Loss=("Revenue Loss", "max"),
        Frequency=("Revenue Loss", lambda x: (x > 0).sum()),
        Avg_Recovery=("Recovery Rate", "mean"),
    ).reindex([m for m in MONTH_ORDER if m in loss_df["Month"].values])
    grp.columns = ["Avg Loss", "Max Loss", "Periods at Risk", "Avg Recovery Rate"]
    return grp.reset_index()


def write_bi_insurance_sheet(wb, combined: pd.DataFrame, fmt: dict, rev_accts: list) -> None:
    ws = wb.add_worksheet("BI Insurance")
    ws.set_column("A:B", 14)
    ws.set_column("C:H", 16)

    sub_fmt  = wb.add_format({"bold": True, "bg_color": "#7F1D1D", "font_color": "white",
                               "border": 1, "font_size": 11})
    kpi_lbl  = wb.add_format({"bold": True, "font_size": 9, "bg_color": "#FEF2F2",
                               "font_color": "#7F1D1D", "border": 1, "align": "center"})
    kpi_val  = wb.add_format({"bold": True, "font_size": 14, "bg_color": "white",
                               "font_color": "#1F2937", "border": 2, "align": "center",
                               "num_format": "#,##0"})
    kpi_pct  = wb.add_format({"bold": True, "font_size": 14, "bg_color": "white",
                               "font_color": "#1F2937", "border": 2, "align": "center",
                               "num_format": "0.0%"})
    risk_red = wb.add_format({"bold": True, "font_size": 14, "bg_color": "#FEE2E2",
                               "font_color": "#DC2626", "border": 2, "align": "center",
                               "num_format": "0.0"})
    loss_fmt = wb.add_format({"num_format": "#,##0.00", "font_color": "#DC2626", "border": 1})
    rate_fmt = wb.add_format({"num_format": "0.0%", "border": 1})
    rec_grn  = wb.add_format({"num_format": "0.0%", "font_color": "#059669", "border": 1})
    rec_red  = wb.add_format({"num_format": "0.0%", "font_color": "#DC2626", "border": 1})

    ws.write(0, 0, "Business Interruption Insurance Analytics", fmt["title"])
    ws.write(1, 0,
             "Analyses revenue shortfall (Budget − Actual) as proxy for insured BI loss.",
             wb.add_format({"italic": True, "font_color": "#9CA3AF", "font_size": 9}))

    if combined.empty or "Budget" not in combined["Scenario"].values:
        ws.write(2, 0,
                 "Budget data required for BI analysis. Upload a file with Budget scenario.",
                 wb.add_format({"font_color": "#EF4444", "bold": True}))
        return

    loss_df = compute_bi_metrics(combined, rev_accts)
    if loss_df.empty:
        ws.write(2, 0, "Insufficient data for BI analysis.", fmt["str"])
        return

    kpis = compute_bi_kpis(loss_df)

    # ── KPI Cards ───────────────────────────────────────────────────────────
    kpi_row = 3
    kpi_items = [
        ("Total Revenue Loss",   kpis.get("Total Revenue Loss", 0),  False, kpi_val),
        ("Max Monthly Loss",     kpis.get("Max Monthly Loss", 0),    False, kpi_val),
        ("Avg Recovery Rate",    kpis.get("Avg Recovery Rate", 0),   True,  kpi_pct),
        ("Periods at Risk",      kpis.get("Periods at Risk", 0),     False, kpi_val),
        ("Overall Loss Rate %",  kpis.get("Overall Loss Rate %", 0)/100, True, kpi_pct),
        ("Risk Score (0-100)",   kpis.get("Risk Score (0-100)", 0),  False, risk_red),
    ]
    for i, (lbl, val, _, cell_fmt) in enumerate(kpi_items):
        ws.write(kpi_row,     i, lbl,        kpi_lbl)
        ws.write(kpi_row + 1, i, float(val), cell_fmt)

    cur = kpi_row + 4

    # ── Monthly Loss Table ──────────────────────────────────────────────────
    _write_header(ws, cur, "Monthly Revenue Loss Analysis (Budget vs Actual)", 8, sub_fmt)
    cur += 1
    cols = list(loss_df.columns)
    for ci, col in enumerate(cols):
        ws.write(cur, ci, col, fmt["hdr"])
    for ri, (_, row) in enumerate(loss_df.iterrows()):
        for ci, col in enumerate(cols):
            v = row[col]
            if col in ("Year","Month"):
                ws.write(cur + 1 + ri, ci, str(v), fmt["str"])
            elif col == "Revenue Loss":
                ws.write(cur + 1 + ri, ci, float(v), loss_fmt if v > 0 else fmt["num"])
            elif col in ("Loss Rate",):
                ws.write(cur + 1 + ri, ci, float(v), rate_fmt)
            elif col == "Recovery Rate":
                ws.write(cur + 1 + ri, ci, float(v),
                         rec_grn if v >= 0.95 else rec_red)
            else:
                ws.write(cur + 1 + ri, ci, float(v) if pd.notna(v) else 0, fmt["num"])

    n = len(loss_df)

    # Chart 1: Revenue Loss bar (red)
    act_ci  = cols.index("Actual Revenue")
    bud_ci  = cols.index("Budget Revenue")
    loss_ci = cols.index("Revenue Loss")
    c1 = wb.add_chart({"type": "column"})
    c1.add_series({
        "name": "Budget Revenue",
        "categories": ["BI Insurance", cur + 1, 1, cur + n, 1],
        "values":     ["BI Insurance", cur + 1, bud_ci, cur + n, bud_ci],
        "fill": {"color": "#3B82F6"},
    })
    c1.add_series({
        "name": "Actual Revenue",
        "categories": ["BI Insurance", cur + 1, 1, cur + n, 1],
        "values":     ["BI Insurance", cur + 1, act_ci, cur + n, act_ci],
        "fill": {"color": "#1B3A6B"},
    })
    c1.set_title({"name": "Actual vs Budget Revenue (BI View)"})
    c1.set_x_axis({"name": "Period"})
    c1.set_y_axis({"name": "Amount"})
    c1.set_style(10)
    ws.insert_chart(cur, len(cols) + 1, c1, {"x_scale": 2.0, "y_scale": 1.4})

    # Chart 2: Revenue Loss only
    c2 = wb.add_chart({"type": "column"})
    c2.add_series({
        "name": "Revenue Loss (Insured Shortfall)",
        "categories": ["BI Insurance", cur + 1, 1, cur + n, 1],
        "values":     ["BI Insurance", cur + 1, loss_ci, cur + n, loss_ci],
        "fill": {"color": "#EF4444"},
    })
    c2.set_title({"name": "Monthly Revenue Loss (BI Claim Proxy)"})
    c2.set_x_axis({"name": "Period"})
    c2.set_y_axis({"name": "Loss Amount"})
    c2.set_style(10)
    ws.insert_chart(cur + CHART_ROW_HEIGHT, len(cols) + 1, c2, {"x_scale": 2.0, "y_scale": 1.4})

    # Recovery rate line
    rec_ci = cols.index("Recovery Rate")
    c3 = wb.add_chart({"type": "line"})
    c3.add_series({
        "name": "Recovery Rate",
        "categories": ["BI Insurance", cur + 1, 1, cur + n, 1],
        "values":     ["BI Insurance", cur + 1, rec_ci, cur + n, rec_ci],
        "line": {"color": "#10B981", "width": 2.5},
        "marker": {"type": "circle", "size": 5, "fill": {"color": "#10B981"}},
    })
    c3.set_title({"name": "Revenue Recovery Rate Trend"})
    c3.set_y_axis({"name": "Recovery Rate", "num_format": "0%",
                   "min": 0, "max": 1})
    c3.set_style(10)
    ws.insert_chart(cur + CHART_ROW_HEIGHT * 2, len(cols) + 1, c3,
                    {"x_scale": 2.0, "y_scale": 1.2})

    cur = next_row(cur, n)

    # ── Seasonal Analysis ───────────────────────────────────────────────────
    seas_df = seasonal_analysis(loss_df)
    if not seas_df.empty:
        _write_header(ws, cur, "Seasonal Risk Analysis (Average by Month)", 5, sub_fmt)
        cur += 1
        s_cols = list(seas_df.columns)
        for ci, col in enumerate(s_cols):
            ws.write(cur, ci, col, fmt["hdr"])
        for ri, (_, row) in enumerate(seas_df.iterrows()):
            for ci, col in enumerate(s_cols):
                v = row[col]
                if col == "Month":
                    ws.write(cur + 1 + ri, ci, str(v), fmt["str"])
                elif col == "Avg Recovery Rate":
                    ws.write(cur + 1 + ri, ci, float(v) if pd.notna(v) else 0,
                             rec_grn if pd.notna(v) and v >= 0.95 else rec_red)
                else:
                    ws.write(cur + 1 + ri, ci, float(v) if pd.notna(v) else 0,
                             loss_fmt if col == "Avg Loss" and pd.notna(v) and v > 0
                             else fmt["num"])

        ns = len(seas_df)
        # Heatmap: conditional formatting on Avg Loss column
        avg_loss_ci = s_cols.index("Avg Loss")
        ws.conditional_format(cur + 1, avg_loss_ci, cur + ns, avg_loss_ci, {
            "type": "3_color_scale",
            "min_color": "#6EE7B7",
            "mid_color": "#FDE68A",
            "max_color": "#FCA5A5",
        })

        # Seasonal bar chart
        c4 = wb.add_chart({"type": "column"})
        c4.add_series({
            "name": "Avg Monthly Loss",
            "categories": ["BI Insurance", cur + 1, 0, cur + ns, 0],
            "values":     ["BI Insurance", cur + 1, avg_loss_ci, cur + ns, avg_loss_ci],
            "fill": {"color": "#F87171"},
        })
        c4.set_title({"name": "Seasonal Revenue Loss Pattern"})
        c4.set_x_axis({"name": "Month"})
        c4.set_y_axis({"name": "Avg Loss"})
        c4.set_style(10)
        ws.insert_chart(cur, len(s_cols) + 1, c4, {"x_scale": 1.8, "y_scale": 1.4})
        cur = next_row(cur, ns)

    # ── Risk Summary ─────────────────────────────────────────────────────────
    _write_header(ws, cur, "Risk Summary", 3, sub_fmt)
    cur += 1
    risk_items = [
        ("Total Insured Loss Exposure", f"{kpis.get('Total Revenue Loss', 0):,.2f}"),
        ("Worst Single Period Loss",    f"{kpis.get('Max Monthly Loss', 0):,.2f}"),
        ("Overall Recovery Rate",       f"{kpis.get('Avg Recovery Rate', 0)*100:.1f}%"),
        ("High-Risk Periods",           str(kpis.get("Periods at Risk", 0))),
        ("Composite Risk Score",        f"{kpis.get('Risk Score (0-100)', 0):.1f} / 100"),
    ]
    for ri, (label, val) in enumerate(risk_items):
        ws.write(cur + ri, 0, label, fmt["hdr"])
        ws.write(cur + ri, 1, val,   fmt["str"])
