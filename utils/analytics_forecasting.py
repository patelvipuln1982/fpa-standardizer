"""
Forecasting module: 3-month MA, 6-month MA, Holt-Winters, Linear Regression.
Excel sheet generation with all four methods side by side.
"""
import numpy as np
import pandas as pd
from .analytics_gross_margin import (
    MONTH_ORDER, CHART_ROW_HEIGHT, next_row, _write_header,
)
from .detector import MONTH_MAP, MONTH_NAMES

try:
    from statsmodels.tsa.holtwinters import ExponentialSmoothing as _ES
    _HW_OK = True
except Exception:
    _HW_OK = False
    _ES = None


FORECAST_PERIODS = 12


def _build_series(df: pd.DataFrame, rev_accts: list) -> tuple:
    """
    Return (pd.Series with chronological monthly Actual revenue, list of period labels).
    """
    sub = df[df["Scenario"] == "Actual"].copy()
    if rev_accts:
        sub = sub[sub["Account"].isin(rev_accts)]
    if sub.empty or "Month" not in sub.columns:
        return pd.Series(dtype=float), []

    grp = sub.groupby(["Year","Month"])["Amount"].sum().reset_index()
    grp["_yr"] = pd.to_numeric(grp["Year"], errors="coerce").fillna(0).astype(int)
    grp["_mo"] = grp["Month"].str.lower().map(MONTH_MAP).fillna(0).astype(int)
    grp = grp.sort_values(["_yr","_mo"])
    labels = (grp["Month"] + " " + grp["Year"].astype(str)).tolist()
    series = pd.Series(grp["Amount"].values.astype(float), index=labels)
    return series, labels


def _next_period_labels(last_label: str, n: int) -> list:
    """Generate n period labels after last_label (e.g. 'Jan 2024' -> 'Feb 2024' ...)."""
    parts = last_label.split()
    if len(parts) != 2:
        return [f"F+{i+1}" for i in range(n)]
    mo_str, yr_str = parts
    try:
        yr = int(yr_str)
        mo_idx = MONTH_ORDER.index(mo_str)
    except (ValueError, IndexError):
        return [f"F+{i+1}" for i in range(n)]
    labels = []
    for i in range(n):
        mo_idx += 1
        if mo_idx >= 12:
            mo_idx = 0
            yr += 1
        labels.append(f"{MONTH_ORDER[mo_idx]} {yr}")
    return labels


def forecast_ma(series: pd.Series, window: int, periods: int = FORECAST_PERIODS) -> pd.Series:
    """
    Rolling MA forecast: each future period re-averages the last `window` values,
    filling gaps with previously computed forecast values when actual data runs short.
    """
    if len(series) == 0:
        return pd.Series([0.0] * periods)
    extended = list(series.values.astype(float))
    forecasts = []
    for _ in range(periods):
        tail = extended[-window:] if len(extended) >= window else extended
        val = float(np.mean(tail))
        forecasts.append(val)
        extended.append(val)
    return pd.Series(forecasts)


def forecast_hw(series: pd.Series, periods: int = FORECAST_PERIODS) -> pd.Series | None:
    if not _HW_OK or _ES is None:
        return None
    n = len(series)
    if n < 4:
        return None
    try:
        if n >= 24:
            model = _ES(series, trend="add", seasonal="add", seasonal_periods=12)
        else:
            model = _ES(series, trend="add", seasonal=None)
        fit = model.fit(optimized=True, disp=False)
        return fit.forecast(periods)
    except Exception:
        return None


def forecast_regression(series: pd.Series, periods: int = FORECAST_PERIODS) -> pd.Series:
    x = np.arange(len(series), dtype=float)
    y = series.values.astype(float)
    mask = ~np.isnan(y)
    if mask.sum() < 2:
        return pd.Series([float(np.nanmean(y))] * periods)
    coeffs = np.polyfit(x[mask], y[mask], 1)
    future_x = np.arange(len(series), len(series) + periods, dtype=float)
    return pd.Series(np.polyval(coeffs, future_x))


def build_forecast_table(df: pd.DataFrame, rev_accts: list) -> pd.DataFrame:
    """
    Return DataFrame with columns:
    Period | Historical | 3MA Forecast | 6MA Forecast | HW Forecast | Regression Forecast
    """
    series, hist_labels = _build_series(df, rev_accts)
    if series.empty:
        return pd.DataFrame()

    fut_labels = _next_period_labels(hist_labels[-1] if hist_labels else "", FORECAST_PERIODS)

    ma3  = forecast_ma(series, 3)
    ma6  = forecast_ma(series, 6)
    hw   = forecast_hw(series)
    reg  = forecast_regression(series)

    # Historical rows
    hist_rows = [{"Period": lbl, "Historical": v,
                  "3MA Forecast": np.nan, "6MA Forecast": np.nan,
                  "HW Forecast": np.nan, "Regression": np.nan}
                 for lbl, v in zip(hist_labels, series.values)]

    # Forecast rows
    for i, lbl in enumerate(fut_labels):
        row = {
            "Period": lbl,
            "Historical": np.nan,
            "3MA Forecast": float(ma3.iloc[i]),
            "6MA Forecast": float(ma6.iloc[i]),
            "HW Forecast": float(hw.iloc[i]) if hw is not None else np.nan,
            "Regression": float(reg.iloc[i]),
        }
        hist_rows.append(row)

    return pd.DataFrame(hist_rows)


def write_forecast_sheet(wb, combined: pd.DataFrame, fmt: dict, rev_accts: list) -> None:
    ws = wb.add_worksheet("Forecasting")
    ws.set_column("A:A", 14)
    ws.set_column("B:G", 16)

    sub_fmt  = wb.add_format({"bold": True, "bg_color": "#1B3A6B", "font_color": "white",
                               "border": 1, "font_size": 11})
    fc_fmt   = wb.add_format({"num_format": "#,##0.00", "bg_color": "#EFF6FF", "border": 1})
    na_fmt   = wb.add_format({"align": "center", "italic": True,
                               "font_color": "#9CA3AF", "border": 1})
    hist_fmt = wb.add_format({"num_format": "#,##0.00", "bg_color": "#F9FAFB", "border": 1})
    note_fmt = wb.add_format({"italic": True, "font_color": "#6B7280", "font_size": 9})

    ws.write(0, 0, "Revenue Forecasting Dashboard", fmt["title"])
    if not _HW_OK:
        ws.write(1, 0,
                 "Note: statsmodels not installed — Holt-Winters column shows N/A. "
                 "Install with: pip install statsmodels",
                 note_fmt)

    fct_df = build_forecast_table(combined, rev_accts)
    if fct_df.empty:
        ws.write(2, 0, "Insufficient Actual data for forecasting.", fmt["str"])
        return

    series, _ = _build_series(combined, rev_accts)
    hist_n = len(series)
    total_n = len(fct_df)

    # Method descriptions
    cur = 3
    _write_header(ws, cur, "Forecasting Methods Applied", 6, sub_fmt)
    cur += 1
    methods = [
        ("3-Month Moving Average",  "Rolling 3-period avg; uses prior forecast values when actuals unavailable"),
        ("6-Month Moving Average",  "Rolling 6-period avg; uses prior forecast values when actuals unavailable"),
        ("Holt-Winters (Triple ES)","Exponential smoothing with trend + seasonality" +
         (" [ACTIVE]" if _HW_OK else " [statsmodels not installed]")),
        ("Linear Regression",       "Least-squares linear trend (numpy.polyfit)"),
    ]
    for i, (name, desc) in enumerate(methods):
        ws.write(cur + i, 0, name, fmt["hdr"])
        ws.write(cur + i, 1, desc, fmt["str"])
    cur += len(methods) + 2

    # Forecast data table
    _write_header(ws, cur, "Historical + 12-Month Forecast Comparison", 7, sub_fmt)
    cur += 1
    cols = list(fct_df.columns)
    for ci, col in enumerate(cols):
        ws.write(cur, ci, col, fmt["hdr"])
    for ri, (_, row) in enumerate(fct_df.iterrows()):
        is_forecast = ri >= hist_n
        for ci, col in enumerate(cols):
            v = row[col]
            if col == "Period":
                ws.write(cur + 1 + ri, ci, str(v), fmt["str"])
            elif pd.isna(v):
                ws.write(cur + 1 + ri, ci, "—", na_fmt)
            else:
                ws.write(cur + 1 + ri, ci, float(v),
                         fc_fmt if (is_forecast and col != "Historical") else hist_fmt)

    # Forecast charts
    chart_row = cur
    n = len(fct_df)

    # Chart 1: All methods overlay
    c1 = wb.add_chart({"type": "line"})
    series_cfg = [
        ("Historical",    "#1B3A6B", 2.5, "solid",  "circle"),
        ("3MA Forecast",  "#F59E0B", 1.5, "dash",   "diamond"),
        ("6MA Forecast",  "#10B981", 1.5, "dash",   "square"),
        ("HW Forecast",   "#8B5CF6", 1.5, "dash",   "triangle"),
        ("Regression",    "#EF4444", 1.5, "dot",    "x"),
    ]
    for sc_name, color, width, dash, marker_type in series_cfg:
        if sc_name not in cols:
            continue
        ci = cols.index(sc_name)
        c1.add_series({
            "name": sc_name,
            "categories": ["Forecasting", chart_row + 1, 0, chart_row + n, 0],
            "values":     ["Forecasting", chart_row + 1, ci, chart_row + n, ci],
            "line":   {"color": color, "width": width, "dash_type": dash},
            "marker": {"type": marker_type, "size": 4,
                       "fill": {"color": color}, "border": {"color": color}},
        })
    c1.set_title({"name": "Revenue Forecast: All Methods"})
    c1.set_x_axis({"name": "Period"})
    c1.set_y_axis({"name": "Amount"})
    c1.set_legend({"position": "bottom"})
    c1.set_style(10)
    ws.insert_chart(chart_row, len(cols) + 1, c1, {"x_scale": 2.2, "y_scale": 1.6})

    cur = next_row(cur, n)

    # Accuracy metrics (in-sample: last hist_n points)
    if hist_n >= 6:
        _write_header(ws, cur, "Forecast Accuracy Metrics (In-Sample)", 5, sub_fmt)
        cur += 1
        hist_vals = fct_df.iloc[:hist_n]["Historical"].values
        ws.write(cur, 0, "Method",  fmt["hdr"])
        ws.write(cur, 1, "MAE",     fmt["hdr"])
        ws.write(cur, 2, "RMSE",    fmt["hdr"])
        ws.write(cur, 3, "MAPE %",  fmt["hdr"])

        # Compute simple in-sample accuracy using leave-last-N-out
        eval_rows = fct_df.iloc[:hist_n].copy()
        for row_i, (method, fc_col) in enumerate([
            ("3-Month MA",   "3MA Forecast"),
            ("6-Month MA",   "6MA Forecast"),
            ("HW",           "HW Forecast"),
            ("Regression",   "Regression"),
        ]):
            if fc_col not in fct_df.columns:
                continue
            # Re-run forecasts on rolling basis for the last 6 periods
            actuals, preds = [], []
            for j in range(min(6, hist_n - 3)):
                cutoff = hist_n - 6 + j
                if cutoff < 1:
                    continue
                s_cut = pd.Series(eval_rows["Historical"].values[:cutoff])
                if "MA" in method:
                    w = 3 if "3" in method else 6
                    pred = forecast_ma(s_cut, w, 1).iloc[0]
                elif "HW" in method:
                    hw_r = forecast_hw(s_cut, 1)
                    pred = float(hw_r.iloc[0]) if hw_r is not None else np.nan
                else:
                    pred = float(forecast_regression(s_cut, 1).iloc[0])
                actuals.append(eval_rows["Historical"].values[cutoff])
                preds.append(pred)
            if not actuals:
                continue
            a_arr = np.array(actuals, dtype=float)
            p_arr = np.array(preds, dtype=float)
            mask = ~(np.isnan(a_arr) | np.isnan(p_arr))
            if mask.sum() < 2:
                continue
            mae  = np.mean(np.abs(a_arr[mask] - p_arr[mask]))
            rmse = np.sqrt(np.mean((a_arr[mask] - p_arr[mask]) ** 2))
            mape = np.mean(np.abs((a_arr[mask] - p_arr[mask]) /
                                   np.where(a_arr[mask] == 0, np.nan, a_arr[mask]))) * 100

            ws.write(cur + 1 + row_i, 0, method,            fmt["str"])
            ws.write(cur + 1 + row_i, 1, mae,               fmt["num"])
            ws.write(cur + 1 + row_i, 2, rmse,              fmt["num"])
            ws.write(cur + 1 + row_i, 3, mape / 100 if not np.isnan(mape) else 0,
                     wb.add_format({"num_format": "0.0%", "border": 1}))
