"""
FP&A Data Standardizer
Streamlit application – main entry point
"""
import io
import os
import sys

sys.path.insert(0, os.path.dirname(__file__))

import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

from utils.detector import classify_sheet, auto_map_columns, COLUMN_SYNONYMS
from utils.transformer import process_workbook, generate_output_excel, STANDARD_COLS
from utils.analytics_gross_margin import classify_accounts, classification_summary
from utils.analytics_revenue import (
    monthly_revenue, yearly_revenue, entity_revenue, ytd_revenue,
)
from utils.analytics_forecasting import build_forecast_table, _HW_OK
from utils.analytics_gross_margin import compute_gross_margin
from utils.analytics_bi_insurance import compute_bi_metrics, compute_bi_kpis, seasonal_analysis
from utils.sample_generator import (
    make_sample_actual_wide,
    make_sample_budget_long,
    make_sample_multi_sheet,
)


# ── Page config ───────────────────────────────────────────────────────────

st.set_page_config(
    page_title="FP&A Data Standardizer",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)


# ── CSS ───────────────────────────────────────────────────────────────────

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@300;400;500;600;700&family=Space+Grotesk:wght@400;600;700&display=swap');

html, body, [class*="css"] { font-family: 'DM Sans', sans-serif; }

.main { background: #F7F9FC; }

/* Sidebar */
section[data-testid="stSidebar"] {
    background: linear-gradient(180deg, #0D1B3E 0%, #1B3A6B 100%);
    border-right: none;
}
section[data-testid="stSidebar"] * { color: #CBD5E1 !important; }
section[data-testid="stSidebar"] h1,
section[data-testid="stSidebar"] h2,
section[data-testid="stSidebar"] h3 { color: #FFFFFF !important; }
section[data-testid="stSidebar"] .stRadio label { color: #CBD5E1 !important; }

/* KPI cards */
.kpi-card {
    background: white;
    border-radius: 12px;
    padding: 20px 24px;
    box-shadow: 0 1px 4px rgba(0,0,0,0.08);
    border-left: 4px solid #1B3A6B;
    margin-bottom: 12px;
}
.kpi-label { font-size: 12px; font-weight: 600; color: #6B7280; text-transform: uppercase; letter-spacing: .06em; }
.kpi-value { font-size: 28px; font-weight: 700; color: #0D1B3E; font-family: 'Space Grotesk', sans-serif; }
.kpi-card.green { border-left-color: #10B981; }
.kpi-card.red   { border-left-color: #EF4444; }
.kpi-card.amber { border-left-color: #F59E0B; }
.kpi-card.blue  { border-left-color: #3B82F6; }

/* Section headers */
.section-header {
    font-family: 'Space Grotesk', sans-serif;
    font-size: 20px;
    font-weight: 700;
    color: #0D1B3E;
    border-bottom: 2px solid #E5E7EB;
    padding-bottom: 8px;
    margin: 28px 0 16px;
}

/* Step badges */
.step-badge {
    display: inline-block;
    background: #1B3A6B;
    color: white;
    border-radius: 50%;
    width: 28px;
    height: 28px;
    text-align: center;
    line-height: 28px;
    font-weight: 700;
    margin-right: 8px;
    font-size: 13px;
}

/* Status pills */
.pill-actual   { background:#DBEAFE; color:#1D4ED8; padding:2px 10px; border-radius:20px; font-size:12px; font-weight:600; }
.pill-budget   { background:#D1FAE5; color:#065F46; padding:2px 10px; border-radius:20px; font-size:12px; font-weight:600; }
.pill-forecast { background:#FEF3C7; color:#92400E; padding:2px 10px; border-radius:20px; font-size:12px; font-weight:600; }
.pill-unknown  { background:#F3F4F6; color:#374151; padding:2px 10px; border-radius:20px; font-size:12px; font-weight:600; }
.pill-mapping  { background:#EDE9FE; color:#5B21B6; padding:2px 10px; border-radius:20px; font-size:12px; font-weight:600; }

/* Upload area */
.upload-zone {
    background: white;
    border: 2px dashed #CBD5E1;
    border-radius: 12px;
    padding: 32px;
    text-align: center;
    transition: border-color .2s;
}

/* Mapping table */
.map-table th { background: #0D1B3E !important; color: white !important; }

/* Alerts */
.success-banner { background:#D1FAE5; border-left:4px solid #10B981; padding:12px 16px; border-radius:8px; color:#065F46; margin:8px 0; }
.warn-banner    { background:#FEF3C7; border-left:4px solid #F59E0B; padding:12px 16px; border-radius:8px; color:#92400E; margin:8px 0; }
.error-banner   { background:#FEE2E2; border-left:4px solid #EF4444; padding:12px 16px; border-radius:8px; color:#991B1B; margin:8px 0; }
</style>
""", unsafe_allow_html=True)


# ── Session state ─────────────────────────────────────────────────────────

def init_state():
    defaults = {
        "results": [],          # list of process_workbook dicts
        "combined": pd.DataFrame(columns=STANDARD_COLS),
        "all_errors": [],
        "account_map": {},
        "dept_map": {},
        "sheet_overrides": {},
        "output_bytes": None,
        "processed": False,
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v

init_state()


# ── Sidebar nav ───────────────────────────────────────────────────────────

with st.sidebar:
    st.markdown("## 📊 FP&A Standardizer")
    st.markdown("---")
    page = st.radio(
        "Navigation",
        ["🏠 Home & Upload", "🗂️ Sheet Classification", "🔗 Column Mapping",
         "✅ Validation", "📈 Dashboard",
         "💰 Revenue Analysis", "🔮 Forecasting", "📉 Gross Margin", "🛡️ BI Insurance",
         "⬇️ Export"],
        label_visibility="collapsed",
    )
    st.markdown("---")

    st.markdown("### 📥 Sample Files")
    col1, col2 = st.columns(2)
    with col1:
        st.download_button("Wide Actual", make_sample_actual_wide(),
                           "sample_actual_wide.xlsx", use_container_width=True)
        st.download_button("Multi-Sheet", make_sample_multi_sheet(),
                           "sample_multi_sheet.xlsx", use_container_width=True)
    with col2:
        st.download_button("Long Budget", make_sample_budget_long(),
                           "sample_budget_long.xlsx", use_container_width=True)

    st.markdown("---")
    if st.session_state.processed:
        st.markdown(
            f"""<div class="success-banner">
            ✓ <strong>{len(st.session_state.combined):,}</strong> rows processed<br>
            ✓ <strong>{len(st.session_state.results)}</strong> workbook(s) loaded
            </div>""",
            unsafe_allow_html=True,
        )


# ══════════════════════════════════════════════════════════════════════════
# PAGE 1 – Home & Upload
# ══════════════════════════════════════════════════════════════════════════

if page == "🏠 Home & Upload":
    st.markdown("""
    <h1 style='font-family:Space Grotesk;font-size:36px;color:#0D1B3E;margin-bottom:4px'>
        FP&A Data Standardizer
    </h1>
    <p style='color:#6B7280;font-size:16px;margin-bottom:32px'>
        Upload any Excel workbook — Actual, Budget, or Forecast — and get a clean,
        standardized output in seconds.
    </p>
    """, unsafe_allow_html=True)

    # Workflow diagram
    steps = [
        ("1", "Upload Files", "Excel workbooks in any format"),
        ("2", "Auto-Detect", "Sheets, columns & formats identified"),
        ("3", "Transform", "Pivoting, cleaning, standardizing"),
        ("4", "Validate", "Reconciliation & error checks"),
        ("5", "Export", "Clean Excel with dashboard"),
    ]
    cols = st.columns(len(steps))
    for col, (num, title, desc) in zip(cols, steps):
        with col:
            st.markdown(f"""
            <div style='text-align:center;padding:16px;background:white;border-radius:12px;
                        box-shadow:0 1px 4px rgba(0,0,0,.08);height:110px'>
                <div style='background:#1B3A6B;color:white;border-radius:50%;
                            width:36px;height:36px;line-height:36px;font-weight:700;
                            margin:0 auto 8px;font-size:16px'>{num}</div>
                <div style='font-weight:700;color:#0D1B3E;font-size:14px'>{title}</div>
                <div style='color:#9CA3AF;font-size:12px;margin-top:4px'>{desc}</div>
            </div>
            """, unsafe_allow_html=True)

    st.markdown("<div class='section-header'>Upload Financial Data Files</div>",
                unsafe_allow_html=True)

    uploaded = st.file_uploader(
        "Drag & drop .xlsx / .xls files here (multiple allowed)",
        type=["xlsx", "xls"],
        accept_multiple_files=True,
        help="You can upload Actuals, Budget, and Forecast files simultaneously.",
    )

    # Mapping file upload
    st.markdown("<div class='section-header'>Upload Mapping File (Optional)</div>",
                unsafe_allow_html=True)
    map_file = st.file_uploader(
        "Upload account / department mapping Excel",
        type=["xlsx", "xls"],
        key="map_uploader",
    )

    if map_file:
        try:
            xl_map = pd.ExcelFile(io.BytesIO(map_file.read()))
            st.success(f"Mapping file loaded: {xl_map.sheet_names}")
            # Parse first sheet as mapping
            mdf = xl_map.parse(xl_map.sheet_names[0])
            cols_lower = {c.lower(): c for c in mdf.columns}
            src_col = next((cols_lower[k] for k in cols_lower
                            if "source" in k or "original" in k or "from" in k), None)
            std_col = next((cols_lower[k] for k in cols_lower
                            if "standard" in k or "mapped" in k or "to" in k), None)
            if src_col and std_col:
                st.session_state.account_map = dict(
                    zip(mdf[src_col].astype(str), mdf[std_col].astype(str))
                )
                st.success(f"✓ Loaded {len(st.session_state.account_map)} account mappings")
                st.dataframe(mdf[[src_col, std_col]].head(10), use_container_width=True)
        except Exception as e:
            st.error(f"Could not read mapping file: {e}")

    st.markdown("<div class='section-header'>Process Files</div>", unsafe_allow_html=True)

    if uploaded:
        st.info(f"**{len(uploaded)} file(s)** ready to process: "
                + ", ".join(f.name for f in uploaded))

        if st.button("🚀 Process & Standardize", type="primary", use_container_width=True):
            extra_mappings = {}
            if st.session_state.account_map:
                extra_mappings["account_map"] = st.session_state.account_map
            if st.session_state.dept_map:
                extra_mappings["dept_map"] = st.session_state.dept_map

            results = []
            all_frames = []
            all_errors = []

            progress = st.progress(0)
            status   = st.empty()

            for i, f in enumerate(uploaded):
                status.text(f"Processing {f.name}…")
                progress.progress((i + 1) / len(uploaded))
                try:
                    result = process_workbook(
                        f.read(), f.name,
                        extra_mappings=extra_mappings or None,
                        sheet_overrides=st.session_state.sheet_overrides or None,
                    )
                    results.append(result)
                    if not result["data"].empty:
                        all_frames.append(result["data"])
                    all_errors.extend(result["errors"])
                except Exception as e:
                    all_errors.append(f"FATAL – {f.name}: {e}")

            combined = pd.concat(all_frames, ignore_index=True) if all_frames else pd.DataFrame(columns=STANDARD_COLS)

            st.session_state.results  = results
            st.session_state.combined = combined
            st.session_state.all_errors = all_errors
            st.session_state.processed  = True
            st.session_state.output_bytes = generate_output_excel(combined, all_errors)

            progress.progress(1.0)
            status.empty()
            st.success(f"✅ Done! {len(combined):,} rows standardized from {len(uploaded)} file(s).")
            st.balloons()
    else:
        st.markdown("""
        <div class='warn-banner'>
        ℹ️ No files uploaded yet. Use the uploader above or download sample files from the sidebar.
        </div>""", unsafe_allow_html=True)


# ══════════════════════════════════════════════════════════════════════════
# PAGE 2 – Sheet Classification
# ══════════════════════════════════════════════════════════════════════════

elif page == "🗂️ Sheet Classification":
    st.markdown("<h2 style='font-family:Space Grotesk;color:#0D1B3E'>Sheet Classification</h2>",
                unsafe_allow_html=True)

    if not st.session_state.results:
        st.warning("No files processed yet. Go to **Home & Upload** first.")
    else:
        for res_idx, result in enumerate(st.session_state.results):
            source = list(result["sheet_classifications"].keys())
            if not source:
                continue

            file_label = f"Workbook {res_idx + 1}"
            if result["data"] is not None and not result["data"].empty:
                sources = result["data"]["Source"].unique()
                if len(sources):
                    file_label = sources[0].split(" / ")[0]

            st.markdown(f"<div class='section-header'>{file_label}</div>",
                        unsafe_allow_html=True)

            rows = []
            for sheet, scenario in result["sheet_classifications"].items():
                override_key = f"override_{res_idx}_{sheet}"
                rows.append({
                    "Sheet Name": sheet,
                    "Auto-Detected Scenario": scenario,
                    "_key": override_key,
                })

            for r in rows:
                col1, col2, col3 = st.columns([3, 2, 2])
                with col1:
                    st.markdown(f"**{r['Sheet Name']}**")
                with col2:
                    pill_class = f"pill-{r['Auto-Detected Scenario'].lower()}"
                    st.markdown(
                        f"<span class='{pill_class}'>{r['Auto-Detected Scenario']}</span>",
                        unsafe_allow_html=True,
                    )
                with col3:
                    override = st.selectbox(
                        "Override",
                        ["(auto)", "Actual", "Budget", "Forecast", "Mapping", "Skip"],
                        key=r["_key"],
                        label_visibility="collapsed",
                    )
                    if override != "(auto)":
                        st.session_state.sheet_overrides[r["Sheet Name"]] = override

            # Show column mapping for sheets that were processed
            if result["col_mappings"]:
                with st.expander("🔍 Column detection detail"):
                    for sheet, cmap in result["col_mappings"].items():
                        st.markdown(f"**{sheet}**")
                        rows_data = [
                            {"Raw Column": raw, "Detected Standard": info["standard"],
                             "Confidence": f"{info['score']}%"}
                            for raw, info in cmap.items()
                        ]
                        st.dataframe(pd.DataFrame(rows_data), use_container_width=True,
                                     hide_index=True)


# ══════════════════════════════════════════════════════════════════════════
# PAGE 3 – Column Mapping
# ══════════════════════════════════════════════════════════════════════════

elif page == "🔗 Column Mapping":
    st.markdown("<h2 style='font-family:Space Grotesk;color:#0D1B3E'>Column Mapping</h2>",
                unsafe_allow_html=True)

    if not st.session_state.results:
        st.warning("No files processed yet.")
    else:
        st.markdown("""
        <div class='warn-banner'>
        Review auto-detected column mappings below. Override any incorrect mappings.
        Re-run processing from the Home page to apply changes.
        </div>""", unsafe_allow_html=True)

        std_options = list(COLUMN_SYNONYMS.keys()) + ["(ignore)"]

        for res_idx, result in enumerate(st.session_state.results):
            for sheet, cmap in result.get("col_mappings", {}).items():
                st.markdown(f"<div class='section-header'>Sheet: {sheet}</div>",
                            unsafe_allow_html=True)

                header_cols = st.columns([3, 3, 2, 3])
                for h, label in zip(header_cols,
                                    ["Raw Column", "Auto-Detected", "Confidence", "Override"]):
                    h.markdown(f"**{label}**")

                for raw_col, info in cmap.items():
                    c1, c2, c3, c4 = st.columns([3, 3, 2, 3])
                    c1.markdown(f"`{raw_col}`")
                    c2.markdown(f"**{info['standard']}**")
                    score = info["score"]
                    color = "#10B981" if score >= 80 else "#F59E0B" if score >= 60 else "#EF4444"
                    c3.markdown(
                        f"<span style='color:{color};font-weight:600'>{score}%</span>",
                        unsafe_allow_html=True,
                    )
                    default_idx = std_options.index(info["standard"]) if info["standard"] in std_options else 0
                    c4.selectbox(
                        "override",
                        std_options,
                        index=default_idx,
                        key=f"colmap_{res_idx}_{sheet}_{raw_col}",
                        label_visibility="collapsed",
                    )

        # Manual account mapping editor
        st.markdown("<div class='section-header'>Manual Account Mapping</div>",
                    unsafe_allow_html=True)
        st.markdown("Add custom source→standard account mappings:")

        if st.session_state.combined is not None and not st.session_state.combined.empty:
            unmapped_accts = sorted(st.session_state.combined["Account"].dropna().unique())
            col_a, col_b, col_btn = st.columns([3, 3, 1])
            src = col_a.selectbox("Source Account", unmapped_accts, key="map_src")
            tgt = col_b.text_input("Maps To", key="map_tgt",
                                   placeholder="Enter standard account name")
            if col_btn.button("Add", use_container_width=True) and src and tgt:
                st.session_state.account_map[src] = tgt
                st.success(f"Mapped: {src} → {tgt}")

            if st.session_state.account_map:
                st.dataframe(
                    pd.DataFrame(list(st.session_state.account_map.items()),
                                 columns=["Source", "Standard"]),
                    use_container_width=True, hide_index=True,
                )


# ══════════════════════════════════════════════════════════════════════════
# PAGE 4 – Validation
# ══════════════════════════════════════════════════════════════════════════

elif page == "✅ Validation":
    st.markdown("<h2 style='font-family:Space Grotesk;color:#0D1B3E'>Validation & Quality Checks</h2>",
                unsafe_allow_html=True)

    if not st.session_state.processed:
        st.warning("No data processed yet.")
    else:
        df = st.session_state.combined

        checks = []

        # 1. Row count
        checks.append(("Total rows loaded", len(df), len(df) > 0, ""))

        # 2. Missing amounts
        missing_amt = df["Amount"].isna().sum()
        checks.append(("Rows with missing Amount", missing_amt, missing_amt == 0,
                        "Consider reviewing source data for blank cells"))

        # 3. Missing accounts
        missing_acc = df["Account"].isna().sum()
        checks.append(("Rows with missing Account", missing_acc, missing_acc == 0,
                        "Add mappings in the Column Mapping page"))

        # 4. Duplicates
        dup_cols = [c for c in ["Entity","Department","Account","Month","Year","Scenario"] if c in df.columns]
        dupes = df.duplicated(subset=dup_cols).sum() if dup_cols else 0
        checks.append(("Duplicate rows (same key columns)", dupes, dupes == 0,
                        "Duplicates will be included in output — review source"))

        # 5. Scenarios detected
        scenarios = df["Scenario"].unique().tolist() if "Scenario" in df.columns else []
        checks.append((f"Scenarios found: {', '.join(scenarios) or 'none'}", len(scenarios),
                        len(scenarios) > 0, ""))

        # 6. Zero amounts
        zeros = (df["Amount"] == 0).sum()
        checks.append(("Rows with zero amount", zeros, zeros < len(df) * 0.1,
                        "High zero count may indicate mapping issues"))

        # Display checks
        st.markdown("<div class='section-header'>Quality Check Results</div>",
                    unsafe_allow_html=True)

        for label, val, passed, note in checks:
            icon = "✅" if passed else "⚠️"
            badge_color = "#D1FAE5" if passed else "#FEF3C7"
            text_color  = "#065F46" if passed else "#92400E"
            st.markdown(
                f"""<div style='background:{badge_color};color:{text_color};
                    padding:10px 16px;border-radius:8px;margin:4px 0;
                    display:flex;align-items:center;justify-content:space-between'>
                    <span>{icon} {label}</span>
                    <strong>{val}</strong>
                </div>
                {'<div style="color:#9CA3AF;font-size:12px;margin:-2px 0 6px 32px">'+note+'</div>' if note else ''}
                """,
                unsafe_allow_html=True,
            )

        # Error log
        st.markdown("<div class='section-header'>Processing Errors</div>",
                    unsafe_allow_html=True)
        if st.session_state.all_errors:
            for err in st.session_state.all_errors:
                st.markdown(
                    f"<div class='error-banner'>⛔ {err}</div>",
                    unsafe_allow_html=True,
                )
        else:
            st.markdown(
                "<div class='success-banner'>✓ No processing errors detected.</div>",
                unsafe_allow_html=True,
            )

        # Reconciliation
        st.markdown("<div class='section-header'>Reconciliation Summary</div>",
                    unsafe_allow_html=True)
        if not df.empty and "Scenario" in df.columns:
            recon = df.groupby("Scenario")["Amount"].agg(["sum", "count"]).reset_index()
            recon.columns = ["Scenario", "Total Amount", "Row Count"]
            st.dataframe(recon.style.format({"Total Amount": "{:,.2f}",
                                              "Row Count": "{:,}"}),
                         use_container_width=True, hide_index=True)

        # Data preview
        st.markdown("<div class='section-header'>Data Preview (first 100 rows)</div>",
                    unsafe_allow_html=True)
        st.dataframe(df.head(100), use_container_width=True, hide_index=True)


# ══════════════════════════════════════════════════════════════════════════
# PAGE 5 – Dashboard
# ══════════════════════════════════════════════════════════════════════════

elif page == "📈 Dashboard":
    st.markdown("<h2 style='font-family:Space Grotesk;color:#0D1B3E'>Financial Dashboard</h2>",
                unsafe_allow_html=True)

    if not st.session_state.processed or st.session_state.combined.empty:
        st.warning("No data available. Process files first.")
    else:
        df = st.session_state.combined.copy()
        df["Amount"] = pd.to_numeric(df["Amount"], errors="coerce").fillna(0)

        actual_total   = df[df["Scenario"] == "Actual"]["Amount"].sum()
        budget_total   = df[df["Scenario"] == "Budget"]["Amount"].sum()
        forecast_total = df[df["Scenario"] == "Forecast"]["Amount"].sum()
        variance       = actual_total - budget_total
        rows           = len(df)

        # KPI row
        c1, c2, c3, c4, c5 = st.columns(5)
        kpi_data = [
            (c1, "Total Actual",    f"{actual_total:,.0f}",   "blue"),
            (c2, "Total Budget",    f"{budget_total:,.0f}",   "blue"),
            (c3, "Forecast",        f"{forecast_total:,.0f}", "blue"),
            (c4, "Variance (A–B)",  f"{variance:,.0f}",
                "green" if variance >= 0 else "red"),
            (c5, "Rows Processed",  f"{rows:,}",              "blue"),
        ]
        for col, label, val, cls in kpi_data:
            with col:
                st.markdown(
                    f"""<div class='kpi-card {cls}'>
                        <div class='kpi-label'>{label}</div>
                        <div class='kpi-value'>{val}</div>
                    </div>""",
                    unsafe_allow_html=True,
                )

        st.markdown("")

        # Charts row 1
        chart_col1, chart_col2 = st.columns(2)

        with chart_col1:
            st.markdown("#### Actual vs Budget by Entity")
            if "Entity" in df.columns:
                ent_df = df[df["Scenario"].isin(["Actual", "Budget"])].groupby(
                    ["Entity", "Scenario"])["Amount"].sum().reset_index()
                if not ent_df.empty:
                    fig = px.bar(ent_df, x="Entity", y="Amount", color="Scenario",
                                 barmode="group",
                                 color_discrete_map={"Actual": "#1B3A6B", "Budget": "#3B82F6"},
                                 template="plotly_white")
                    fig.update_layout(height=320, margin=dict(t=20, b=40),
                                      legend=dict(orientation="h", y=-0.2))
                    st.plotly_chart(fig, use_container_width=True)

        with chart_col2:
            st.markdown("#### Amount by Scenario")
            scenario_df = df.groupby("Scenario")["Amount"].sum().reset_index()
            if not scenario_df.empty:
                fig2 = px.pie(scenario_df, names="Scenario", values="Amount",
                              color_discrete_sequence=["#1B3A6B", "#3B82F6", "#60A5FA", "#93C5FD"],
                              template="plotly_white")
                fig2.update_layout(height=320, margin=dict(t=20))
                st.plotly_chart(fig2, use_container_width=True)

        # Charts row 2
        chart_col3, chart_col4 = st.columns(2)

        with chart_col3:
            st.markdown("#### Monthly Trend")
            month_order = ["Jan","Feb","Mar","Apr","May","Jun",
                           "Jul","Aug","Sep","Oct","Nov","Dec"]
            if "Month" in df.columns:
                month_df = df[df["Scenario"].isin(["Actual", "Budget"])].groupby(
                    ["Month", "Scenario"])["Amount"].sum().reset_index()
                month_df["Month"] = pd.Categorical(month_df["Month"],
                                                    categories=month_order, ordered=True)
                month_df = month_df.sort_values("Month")
                if not month_df.empty:
                    fig3 = px.line(month_df, x="Month", y="Amount", color="Scenario",
                                   markers=True,
                                   color_discrete_map={"Actual": "#1B3A6B", "Budget": "#3B82F6"},
                                   template="plotly_white")
                    fig3.update_layout(height=320, margin=dict(t=20, b=40))
                    st.plotly_chart(fig3, use_container_width=True)

        with chart_col4:
            st.markdown("#### Top Accounts by Amount")
            if "Account" in df.columns:
                acct_df = df[df["Scenario"] == "Actual"].groupby("Account")["Amount"].sum()
                acct_df = acct_df.abs().nlargest(10).reset_index()
                acct_df.columns = ["Account", "Amount"]
                if not acct_df.empty:
                    fig4 = px.bar(acct_df, x="Amount", y="Account", orientation="h",
                                  color_discrete_sequence=["#1B3A6B"],
                                  template="plotly_white")
                    fig4.update_layout(height=320, margin=dict(t=20, l=120))
                    st.plotly_chart(fig4, use_container_width=True)

        # Variance table
        st.markdown("<div class='section-header'>Variance Analysis</div>",
                    unsafe_allow_html=True)
        if "Department" in df.columns:
            act = df[df["Scenario"] == "Actual"].groupby("Department")["Amount"].sum()
            bud = df[df["Scenario"] == "Budget"].groupby("Department")["Amount"].sum()
            var_df = pd.DataFrame({"Actual": act, "Budget": bud}).fillna(0)
            var_df["Variance"] = var_df["Actual"] - var_df["Budget"]
            var_df["Var %"] = (var_df["Variance"] / var_df["Budget"].replace(0, np.nan) * 100).round(1)
            var_df = var_df.reset_index()

            def color_variance(val):
                return f"color: {'green' if val >= 0 else 'red'}"

            st.dataframe(
                var_df.style.map(color_variance, subset=["Variance", "Var %"]) #var_df.style.applymap(color_variance, subset=["Variance", "Var %"])
                            .format({"Actual": "{:,.0f}", "Budget": "{:,.0f}",
                                     "Variance": "{:,.0f}", "Var %": "{:.1f}%"}),
                use_container_width=True, hide_index=True,
            )


# ══════════════════════════════════════════════════════════════════════════
# PAGE 6 – Revenue Analysis
# ══════════════════════════════════════════════════════════════════════════

elif page == "💰 Revenue Analysis":
    st.markdown("<h2 style='font-family:Space Grotesk;color:#0D1B3E'>Revenue Analysis</h2>",
                unsafe_allow_html=True)

    if not st.session_state.processed or st.session_state.combined.empty:
        st.warning("No data available. Process files first.")
    else:
        df = st.session_state.combined.copy()
        df["Amount"] = pd.to_numeric(df["Amount"], errors="coerce").fillna(0)

        acct_cls  = classify_accounts(df)
        rev_accts = [a for a, c in acct_cls.items() if c == "Revenue"]

        cls_df = classification_summary(df)
        rev_accts  = [a for a, c in acct_cls.items() if c == "Revenue"]
        cogs_count = sum(1 for c in acct_cls.values() if c == "COGS")
        other_count = sum(1 for c in acct_cls.values() if c == "Other")

        col_r, col_c, col_o = st.columns(3)
        col_r.metric("Revenue Accounts",  len(rev_accts))
        col_c.metric("COGS Accounts",     cogs_count)
        col_o.metric("Other / Excluded",  other_count)

        if not rev_accts:
            st.markdown(
                "<div class='warn-banner'>No revenue accounts detected. "
                "Review the classification table below and check account names.</div>",
                unsafe_allow_html=True,
            )
        else:
            st.markdown(
                f"<div class='success-banner'>Revenue accounts identified: "
                f"{', '.join(str(a) for a in rev_accts[:6])}"
                f"{'...' if len(rev_accts) > 6 else ''}</div>",
                unsafe_allow_html=True,
            )

        with st.expander("🔍 Account Classification Detail — verify what is included"):
            if not cls_df.empty:
                rev_cls  = cls_df[cls_df["Classification"] == "Revenue"]
                cogs_cls = cls_df[cls_df["Classification"] == "COGS"]
                oth_cls  = cls_df[cls_df["Classification"] == "Other"]

                st.markdown("**Revenue accounts (included in analysis):**")
                if not rev_cls.empty:
                    st.dataframe(rev_cls[["Account","Description","Signal"]],
                                 use_container_width=True, hide_index=True)
                else:
                    st.info("None detected.")

                st.markdown("**COGS accounts:**")
                if not cogs_cls.empty:
                    st.dataframe(cogs_cls[["Account","Description","Signal"]],
                                 use_container_width=True, hide_index=True)

                st.markdown("**Excluded / Other accounts:**")
                if not oth_cls.empty:
                    st.dataframe(oth_cls[["Account","Description","Signal"]],
                                 use_container_width=True, hide_index=True)

                st.caption(
                    "Classification uses: exclusion phrases → GL code range → "
                    "exact keyword match → fuzzy match. "
                    "If an account is misclassified, use the Column Mapping page "
                    "to rename the Account or add it to the account map."
                )

        rev_df = df[df["Account"].isin(rev_accts)].copy() if rev_accts else df.copy()

        # KPI row
        act = rev_df[rev_df["Scenario"] == "Actual"]["Amount"].sum()
        bud = rev_df[rev_df["Scenario"] == "Budget"]["Amount"].sum()
        fct = rev_df[rev_df["Scenario"] == "Forecast"]["Amount"].sum()
        var = act - bud
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Total Actual Revenue",  f"{act:,.0f}")
        c2.metric("Total Budget Revenue",  f"{bud:,.0f}")
        c3.metric("Forecast Revenue",      f"{fct:,.0f}")
        c4.metric("Variance (A-B)",        f"{var:,.0f}",
                  delta=f"{var/bud*100:.1f}%" if bud != 0 else "N/A")

        st.markdown("<div class='section-header'>Monthly Revenue</div>",
                    unsafe_allow_html=True)
        mo_tbl = monthly_revenue(rev_df)
        if not mo_tbl.empty:
            tab1, tab2 = st.tabs(["Chart", "Table"])
            with tab1:
                sc_cols = [c for c in mo_tbl.columns
                           if c in ("Actual","Budget","Forecast")]
                if sc_cols:
                    fig = px.bar(
                        mo_tbl.melt(id_vars="Month", value_vars=sc_cols,
                                    var_name="Scenario", value_name="Amount"),
                        x="Month", y="Amount", color="Scenario", barmode="group",
                        color_discrete_map={"Actual":"#1B3A6B","Budget":"#3B82F6",
                                            "Forecast":"#60A5FA"},
                        template="plotly_white",
                    )
                    fig.update_layout(height=350, margin=dict(t=20, b=40))
                    st.plotly_chart(fig, use_container_width=True)
                if "MoM %" in mo_tbl.columns:
                    fig_mom = px.line(mo_tbl, x="Month", y="MoM %", markers=True,
                                      color_discrete_sequence=["#10B981"],
                                      template="plotly_white",
                                      title="Month-over-Month Growth %")
                    fig_mom.update_layout(height=250, margin=dict(t=30, b=20))
                    st.plotly_chart(fig_mom, use_container_width=True)
            with tab2:
                st.dataframe(mo_tbl, use_container_width=True, hide_index=True)

        st.markdown("<div class='section-header'>Year-over-Year Revenue</div>",
                    unsafe_allow_html=True)
        yr_tbl = yearly_revenue(rev_df)
        if not yr_tbl.empty:
            col_a, col_b = st.columns(2)
            with col_a:
                sc_yr = [c for c in yr_tbl.columns if c in ("Actual","Budget","Forecast")]
                if sc_yr:
                    fig_yr = px.bar(
                        yr_tbl.melt(id_vars="Year", value_vars=sc_yr,
                                    var_name="Scenario", value_name="Amount"),
                        x="Year", y="Amount", color="Scenario", barmode="group",
                        color_discrete_map={"Actual":"#1B3A6B","Budget":"#3B82F6"},
                        template="plotly_white", title="Revenue by Year",
                    )
                    fig_yr.update_layout(height=300)
                    st.plotly_chart(fig_yr, use_container_width=True)
            with col_b:
                st.dataframe(yr_tbl, use_container_width=True, hide_index=True)

        st.markdown("<div class='section-header'>Revenue by Entity</div>",
                    unsafe_allow_html=True)
        ent_tbl = entity_revenue(rev_df)
        if not ent_tbl.empty:
            col_c, col_d = st.columns(2)
            with col_c:
                if "Actual" in ent_tbl.columns:
                    fig_ent = px.pie(ent_tbl, names="Entity", values="Actual",
                                     color_discrete_sequence=px.colors.sequential.Blues_r,
                                     template="plotly_white",
                                     title="Revenue Contribution by Entity")
                    fig_ent.update_layout(height=320)
                    st.plotly_chart(fig_ent, use_container_width=True)
            with col_d:
                st.dataframe(ent_tbl, use_container_width=True, hide_index=True)

        st.markdown("<div class='section-header'>YTD Revenue</div>",
                    unsafe_allow_html=True)
        ytd_tbl = ytd_revenue(rev_df)
        if not ytd_tbl.empty:
            ytd_cols = [c for c in ytd_tbl.columns if c != "Month"]
            fig_ytd = px.line(
                ytd_tbl.melt(id_vars="Month", value_vars=ytd_cols,
                              var_name="Scenario", value_name="YTD Amount"),
                x="Month", y="YTD Amount", color="Scenario", markers=True,
                color_discrete_map={"YTD Actual":"#1B3A6B","YTD Budget":"#3B82F6",
                                    "YTD Forecast":"#60A5FA"},
                template="plotly_white", title="Year-to-Date Revenue Progress",
            )
            fig_ytd.update_layout(height=320)
            st.plotly_chart(fig_ytd, use_container_width=True)


# ══════════════════════════════════════════════════════════════════════════
# PAGE 7 – Forecasting
# ══════════════════════════════════════════════════════════════════════════

elif page == "🔮 Forecasting":
    st.markdown("<h2 style='font-family:Space Grotesk;color:#0D1B3E'>Revenue Forecasting</h2>",
                unsafe_allow_html=True)

    if not st.session_state.processed or st.session_state.combined.empty:
        st.warning("No data available. Process files first.")
    else:
        df = st.session_state.combined.copy()
        df["Amount"] = pd.to_numeric(df["Amount"], errors="coerce").fillna(0)

        acct_cls  = classify_accounts(df)
        rev_accts = [a for a, c in acct_cls.items() if c == "Revenue"]

        if not _HW_OK:
            st.markdown(
                "<div class='warn-banner'>statsmodels not installed — "
                "Holt-Winters unavailable. Run: <code>pip install statsmodels</code></div>",
                unsafe_allow_html=True,
            )

        method = st.radio(
            "Select forecasting method to highlight:",
            ["3-Month Moving Average", "6-Month Moving Average",
             "Holt-Winters (Triple ES)", "Linear Regression", "All Methods"],
            horizontal=True,
        )

        fct_df = build_forecast_table(df, rev_accts)
        if fct_df.empty:
            st.warning("Insufficient Actual data for forecasting (need at least 3 months).")
        else:
            col_map = {
                "3-Month Moving Average": "3MA Forecast",
                "6-Month Moving Average": "6MA Forecast",
                "Holt-Winters (Triple ES)": "HW Forecast",
                "Linear Regression": "Regression",
            }
            colors = {
                "Historical":   "#1B3A6B",
                "3MA Forecast": "#F59E0B",
                "6MA Forecast": "#10B981",
                "HW Forecast":  "#8B5CF6",
                "Regression":   "#EF4444",
            }

            if method == "All Methods":
                show_cols = list(col_map.values())
            else:
                show_cols = [col_map[method]]

            plot_cols = ["Historical"] + [c for c in show_cols if c in fct_df.columns]
            fig_fc = go.Figure()
            for col in plot_cols:
                if col not in fct_df.columns:
                    continue
                sub = fct_df[["Period", col]].dropna(subset=[col])
                dash = "solid" if col == "Historical" else "dash"
                fig_fc.add_trace(go.Scatter(
                    x=sub["Period"], y=sub[col], mode="lines+markers",
                    name=col, line=dict(color=colors.get(col, "#6B7280"),
                                        dash=dash, width=2),
                    marker=dict(size=5),
                ))
            fig_fc.update_layout(
                title="Revenue Forecast: Historical + Projected",
                xaxis_title="Period", yaxis_title="Amount",
                height=420, template="plotly_white",
                legend=dict(orientation="h", y=-0.2),
            )
            st.plotly_chart(fig_fc, use_container_width=True)

            # Show table
            with st.expander("View forecast data table"):
                st.dataframe(fct_df, use_container_width=True, hide_index=True)

            # Next 12 months projection
            st.markdown("<div class='section-header'>12-Month Revenue Projection</div>",
                        unsafe_allow_html=True)
            hist_n = fct_df["Historical"].notna().sum()
            future = fct_df.iloc[hist_n:][["Period"] + show_cols].copy()
            if not future.empty:
                st.dataframe(future.style.format({c: "{:,.2f}" for c in show_cols
                                                   if c in future.columns}),
                             use_container_width=True, hide_index=True)


# ══════════════════════════════════════════════════════════════════════════
# PAGE 8 – Gross Margin
# ══════════════════════════════════════════════════════════════════════════

elif page == "📉 Gross Margin":
    st.markdown("<h2 style='font-family:Space Grotesk;color:#0D1B3E'>Gross Margin Analysis</h2>",
                unsafe_allow_html=True)

    if not st.session_state.processed or st.session_state.combined.empty:
        st.warning("No data available. Process files first.")
    else:
        df = st.session_state.combined.copy()
        df["Amount"] = pd.to_numeric(df["Amount"], errors="coerce").fillna(0)

        acct_cls   = classify_accounts(df)
        rev_accts  = [a for a, c in acct_cls.items() if c == "Revenue"]
        cogs_accts = [a for a, c in acct_cls.items() if c == "COGS"]

        col_r, col_c = st.columns(2)
        col_r.markdown(
            f"**Revenue accounts ({len(rev_accts)}):** "
            + (", ".join(str(a) for a in rev_accts[:4])
               + ("..." if len(rev_accts) > 4 else "") if rev_accts
               else "_none detected — check account names_")
        )
        col_c.markdown(
            f"**COGS accounts ({len(cogs_accts)}):** "
            + (", ".join(str(a) for a in cogs_accts[:4])
               + ("..." if len(cogs_accts) > 4 else "") if cogs_accts
               else "_none detected_")
        )
        if not rev_accts and not cogs_accts:
            st.markdown(
                "<div class='warn-banner'>Neither Revenue nor COGS accounts detected. "
                "Check the Revenue Analysis page for the full classification table.</div>",
                unsafe_allow_html=True,
            )

        gm_df = compute_gross_margin(df, rev_accts, cogs_accts)
        if gm_df.empty:
            st.warning("No Gross Margin data available.")
        else:
            tot_rev  = gm_df["Revenue"].sum()
            tot_cogs = gm_df["COGS"].sum()
            tot_gp   = gm_df["Gross Profit"].sum()
            avg_gm   = (tot_gp / tot_rev * 100) if tot_rev != 0 else 0

            c1, c2, c3, c4 = st.columns(4)
            c1.metric("Total Revenue",   f"{tot_rev:,.0f}")
            c2.metric("Total COGS",      f"{tot_cogs:,.0f}")
            c3.metric("Gross Profit",    f"{tot_gp:,.0f}")
            c4.metric("Avg GM %",        f"{avg_gm:.1f}%")

            gm_df["Period"] = gm_df["Month"] + " " + gm_df["Year"].astype(str)

            st.markdown("<div class='section-header'>Revenue vs COGS vs Gross Profit</div>",
                        unsafe_allow_html=True)
            fig_gm = go.Figure()
            for col, color in [("Revenue","#1B3A6B"),("COGS","#EF4444"),("Gross Profit","#10B981")]:
                fig_gm.add_trace(go.Bar(x=gm_df["Period"], y=gm_df[col],
                                        name=col, marker_color=color))
            fig_gm.update_layout(barmode="group", height=360, template="plotly_white",
                                  xaxis_title="Period", yaxis_title="Amount",
                                  legend=dict(orientation="h", y=-0.25))
            st.plotly_chart(fig_gm, use_container_width=True)

            st.markdown("<div class='section-header'>GM % Trend</div>",
                        unsafe_allow_html=True)
            fig_gmp = px.line(gm_df, x="Period", y="GM %", markers=True,
                               color_discrete_sequence=["#8B5CF6"],
                               template="plotly_white", title="Gross Margin % Over Time")
            fig_gmp.update_layout(height=280, yaxis_title="GM %")
            st.plotly_chart(fig_gmp, use_container_width=True)

            with st.expander("View Gross Margin Table"):
                st.dataframe(gm_df.drop(columns=["Period"], errors="ignore"),
                             use_container_width=True, hide_index=True)


# ══════════════════════════════════════════════════════════════════════════
# PAGE 9 – BI Insurance
# ══════════════════════════════════════════════════════════════════════════

elif page == "🛡️ BI Insurance":
    st.markdown(
        "<h2 style='font-family:Space Grotesk;color:#0D1B3E'>"
        "Business Interruption Insurance Dashboard</h2>",
        unsafe_allow_html=True,
    )

    if not st.session_state.processed or st.session_state.combined.empty:
        st.warning("No data available. Process files first.")
    else:
        df = st.session_state.combined.copy()
        df["Amount"] = pd.to_numeric(df["Amount"], errors="coerce").fillna(0)

        if "Budget" not in df["Scenario"].values:
            st.error("Budget scenario required for BI analysis. "
                     "Upload a file with Budget data.")
        else:
            acct_cls  = classify_accounts(df)
            rev_accts = [a for a, c in acct_cls.items() if c == "Revenue"]

            loss_df = compute_bi_metrics(df, rev_accts)
            kpis    = compute_bi_kpis(loss_df)

            if not kpis:
                st.warning("Insufficient data for BI analysis.")
            else:
                # KPI cards
                c1, c2, c3 = st.columns(3)
                c4, c5, c6 = st.columns(3)
                c1.metric("Total Revenue Loss",  f"{kpis['Total Revenue Loss']:,.0f}")
                c2.metric("Max Monthly Loss",    f"{kpis['Max Monthly Loss']:,.0f}")
                c3.metric("Avg Recovery Rate",   f"{kpis['Avg Recovery Rate']*100:.1f}%")
                c4.metric("Periods at Risk",     str(kpis["Periods at Risk"]))
                c5.metric("Overall Loss Rate",   f"{kpis['Overall Loss Rate %']:.1f}%")
                risk = kpis["Risk Score (0-100)"]
                risk_color = "🟢" if risk < 30 else "🟡" if risk < 60 else "🔴"
                c6.metric("Risk Score (0–100)",  f"{risk_color} {risk:.1f}")

                loss_df["Period"] = loss_df["Month"] + " " + loss_df["Year"]

                st.markdown(
                    "<div class='section-header'>Actual vs Budget Revenue (BI View)</div>",
                    unsafe_allow_html=True,
                )
                fig_bi = go.Figure()
                fig_bi.add_trace(go.Bar(x=loss_df["Period"],
                                         y=loss_df["Budget Revenue"],
                                         name="Budget", marker_color="#3B82F6"))
                fig_bi.add_trace(go.Bar(x=loss_df["Period"],
                                         y=loss_df["Actual Revenue"],
                                         name="Actual", marker_color="#1B3A6B"))
                fig_bi.update_layout(barmode="group", height=340, template="plotly_white",
                                      legend=dict(orientation="h", y=-0.25))
                st.plotly_chart(fig_bi, use_container_width=True)

                st.markdown(
                    "<div class='section-header'>Monthly Revenue Loss (BI Claim Proxy)</div>",
                    unsafe_allow_html=True,
                )
                fig_loss = px.bar(loss_df, x="Period", y="Revenue Loss",
                                   color_discrete_sequence=["#EF4444"],
                                   template="plotly_white",
                                   title="Revenue Loss by Period")
                fig_loss.update_layout(height=300, xaxis_title="Period",
                                        yaxis_title="Loss Amount")
                st.plotly_chart(fig_loss, use_container_width=True)

                st.markdown(
                    "<div class='section-header'>Recovery Rate Trend</div>",
                    unsafe_allow_html=True,
                )
                fig_rec = px.line(loss_df, x="Period", y="Recovery Rate",
                                   markers=True, color_discrete_sequence=["#10B981"],
                                   template="plotly_white")
                fig_rec.add_hline(y=1.0, line_dash="dash", line_color="#6B7280",
                                   annotation_text="100% recovery")
                fig_rec.update_layout(height=280, yaxis_tickformat=".0%")
                st.plotly_chart(fig_rec, use_container_width=True)

                st.markdown(
                    "<div class='section-header'>Seasonal Risk Analysis</div>",
                    unsafe_allow_html=True,
                )
                seas_df = seasonal_analysis(loss_df)
                if not seas_df.empty:
                    col_sea1, col_sea2 = st.columns(2)
                    with col_sea1:
                        fig_seas = px.bar(seas_df, x="Month", y="Avg Loss",
                                           color="Avg Loss",
                                           color_continuous_scale="Reds",
                                           template="plotly_white",
                                           title="Average Revenue Loss by Month (Seasonal)")
                        fig_seas.update_layout(height=300)
                        st.plotly_chart(fig_seas, use_container_width=True)
                    with col_sea2:
                        st.dataframe(seas_df, use_container_width=True, hide_index=True)

                with st.expander("View Full Loss Table"):
                    st.dataframe(loss_df.drop(columns=["Period"], errors="ignore"),
                                 use_container_width=True, hide_index=True)


# ══════════════════════════════════════════════════════════════════════════
# PAGE 10 – Export
# ══════════════════════════════════════════════════════════════════════════

elif page == "⬇️ Export":
    st.markdown("<h2 style='font-family:Space Grotesk;color:#0D1B3E'>Export Standardized Output</h2>",
                unsafe_allow_html=True)

    if not st.session_state.processed:
        st.warning("No data to export. Process files first.")
    else:
        df = st.session_state.combined
        errors = st.session_state.all_errors

        # Summary before export
        col1, col2, col3 = st.columns(3)
        with col1:
            st.metric("Total Rows", f"{len(df):,}")
        with col2:
            st.metric("Scenarios", len(df["Scenario"].unique()) if not df.empty else 0)
        with col3:
            st.metric("Errors", len(errors))

        st.markdown("<div class='section-header'>Output File Contents</div>",
                    unsafe_allow_html=True)

        sheets_info = [
            ("📋 Clean Data",            "All standardized rows in the final schema",
             "Entity | Dept | Account | Month | Year | Scenario | Amount | Currency"),
            ("📊 Summary Dashboard",     "KPI overview with entity-wise breakdown",
             "Totals, Actual vs Budget, Variance"),
            ("💰 Revenue Analysis",      "Monthly/YoY/YTD/MoM revenue with charts",
             "Actual vs Budget, MoM%, YoY%, Entity contribution"),
            ("🔮 Forecasting",           "12-month revenue forecast (4 methods)",
             "3MA, 6MA, Holt-Winters, Linear Regression + accuracy metrics"),
            ("📉 Gross Margin",          "Revenue vs COGS, GM%, trend analysis",
             "Monthly GM table, combo chart, heatmap, entity breakdown"),
            ("🛡️ BI Insurance",         "Business interruption KPIs and risk analysis",
             "Revenue loss, recovery rate, seasonal impact, risk score"),
            ("📈 Charts",               "Overview charts from standardized data",
             "Entity bar, Monthly trend, Scenario pie, Top Accounts bar"),
            ("⚠️ Error Log",            "All processing warnings and errors",
             "Sheet-level and row-level issues"),
            ("🔍 Unmapped Items",        "Rows with missing account or department",
             "Rows needing manual review"),
        ]
        for icon_title, desc, contents in sheets_info:
            col_a, col_b = st.columns([3, 4])
            col_a.markdown(f"**{icon_title}**")
            col_b.markdown(f"{desc} – *{contents}*")

        st.markdown("")

        # Regenerate with latest mappings
        if st.button("🔄 Regenerate Output (apply latest mappings)", use_container_width=True):
            extra_mappings = {}
            if st.session_state.account_map:
                extra_mappings["account_map"] = st.session_state.account_map
            if st.session_state.dept_map:
                extra_mappings["dept_map"] = st.session_state.dept_map

            # Apply account map to combined
            if extra_mappings.get("account_map") and not df.empty:
                df["Account"] = df["Account"].map(extra_mappings["account_map"]).fillna(df["Account"])
                st.session_state.combined = df

            st.session_state.output_bytes = generate_output_excel(df, errors)
            st.success("Output regenerated!")

        if st.session_state.output_bytes:
            st.download_button(
                label="⬇️ Download Standardized Excel",
                data=st.session_state.output_bytes,
                file_name="fpa_standardized_output.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                type="primary",
            )

        # Also offer CSV
        if not df.empty:
            csv_bytes = df.to_csv(index=False).encode()
            st.download_button(
                label="⬇️ Download as CSV (Power BI ready)",
                data=csv_bytes,
                file_name="fpa_standardized_output.csv",
                mime="text/csv",
                use_container_width=True,
            )

        # Data preview
        st.markdown("<div class='section-header'>Final Data Preview</div>",
                    unsafe_allow_html=True)
        if not df.empty:
            st.dataframe(df.head(200), use_container_width=True, hide_index=True)
        else:
            st.info("No data available.")
