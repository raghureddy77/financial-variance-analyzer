"""app.py — Streamlit entry point for the Financial Variance Analyzer."""
import os
import io
import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from dotenv import load_dotenv

from variance_engine import (
    load_and_validate, compute_summary, status_color,
    get_filter_options, apply_filters
)
from ai_commentary import generate_commentary
from report_exporter import export_pptx, export_pdf

load_dotenv()

st.set_page_config(
    page_title="Financial Variance Analyzer",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown("""
<style>
  [data-testid="stMetricValue"] { font-size: 1.8rem !important; font-weight: 700; }
  .section-title {
    font-size: 1.15rem; font-weight: 700; color: #7eb3ff;
    border-bottom: 2px solid #3a4a7a; padding-bottom: 4px; margin-top: 1rem;
  }
  .stat-box {
    background: #1e2a4a; border: 1px solid #3a4a7a; border-radius: 8px;
    padding: 8px 16px; display: inline-block; margin-right: 10px;
    margin-bottom: 8px; font-size: 0.9rem; color: #ccd6f6;
  }
  .stat-box b { color: #7eb3ff; }
</style>
""", unsafe_allow_html=True)


# ── sidebar ───────────────────────────────────────────────────────────────────
with st.sidebar:
    st.image("https://img.icons8.com/fluency/96/combo-chart.png", width=60)
    st.title("Variance Analyzer")

    uploaded = st.file_uploader(
        "Upload Excel File", type=["xlsx"],
        help="Required columns: Category, Sub-Category, Budget ($), Actuals ($)",
    )

    st.divider()
    st.markdown("**Sample files**")
    for fname, label in [
        ("sample_data/budget_vs_actuals.xlsx", "⬇ Small sample (18 rows)"),
        ("sample_data/dataset_10k.xlsx",       "⬇ Large dataset (21k rows)"),
        ("sample_data/clean_dataset.xlsx",     "⬇ Clean dataset"),
        ("sample_data/messy_dataset.xlsx",     "⬇ Messy dataset (will error)"),
    ]:
        try:
            with open(fname, "rb") as f:
                st.download_button(label, data=f, file_name=fname.split("/")[-1],
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        except FileNotFoundError:
            pass

    st.divider()
    api_key_input = st.text_input("Anthropic API Key (optional)", type="password",
                                   placeholder="sk-ant-...")
    if api_key_input:
        os.environ["ANTHROPIC_API_KEY"] = api_key_input


# ── main ──────────────────────────────────────────────────────────────────────
st.title("📊 Financial Variance Analyzer")
st.caption("Budget vs Actuals · AI Commentary · PowerPoint & PDF Export")

if uploaded is None:
    st.info("👈 Upload a file in the sidebar, or download one of the sample files to try it out.")
    c1, c2, c3 = st.columns(3)
    c1.markdown("#### 📁 Upload Excel\nDrop your budget vs actuals spreadsheet.")
    c2.markdown("#### 🤖 AI Commentary\nClaude writes CFO-ready variance narrative.")
    c3.markdown("#### 📤 Export Reports\nOne-click PowerPoint or PDF for stakeholders.")
    st.stop()

# ── load ──────────────────────────────────────────────────────────────────────
try:
    with st.spinner("Loading file…"):
        df_full = load_and_validate(uploaded)
except ValueError as e:
    st.error(f"**File error:** {e}")
    st.stop()

# ── filters (only shown when extra cols exist) ────────────────────────────────
filter_opts = get_filter_options(df_full)
active_filters = {}

if filter_opts:
    st.markdown('<p class="section-title">🔍 Filters</p>', unsafe_allow_html=True)
    fcols = st.columns(len(filter_opts))
    for i, (col, options) in enumerate(filter_opts.items()):
        with fcols[i]:
            selected = st.multiselect(f"{col}", options, default=options,
                                      key=f"filter_{col}")
            active_filters[col] = selected

df = apply_filters(df_full, active_filters) if active_filters else df_full

if df.empty:
    st.warning("No data matches the selected filters. Please adjust your selection.")
    st.stop()

# ── data stats banner ─────────────────────────────────────────────────────────
total_rows   = len(df)
n_cats       = df["Category"].nunique()
n_subcats    = df["Sub-Category"].nunique()
extra_info   = ""
if "Department" in df.columns:
    extra_info += f"&nbsp;&nbsp;|&nbsp;&nbsp;<b>{df['Department'].nunique()}</b> Departments"
if "Year" in df.columns:
    yr_range = f"{df['Year'].min()}–{df['Year'].max()}" if df['Year'].min() != df['Year'].max() else str(df['Year'].min())
    extra_info += f"&nbsp;&nbsp;|&nbsp;&nbsp;<b>{yr_range}</b>"

st.markdown(
    f'<div class="stat-box">📄 <b>{total_rows:,}</b> rows</div>'
    f'<div class="stat-box">🗂 <b>{n_cats}</b> Categories</div>'
    f'<div class="stat-box">📌 <b>{n_subcats}</b> Sub-Categories</div>'
    + (f'<div class="stat-box">{extra_info[20:]}</div>' if extra_info else ""),
    unsafe_allow_html=True,
)

summary = compute_summary(df)

# ── KPI row ───────────────────────────────────────────────────────────────────
st.markdown('<p class="section-title">Performance Overview</p>', unsafe_allow_html=True)
k1, k2, k3, k4 = st.columns(4)
k1.metric("Total Budget",  f"${summary.total_budget:,.0f}")
k2.metric("Total Actuals", f"${summary.total_actuals:,.0f}")
k3.metric("Variance ($)",  f"${summary.total_variance:+,.0f}", delta=f"{summary.variance_pct:+.1%}")
k4.metric("Variance (%)",  f"{summary.variance_pct:+.1%}")

st.divider()

# ── shared chart theme ────────────────────────────────────────────────────────
CHART_BG   = "#1a1a2e"      # deep navy — matches Streamlit dark
GRID_COLOR = "#2e2e4a"
TICK_COLOR = "#ccccdd"
LABEL_COLOR= "#ffffff"
BAR_BUDGET  = "#4e7ec7"     # bright blue — visible on dark
BAR_ACTUAL  = "#f4a742"     # amber — high contrast vs blue
BAR_GREEN   = "#3ddc84"     # bright green for positive variance
BAR_RED     = "#ff5c5c"     # bright red for negative variance
LINE_BUDGET = "#4e7ec7"
LINE_ACTUAL = "#f4a742"

def _base_layout(height=380, extra=None):
    layout = dict(
        height=height,
        plot_bgcolor=CHART_BG,
        paper_bgcolor=CHART_BG,
        font=dict(color=LABEL_COLOR, size=12),
        margin=dict(l=10, r=60, t=30, b=10),
        xaxis=dict(gridcolor=GRID_COLOR, color=TICK_COLOR, zerolinecolor="#555566"),
        yaxis=dict(gridcolor=GRID_COLOR, color=TICK_COLOR),
        legend=dict(
            orientation="h", yanchor="bottom", y=1.02, x=0,
            font=dict(color=LABEL_COLOR, size=12),
            bgcolor="rgba(0,0,0,0)",
        ),
    )
    if extra:
        layout.update(extra)
    return layout

# ── charts ────────────────────────────────────────────────────────────────────
col_left, col_right = st.columns([1.4, 1])

with col_left:
    st.markdown('<p class="section-title">Variance % by Category</p>', unsafe_allow_html=True)
    cat_chart = pd.DataFrame([
        {"Category": cat,
         "Variance (%)": v["variance_pct"],
         "Variance ($)": v["variance"],
         "Color": BAR_GREEN if v["variance_pct"] >= 0 else BAR_RED}
        for cat, v in summary.category_stats.items()
    ])
    cat_chart = cat_chart.sort_values("Variance (%)")

    fig = go.Figure()
    fig.add_trace(go.Bar(
        x=cat_chart["Variance (%)"],
        y=cat_chart["Category"],
        orientation="h",
        marker_color=cat_chart["Color"].tolist(),
        marker_line_width=0,
        text=[f"<b>{v:+.1%}</b>" for v in cat_chart["Variance (%)"]],
        textposition="outside",
        textfont=dict(color=LABEL_COLOR, size=13),
        hovertemplate="<b>%{y}</b><br>Variance: %{x:.1%}<extra></extra>",
    ))
    fig.update_layout(**_base_layout(380, {
        "xaxis": dict(tickformat=".0%", gridcolor=GRID_COLOR,
                      color=TICK_COLOR, zerolinecolor="#888899", zerolinewidth=2),
        "yaxis": dict(gridcolor=GRID_COLOR, color=TICK_COLOR, tickfont=dict(size=13)),
        "showlegend": False,
    }))
    st.plotly_chart(fig, use_container_width=True)

with col_right:
    st.markdown('<p class="section-title">Budget vs Actuals by Category</p>', unsafe_allow_html=True)
    cat_df = pd.DataFrame([
        {"Category": cat, "Budget": v["budget"], "Actuals": v["actuals"]}
        for cat, v in summary.category_stats.items()
    ])
    fig2 = go.Figure()
    fig2.add_trace(go.Bar(
        name="Budget", x=cat_df["Category"], y=cat_df["Budget"],
        marker_color=BAR_BUDGET, marker_line_width=0,
        text=[f"${v/1e6:.1f}M" for v in cat_df["Budget"]],
        textposition="outside",
        textfont=dict(color=BAR_BUDGET, size=11),
        hovertemplate="<b>%{x}</b><br>Budget: $%{y:,.0f}<extra></extra>",
    ))
    fig2.add_trace(go.Bar(
        name="Actuals", x=cat_df["Category"], y=cat_df["Actuals"],
        marker_color=BAR_ACTUAL, marker_line_width=0,
        text=[f"${v/1e6:.1f}M" for v in cat_df["Actuals"]],
        textposition="outside",
        textfont=dict(color=BAR_ACTUAL, size=11),
        hovertemplate="<b>%{x}</b><br>Actuals: $%{y:,.0f}<extra></extra>",
    ))
    fig2.update_layout(**_base_layout(380, {
        "barmode": "group",
        "yaxis": dict(tickformat="$,.0f", gridcolor=GRID_COLOR, color=TICK_COLOR),
        "xaxis": dict(gridcolor=GRID_COLOR, color=TICK_COLOR, tickfont=dict(size=11)),
    }))
    st.plotly_chart(fig2, use_container_width=True)

# ── monthly trend (only if Month col exists) ──────────────────────────────────
if "Month" in df.columns:
    st.markdown('<p class="section-title">Monthly Variance Trend</p>', unsafe_allow_html=True)
    month_order = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"]
    monthly = df.groupby("Month").agg(
        Budget=("Budget ($)", "sum"), Actuals=("Actuals ($)", "sum")
    ).reset_index()
    monthly["Month"] = pd.Categorical(monthly["Month"], categories=month_order, ordered=True)
    monthly = monthly.sort_values("Month")
    monthly["Variance (%)"] = (monthly["Actuals"] - monthly["Budget"]) / monthly["Budget"]
    monthly["var_color"] = monthly["Variance (%)"].apply(
        lambda x: BAR_GREEN if x >= 0 else BAR_RED
    )

    fig3 = go.Figure()
    # variance % bars in background
    fig3.add_trace(go.Bar(
        x=monthly["Month"], y=monthly["Variance (%)"],
        name="Variance %", yaxis="y2",
        marker_color=monthly["var_color"].tolist(),
        marker_line_width=0, opacity=0.35,
        hovertemplate="<b>%{x}</b><br>Variance: %{y:.1%}<extra></extra>",
    ))
    # budget line
    fig3.add_trace(go.Scatter(
        x=monthly["Month"], y=monthly["Budget"],
        name="Budget", yaxis="y1",
        line=dict(color=LINE_BUDGET, width=2.5, dash="dot"),
        mode="lines+markers",
        marker=dict(size=7, color=LINE_BUDGET),
        hovertemplate="<b>%{x}</b><br>Budget: $%{y:,.0f}<extra></extra>",
    ))
    # actuals line
    fig3.add_trace(go.Scatter(
        x=monthly["Month"], y=monthly["Actuals"],
        name="Actuals", yaxis="y1",
        line=dict(color=LINE_ACTUAL, width=3),
        mode="lines+markers",
        marker=dict(size=8, color=LINE_ACTUAL, symbol="circle"),
        text=[f"{v:+.1%}" for v in monthly["Variance (%)"]],
        textposition="top center",
        textfont=dict(color=LABEL_COLOR, size=10),
        hovertemplate="<b>%{x}</b><br>Actuals: $%{y:,.0f}<extra></extra>",
    ))
    fig3.update_layout(**_base_layout(320, {
        "yaxis":  dict(tickformat="$,.0f", gridcolor=GRID_COLOR, color=TICK_COLOR, title="Amount"),
        "yaxis2": dict(tickformat=".0%", overlaying="y", side="right",
                       color=TICK_COLOR, showgrid=False, title="Variance %"),
        "xaxis":  dict(gridcolor=GRID_COLOR, color=TICK_COLOR),
        "barmode": "overlay",
    }))
    st.plotly_chart(fig3, use_container_width=True)

st.divider()

# ── top movers ────────────────────────────────────────────────────────────────
st.markdown('<p class="section-title">Top Variance Drivers</p>', unsafe_allow_html=True)
tm1, tm2 = st.columns(2)

with tm1:
    st.markdown("🔴 **Top 10 Adverse**")
    adverse_df = (df[df["Variance (%)"] < 0]
                  .nsmallest(10, "Variance (%)")
                  [["Category","Sub-Category","Variance ($)","Variance (%)"]]
                  .copy())
    adverse_df["Variance (%)"] = adverse_df["Variance (%)"].map("{:+.1%}".format)
    adverse_df["Variance ($)"] = adverse_df["Variance ($)"].map("${:+,.0f}".format)
    st.dataframe(adverse_df, use_container_width=True, hide_index=True)

with tm2:
    st.markdown("🟢 **Top 10 Favorable**")
    fav_df = (df[df["Variance (%)"] > 0]
              .nlargest(10, "Variance (%)")
              [["Category","Sub-Category","Variance ($)","Variance (%)"]]
              .copy())
    fav_df["Variance (%)"] = fav_df["Variance (%)"].map("{:+.1%}".format)
    fav_df["Variance ($)"] = fav_df["Variance ($)"].map("${:+,.0f}".format)
    st.dataframe(fav_df, use_container_width=True, hide_index=True)

st.divider()

# ── full data table ───────────────────────────────────────────────────────────
st.markdown('<p class="section-title">Detailed Variance Table</p>', unsafe_allow_html=True)

display_cols = [c for c in ["Year","Month","Department","Category","Sub-Category",
                             "Budget ($)","Actuals ($)","Variance ($)","Variance (%)","Status"]
                if c in df.columns]
display_df = df[display_cols].copy()

def _color_row(row):
    c = {"Favorable":"background-color:#e8f5e9",
         "Adverse":"background-color:#ffebee",
         "On Track":"background-color:#e3f2fd"}.get(row["Status"],"")
    return [c]*len(row)

fmt = {"Budget ($)":"${:,.0f}", "Actuals ($)":"${:,.0f}",
       "Variance ($)":"${:+,.0f}", "Variance (%)":"{:+.1%}"}
styled = display_df.style.apply(_color_row, axis=1).format(fmt)
st.dataframe(styled, use_container_width=True, height=380)

st.divider()

# ── AI commentary ─────────────────────────────────────────────────────────────
st.markdown('<p class="section-title">Executive Commentary</p>', unsafe_allow_html=True)
if "commentary" not in st.session_state:
    st.session_state.commentary = None

if st.button("🤖 Generate AI Commentary", type="primary"):
    with st.spinner("Analyzing variances and writing commentary…"):
        st.session_state.commentary = generate_commentary(summary)

if st.session_state.commentary:
    st.markdown(
        f'<div style="background:#1a2340;padding:1.2rem 1.5rem;border-left:4px solid #7eb3ff;'
        f'border-radius:6px;line-height:1.8;color:#ccd6f6;font-size:0.95rem">'
        f'{st.session_state.commentary}</div>',
        unsafe_allow_html=True,
    )

st.divider()

# ── export ─────────────────────────────────────────────────────────────────────
st.markdown('<p class="section-title">Export Report</p>', unsafe_allow_html=True)
commentary_text = st.session_state.commentary or "Generate AI commentary above for the best results."

e1, e2 = st.columns(2)
with e1:
    if st.button("📊 Export PowerPoint", use_container_width=True):
        with st.spinner("Building PowerPoint…"):
            pptx_bytes = export_pptx(summary, commentary_text)
        st.download_button("⬇ Download .pptx", data=pptx_bytes,
            file_name=f"variance_report_{pd.Timestamp.now().strftime('%Y%m%d')}.pptx",
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            use_container_width=True)
with e2:
    if st.button("📄 Export PDF", use_container_width=True):
        with st.spinner("Building PDF…"):
            pdf_bytes = export_pdf(summary, commentary_text)
        st.download_button("⬇ Download .pdf", data=pdf_bytes,
            file_name=f"variance_report_{pd.Timestamp.now().strftime('%Y%m%d')}.pdf",
            mime="application/pdf", use_container_width=True)
