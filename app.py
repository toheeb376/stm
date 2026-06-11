# =============================================================================
# STM GROUP — WORKFORCE INTELLIGENCE DASHBOARD
# =============================================================================
#
# SETUP INSTRUCTIONS (beginner-friendly):
#
# 1. Install required libraries by opening a terminal and running:
#       pip install streamlit pandas plotly openpyxl numpy
#
# 2. Make sure all three files are in the SAME folder:
#       - STM_Professional_Dataset_500_Rows.xlsx   (your data file)
#       - STM.svg                                   (the official STM logo)
#       - app.py                                    (this script)
#
# 3. Open a terminal, navigate to that folder, then run:
#       streamlit run app.py
#
# 4. The dashboard will open automatically in your browser at:
#       http://localhost:8501
#
# 5. To change brand colours, edit the stm_colors dictionary below.
#
# 6. To add a new KPI:  duplicate any st.metric() block, update the label/value.
#
# 7. To add a new chart: build a Plotly figure and call
#       st.plotly_chart(fig, use_container_width=True)
#
# 8. To add a sidebar filter: use st.sidebar.multiselect() and wire it to
#       a DataFrame .isin() condition in the filtering section below.
#
# =============================================================================

import os
import numpy as np
import pandas as pd
import streamlit as st
import plotly.express as px
import plotly.graph_objects as go

# ── PAGE CONFIG ───────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="STM Group | Workforce Intelligence Dashboard",
    page_icon="",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ── BRAND COLOURS ─────────────────────────────────────────────────────────────
# These are the four official STM brand colours used throughout the dashboard.
C_NAVY   = "rgb(11, 11, 27)"      # Dark navy  — app background
C_WHITE  = "rgb(251, 251, 251)"   # Off-white  — text, card fills
C_ORANGE = "rgb(255, 102, 0)"     # Orange     — accents, KPI values, alerts
C_GREEN  = "rgb(149, 175, 21)"    # Lime green — sidebar, section headers

# Hex equivalents (needed for Plotly colour sequences)
HEX_NAVY   = "#0B0B1B"
HEX_WHITE  = "#FBFBFB"
HEX_ORANGE = "#FF6600"
HEX_GREEN  = "#95AF15"

# ── CUSTOM CSS ────────────────────────────────────────────────────────────────
# Injects STM brand theme into Streamlit's native UI elements.
st.markdown(f"""
<style>
    /* ── App background ── */
    .stApp {{ background-color: {C_NAVY}; }}

    /* ── Sidebar background and text ── */
    section[data-testid="stSidebar"] {{
        background-color: {C_GREEN};
    }}
    section[data-testid="stSidebar"] * {{
        color: {C_WHITE} !important;
    }}
    section[data-testid="stSidebar"] .stMultiSelect [data-baseweb="tag"] {{
        background-color: {C_ORANGE} !important;
        color: {C_WHITE} !important;
    }}

    /* ── KPI metric cards ── */
    div[data-testid="metric-container"] {{
        background-color: {C_NAVY};
        border: 2px solid {C_ORANGE};
        border-radius: 10px;
        padding: 14px 18px;
    }}
    div[data-testid="metric-container"] label {{
        color: {C_WHITE} !important;
        font-weight: 700;
        font-size: 0.82rem;
        letter-spacing: 0.04em;
        text-transform: uppercase;
    }}
    div[data-testid="metric-container"] [data-testid="stMetricValue"] {{
        color: {C_ORANGE} !important;
        font-size: 1.65rem;
        font-weight: 900;
    }}
    div[data-testid="metric-container"] [data-testid="stMetricDelta"] {{
        color: {C_GREEN} !important;
    }}

    /* ── Headings ── */
    h1, h2, h3, h4 {{
        color: {C_WHITE} !important;
        font-weight: 800;
        letter-spacing: -0.02em;
    }}

    /* ── Body text ── */
    p, li, span, div, td, th {{
        color: {C_WHITE};
    }}

    /* ── Filter labels in sidebar ── */
    .stSelectbox label, .stMultiSelect label, .stDateInput label {{
        color: {C_WHITE} !important;
        font-weight: 600;
    }}

    /* ── Horizontal rules ── */
    hr {{ border-color: rgba(251, 251, 251, 0.15); margin: 1.2rem 0; }}

    /* ── DataFrame alternating row colour ── */
    .stDataFrame tbody tr:nth-child(even) {{
        background-color: rgba(255, 102, 0, 0.05);
    }}

    /* ── Expander (Executive Insight) ── */
    details {{
        border: 1px solid {C_ORANGE} !important;
        border-radius: 8px;
        background-color: rgba(255, 102, 0, 0.04);
    }}
    summary {{
        color: {C_WHITE} !important;
        font-weight: 700;
        font-size: 1rem;
        padding: 0.6rem 0;
    }}

    /* ── Streamlit tab bar ── */
    .stTabs [data-baseweb="tab-list"] {{
        background-color: {C_NAVY};
        border-bottom: 2px solid {C_ORANGE};
    }}
    .stTabs [data-baseweb="tab"] {{
        color: {C_WHITE} !important;
        font-weight: 600;
    }}
    .stTabs [aria-selected="true"] {{
        border-bottom: 3px solid {C_ORANGE} !important;
        color: {C_ORANGE} !important;
    }}

    /* ── Scrollbar ── */
    ::-webkit-scrollbar {{ width: 6px; height: 6px; }}
    ::-webkit-scrollbar-track {{ background: {C_NAVY}; }}
    ::-webkit-scrollbar-thumb {{ background: {C_ORANGE}; border-radius: 3px; }}
</style>
""", unsafe_allow_html=True)


# ── DATA LOADING ──────────────────────────────────────────────────────────────
DATA_FILE = "STM_Professional_Dataset_500_Rows.xlsx"
LOGO_FILE = "STM.svg"


@st.cache_data
def load_data(path: str) -> pd.DataFrame:
    """Load and preprocess the STM workforce dataset."""
    df = pd.read_excel(path)

    # Strip whitespace from all string columns
    str_cols = df.select_dtypes(include=["object", "str"]).columns
    for col in str_cols:
        df[col] = df[col].astype(str).str.strip()

    # Parse date column safely
    df["Hire_Date"] = pd.to_datetime(df["Hire_Date"], errors="coerce")

    # Derived fields
    today = pd.Timestamp.today()
    df["Tenure_Years"] = ((today - df["Hire_Date"]).dt.days / 365.25).round(1).clip(lower=0)
    df["Hire_Year"]    = df["Hire_Date"].dt.year.astype("Int64")
    df["Hire_Month"]   = df["Hire_Date"].dt.to_period("M").astype(str)

    # Numeric columns — fill any missing with 0
    num_cols = ["Customer_Satisfaction_%", "Annual_Hours", "Performance_Rating",
                "Incident_Response_Time_Min", "Asset_Protection_Score",
                "Continuous_Improvement_Score", "Tenure_Years"]
    for col in num_cols:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

    return df


# ── FILE EXISTENCE CHECK ──────────────────────────────────────────────────────
if not os.path.exists(DATA_FILE):
    st.error(
        f"⚠️ Data file **{DATA_FILE}** was not found in this folder.\n\n"
        "Please make sure the file is in the same directory as `app.py` and refresh the page."
    )
    st.stop()

df_raw = load_data(DATA_FILE)


# ─────────────────────────────────────────────────────────────────────────────
# SIDEBAR — LOGO + FILTERS
# ─────────────────────────────────────────────────────────────────────────────
with st.sidebar:
    # Official STM logo
    if os.path.exists(LOGO_FILE):
        st.image(LOGO_FILE, use_container_width=True)
    st.markdown("---")
    st.markdown("###  Dashboard Filters")
    st.caption("Select values to filter all KPIs and charts.")

    # Helper: sorted unique values for multiselect
    def opts(col):
        return sorted(df_raw[col].dropna().unique().tolist())

    sel_division  = st.multiselect("Service Division",   opts("Service_Division"))
    sel_region    = st.multiselect("Region",             opts("Region"))
    sel_status    = st.multiselect("Employment Status",  opts("Employment_Status"))
    sel_risk      = st.multiselect("Risk Level",         opts("Risk_Level"))
    sel_training  = st.multiselect("Training Status",    opts("Training_Status"))
    sel_sia       = st.multiselect("SIA Compliance",     opts("SIA_Compliance"))

    # Hire Date range filter
    st.markdown("**Hire Date Range**")
    min_date = df_raw["Hire_Date"].min().date()
    max_date = df_raw["Hire_Date"].max().date()
    date_range = st.date_input(
        "Select range",
        value=(min_date, max_date),
        min_value=min_date,
        max_value=max_date,
        label_visibility="collapsed",
    )

    st.markdown("---")
    st.markdown(
        f"<div style='font-size:0.75rem;color:{C_WHITE};opacity:0.7;'>"
        "STM Group Workforce Intelligence<br>© 2025 STM Group</div>",
        unsafe_allow_html=True,
    )

# ── APPLY FILTERS ─────────────────────────────────────────────────────────────
df = df_raw.copy()

if sel_division:
    df = df[df["Service_Division"].isin(sel_division)]
if sel_region:
    df = df[df["Region"].isin(sel_region)]
if sel_status:
    df = df[df["Employment_Status"].isin(sel_status)]
if sel_risk:
    df = df[df["Risk_Level"].isin(sel_risk)]
if sel_training:
    df = df[df["Training_Status"].isin(sel_training)]
if sel_sia:
    df = df[df["SIA_Compliance"].isin(sel_sia)]

# Date range filter (only if both dates selected)
if isinstance(date_range, (list, tuple)) and len(date_range) == 2:
    d_start, d_end = date_range
    df = df[
        (df["Hire_Date"] >= pd.Timestamp(d_start)) &
        (df["Hire_Date"] <= pd.Timestamp(d_end))
    ]


# ─────────────────────────────────────────────────────────────────────────────
# HELPER — PLOTLY CHART THEME
# ─────────────────────────────────────────────────────────────────────────────
def stm_layout(fig, title: str = "", height: int = 380) -> go.Figure:
    """Apply the STM dark brand theme to any Plotly figure."""
    fig.update_layout(
        title=dict(text=title, font=dict(color=C_WHITE, size=15, family="Arial"), x=0.01),
        paper_bgcolor=HEX_NAVY,
        plot_bgcolor=HEX_NAVY,
        font=dict(color=C_WHITE, family="Arial"),
        height=height,
        margin=dict(l=40, r=20, t=50, b=40),
        legend=dict(
            bgcolor="rgba(0,0,0,0)",
            font=dict(color=C_WHITE),
        ),
    )
    fig.update_xaxes(
        title=dict(font=dict(color=C_WHITE)),
        tickfont=dict(color=C_WHITE),
        gridcolor="rgba(251,251,251,0.07)",
        linecolor="rgba(251,251,251,0.15)",
    )
    fig.update_yaxes(
        title=dict(font=dict(color=C_WHITE)),
        tickfont=dict(color=C_WHITE),
        gridcolor="rgba(251,251,251,0.07)",
        linecolor="rgba(251,251,251,0.15)",
    )
    return fig


# ─────────────────────────────────────────────────────────────────────────────
# KPI CALCULATIONS
# ─────────────────────────────────────────────────────────────────────────────
total_employees     = len(df)
permanent_staff     = (df["Employment_Status"] == "Permanent").sum()
contract_staff      = (df["Employment_Status"] == "Contract").sum()
sia_compliant       = df["SIA_Compliance"].isin(["Compliant", "Verified"]).sum()
high_risk           = (df["Risk_Level"] == "High").sum()
training_completed  = (df["Training_Status"] == "Completed").sum()
training_inprogress = (df["Training_Status"] == "In Progress").sum()

avg_performance  = round(df["Performance_Rating"].mean(), 2)           if total_employees > 0 else 0.0
avg_satisfaction = round(df["Customer_Satisfaction_%"].mean(), 1)      if total_employees > 0 else 0.0
avg_response     = round(df["Incident_Response_Time_Min"].mean(), 1)   if total_employees > 0 else 0.0


# ─────────────────────────────────────────────────────────────────────────────
# DASHBOARD HEADER
# ─────────────────────────────────────────────────────────────────────────────
st.markdown(
    f"""
    <div style="
        background: linear-gradient(135deg, {HEX_NAVY} 0%, #1a1a3e 100%);
        border-left: 5px solid {HEX_ORANGE};
        border-radius: 8px;
        padding: 20px 28px 14px 28px;
        margin-bottom: 18px;
    ">
        <h1 style="margin:0; font-size:1.9rem; color:{HEX_WHITE}; letter-spacing:-0.02em;">
             STM Group — Workforce Intelligence Dashboard
        </h1>
        <p style="margin:6px 0 0 0; color:{HEX_GREEN}; font-size:0.95rem; font-weight:600;">
            Enterprise Workforce Analytics &nbsp;|&nbsp; {total_employees:,} employees in view
        </p>
    </div>
    """,
    unsafe_allow_html=True,
)


# ─────────────────────────────────────────────────────────────────────────────
# KPI ROW
# ─────────────────────────────────────────────────────────────────────────────
st.markdown("####  Key Performance Indicators")

k1, k2, k3, k4, k5 = st.columns(5)
k6, k7, k8, k9, k10 = st.columns(5)

k1.metric(" Total Employees",          f"{total_employees:,}")
k2.metric(" Permanent Staff",          f"{permanent_staff:,}")
k3.metric(" Contract Staff",           f"{contract_staff:,}")
k4.metric(" SIA Compliant",            f"{sia_compliant:,}")
k5.metric(" High Risk Employees",      f"{high_risk:,}")
k6.metric(" Training Completed",       f"{training_completed:,}")
k7.metric(" Training In Progress",     f"{training_inprogress:,}")
k8.metric(" Avg. Performance Rating",  f"{avg_performance}")
k9.metric(" Avg. Customer Satisfaction", f"{avg_satisfaction}%")
k10.metric(" Avg. Response Time (Min)", f"{avg_response}")

st.markdown("---")


# ─────────────────────────────────────────────────────────────────────────────
# CHART HELPER: empty-data guard
# ─────────────────────────────────────────────────────────────────────────────
def no_data_fig(msg="No data for current filters"):
    fig = go.Figure()
    fig.add_annotation(text=msg, xref="paper", yref="paper",
                       x=0.5, y=0.5, showarrow=False,
                       font=dict(color=C_WHITE, size=14))
    return stm_layout(fig)


# ─────────────────────────────────────────────────────────────────────────────
# CHARTS — ROW 1  (3 columns)
# ─────────────────────────────────────────────────────────────────────────────
st.markdown("####  Workforce Overview")
c1, c2, c3 = st.columns(3)

# 1. Employment Status Distribution
with c1:
    grp = df["Employment_Status"].value_counts().reset_index()
    grp.columns = ["Status", "Count"]
    if grp.empty:
        st.plotly_chart(no_data_fig(), use_container_width=True)
    else:
        fig1 = px.bar(
            grp, x="Status", y="Count",
            color="Status",
            color_discrete_map={"Permanent": HEX_ORANGE, "Contract": HEX_GREEN},
            text="Count",
        )
        fig1.update_traces(textposition="outside", textfont_color=C_WHITE)
        fig1 = stm_layout(fig1, "Employment Status Distribution")
        st.plotly_chart(fig1, use_container_width=True)

# 2. Employees by Service Division
with c2:
    grp = df["Service_Division"].value_counts().reset_index()
    grp.columns = ["Division", "Count"]
    grp = grp.sort_values("Count")
    if grp.empty:
        st.plotly_chart(no_data_fig(), use_container_width=True)
    else:
        fig2 = px.bar(
            grp, y="Division", x="Count",
            orientation="h",
            color_discrete_sequence=[HEX_ORANGE],
            text="Count",
        )
        fig2.update_traces(textposition="outside", textfont_color=C_WHITE,
                           marker_color=HEX_ORANGE)
        fig2 = stm_layout(fig2, "Employees by Service Division")
        st.plotly_chart(fig2, use_container_width=True)

# 3. Monthly Hiring Trend
with c3:
    hire_df = df.dropna(subset=["Hire_Month"])
    grp = hire_df.groupby("Hire_Month").size().reset_index(name="Hires")
    grp = grp.sort_values("Hire_Month")
    if grp.empty:
        st.plotly_chart(no_data_fig(), use_container_width=True)
    else:
        fig3 = px.line(
            grp, x="Hire_Month", y="Hires",
            markers=True,
            color_discrete_sequence=[HEX_ORANGE],
        )
        fig3.update_traces(line_color=HEX_ORANGE, marker_color=HEX_GREEN,
                           marker_size=6)
        fig3.update_xaxes(tickangle=45, nticks=12)
        fig3 = stm_layout(fig3, "Monthly Hiring Trend")
        st.plotly_chart(fig3, use_container_width=True)

# ─────────────────────────────────────────────────────────────────────────────
# CHARTS — ROW 2  (3 columns)
# ─────────────────────────────────────────────────────────────────────────────
st.markdown("####  Risk, Compliance & Offices")
c4, c5, c6 = st.columns(3)

# 4. Risk Level Breakdown — Donut
with c4:
    grp = df["Risk_Level"].value_counts().reset_index()
    grp.columns = ["Risk", "Count"]
    if grp.empty:
        st.plotly_chart(no_data_fig(), use_container_width=True)
    else:
        colour_map = {"High": HEX_ORANGE, "Medium": HEX_GREEN, "Low": HEX_WHITE}
        colours = [colour_map.get(r, HEX_WHITE) for r in grp["Risk"]]
        fig4 = go.Figure(go.Pie(
            labels=grp["Risk"], values=grp["Count"],
            hole=0.52,
            marker=dict(colors=colours, line=dict(color=HEX_NAVY, width=2)),
            textfont=dict(color=C_WHITE, size=13),
        ))
        fig4.update_layout(showlegend=True,
                           legend=dict(font=dict(color=C_WHITE)),
                           annotations=[dict(
                               text="Risk", x=0.5, y=0.5,
                               font=dict(color=C_WHITE, size=14),
                               showarrow=False,
                           )])
        fig4 = stm_layout(fig4, "Risk Level Breakdown")
        st.plotly_chart(fig4, use_container_width=True)

# 5. Top 10 Offices by Headcount
with c5:
    grp = df["Office"].value_counts().nlargest(10).reset_index()
    grp.columns = ["Office", "Count"]
    grp = grp.sort_values("Count")
    if grp.empty:
        st.plotly_chart(no_data_fig(), use_container_width=True)
    else:
        fig5 = px.bar(
            grp, y="Office", x="Count",
            orientation="h",
            text="Count",
            color_discrete_sequence=[HEX_GREEN],
        )
        fig5.update_traces(textposition="outside", textfont_color=C_WHITE,
                           marker_color=HEX_GREEN)
        fig5 = stm_layout(fig5, "Top Offices by Headcount")
        st.plotly_chart(fig5, use_container_width=True)

# 6. Employees by Region
with c6:
    grp = df["Region"].value_counts().reset_index()
    grp.columns = ["Region", "Count"]
    grp = grp.sort_values("Count", ascending=False)
    if grp.empty:
        st.plotly_chart(no_data_fig(), use_container_width=True)
    else:
        fig6 = px.bar(
            grp, x="Region", y="Count",
            color="Count",
            color_continuous_scale=[[0, HEX_GREEN], [1, HEX_ORANGE]],
            text="Count",
        )
        fig6.update_traces(textposition="outside", textfont_color=C_WHITE)
        fig6.update_coloraxes(showscale=False)
        fig6 = stm_layout(fig6, "Employees by Region")
        st.plotly_chart(fig6, use_container_width=True)

# ─────────────────────────────────────────────────────────────────────────────
# CHARTS — ROW 3  (3 columns)
# ─────────────────────────────────────────────────────────────────────────────
st.markdown("####  Shifts, Performance & Compliance")
c7, c8, c9 = st.columns(3)

# 7. Shift Type Distribution — Treemap
with c7:
    grp = df["Shift_Type"].value_counts().reset_index()
    grp.columns = ["Shift", "Count"]
    if grp.empty:
        st.plotly_chart(no_data_fig(), use_container_width=True)
    else:
        colour_map7 = {"Day": HEX_ORANGE, "Night": HEX_GREEN, "Rotational": "#6B7FD4"}
        fig7 = px.treemap(
            grp, path=["Shift"], values="Count",
            color="Shift",
            color_discrete_map=colour_map7,
        )
        fig7.update_traces(
            textfont=dict(color=C_WHITE, size=14),
            marker=dict(line=dict(color=HEX_NAVY, width=2)),
        )
        fig7 = stm_layout(fig7, "Shift Type Distribution", height=340)
        st.plotly_chart(fig7, use_container_width=True)

# 8. Performance Rating by Service Division — Grouped bar
with c8:
    grp = df.groupby("Service_Division")["Performance_Rating"].mean().reset_index()
    grp.columns = ["Division", "Avg_Rating"]
    grp = grp.sort_values("Avg_Rating", ascending=False)
    if grp.empty:
        st.plotly_chart(no_data_fig(), use_container_width=True)
    else:
        fig8 = px.bar(
            grp, x="Division", y="Avg_Rating",
            color_discrete_sequence=[HEX_ORANGE],
            text=grp["Avg_Rating"].round(2),
        )
        fig8.update_traces(textposition="outside", textfont_color=C_WHITE,
                           marker_color=HEX_ORANGE)
        fig8.update_yaxes(range=[0, grp["Avg_Rating"].max() * 1.2])
        fig8 = stm_layout(fig8, "Avg. Performance Rating by Division")
        st.plotly_chart(fig8, use_container_width=True)

# 9. Training Status by SIA Compliance — Stacked bar
with c9:
    grp = df.groupby(["SIA_Compliance", "Training_Status"]).size().reset_index(name="Count")
    if grp.empty:
        st.plotly_chart(no_data_fig(), use_container_width=True)
    else:
        fig9 = px.bar(
            grp, x="SIA_Compliance", y="Count",
            color="Training_Status",
            barmode="stack",
            color_discrete_map={"Completed": HEX_ORANGE, "In Progress": HEX_GREEN},
            text="Count",
        )
        fig9.update_traces(textposition="inside", textfont_color=C_WHITE)
        fig9 = stm_layout(fig9, "Training Status by SIA Compliance")
        st.plotly_chart(fig9, use_container_width=True)


# ─────────────────────────────────────────────────────────────────────────────
# CHART 10 — ADVANCED 3D INTELLIGENCE SCATTER
# ─────────────────────────────────────────────────────────────────────────────
st.markdown("---")
st.markdown("####  Advanced 3D Workforce Intelligence Scatter")
st.caption(
    "Visualise the relationship between Hire Date, Performance Rating, and Incident Response Time, "
    "coloured by Risk Level. Hover over each point for full employee detail. "
    "Drag to rotate · Scroll to zoom."
)

df_3d = df.dropna(subset=["Hire_Date", "Performance_Rating", "Incident_Response_Time_Min"]).copy()

if df_3d.empty:
    st.info("No data available for 3D scatter with current filters.")
else:
    # Convert hire date to a numeric ordinal for the 3D axis
    df_3d["Hire_Ordinal"] = df_3d["Hire_Date"].map(pd.Timestamp.toordinal)
    df_3d["Hire_Label"]   = df_3d["Hire_Date"].dt.strftime("%d %b %Y")

    risk_colour_map = {"High": HEX_ORANGE, "Medium": HEX_GREEN, "Low": HEX_WHITE}
    df_3d["Marker_Colour"] = df_3d["Risk_Level"].map(risk_colour_map).fillna(HEX_WHITE)

    fig10 = go.Figure()

    for risk_level, colour in risk_colour_map.items():
        subset = df_3d[df_3d["Risk_Level"] == risk_level]
        if subset.empty:
            continue
        fig10.add_trace(go.Scatter3d(
            x=subset["Hire_Ordinal"],
            y=subset["Performance_Rating"],
            z=subset["Incident_Response_Time_Min"],
            mode="markers",
            name=f"Risk: {risk_level}",
            marker=dict(
                size=5,
                color=colour,
                opacity=0.82,
                line=dict(color=HEX_NAVY, width=0.4),
            ),
            customdata=subset[["Employee_ID", "Job_Title", "Region",
                                "Service_Division", "SIA_Compliance",
                                "Hire_Label"]].values,
            hovertemplate=(
                "<b>%{customdata[0]}</b><br>"
                "Job Title: %{customdata[1]}<br>"
                "Region: %{customdata[2]}<br>"
                "Division: %{customdata[3]}<br>"
                "SIA Compliance: %{customdata[4]}<br>"
                "Hire Date: %{customdata[5]}<br>"
                "Performance Rating: %{y}<br>"
                "Response Time (Min): %{z}<br>"
                "<extra></extra>"
            ),
        ))

    # Build readable tick labels on the ordinal X-axis
    sample_dates = pd.date_range(
        df_3d["Hire_Date"].min(), df_3d["Hire_Date"].max(), periods=6
    )
    tick_vals  = [pd.Timestamp.toordinal(d) for d in sample_dates]
    tick_texts = [d.strftime("%b %Y") for d in sample_dates]

    # title is intentionally excluded from axis_style — each axis sets its own
    # title text below. Including title here AND in each axis dict causes:
    # TypeError: dict() got multiple values for keyword argument 'title'
    axis_style = dict(
        backgroundcolor=HEX_NAVY,
        gridcolor="rgba(251,251,251,0.10)",
        zerolinecolor="rgba(251,251,251,0.20)",
        tickfont=dict(color=HEX_WHITE, size=10),
    )

    fig10.update_layout(
        paper_bgcolor=HEX_NAVY,
        height=580,
        margin=dict(l=10, r=10, t=40, b=10),
        legend=dict(
            font=dict(color=HEX_WHITE),
            bgcolor="rgba(0,0,0,0)",
            bordercolor=HEX_ORANGE,
            borderwidth=1,
        ),
        scene=dict(
            bgcolor=HEX_NAVY,
            xaxis=dict(
                **axis_style,
                tickvals=tick_vals,
                ticktext=tick_texts,
                title=dict(text="Hire Date", font=dict(color=HEX_WHITE, size=12)),
            ),
            yaxis=dict(
                **axis_style,
                title=dict(text="Performance Rating", font=dict(color=HEX_WHITE, size=12)),
            ),
            zaxis=dict(
                **axis_style,
                title=dict(text="Response Time (Min)", font=dict(color=HEX_WHITE, size=12)),
            ),
        ),
    )

    st.plotly_chart(fig10, use_container_width=True)


# ─────────────────────────────────────────────────────────────────────────────
# ADDITIONAL INSIGHTS — Asset & Improvement Scores
# ─────────────────────────────────────────────────────────────────────────────
st.markdown("---")
st.markdown("####  Asset Protection & Continuous Improvement")

ca, cb = st.columns(2)

with ca:
    grp = df.groupby("Service_Division")[["Asset_Protection_Score",
                                          "Continuous_Improvement_Score"]].mean().round(1).reset_index()
    grp = grp.sort_values("Asset_Protection_Score", ascending=False)
    if grp.empty:
        st.plotly_chart(no_data_fig(), use_container_width=True)
    else:
        fig_a = go.Figure()
        fig_a.add_trace(go.Bar(
            name="Asset Protection Score",
            x=grp["Service_Division"],
            y=grp["Asset_Protection_Score"],
            marker_color=HEX_ORANGE,
            text=grp["Asset_Protection_Score"],
            textposition="outside",
            textfont=dict(color=C_WHITE),
        ))
        fig_a.add_trace(go.Bar(
            name="Continuous Improvement Score",
            x=grp["Service_Division"],
            y=grp["Continuous_Improvement_Score"],
            marker_color=HEX_GREEN,
            text=grp["Continuous_Improvement_Score"],
            textposition="outside",
            textfont=dict(color=C_WHITE),
        ))
        fig_a.update_layout(barmode="group")
        fig_a = stm_layout(fig_a, "Avg Scores by Service Division")
        st.plotly_chart(fig_a, use_container_width=True)

with cb:
    grp = df.groupby("Region")[["Customer_Satisfaction_%", "Asset_Protection_Score"]].mean().round(1).reset_index()
    grp = grp.sort_values("Customer_Satisfaction_%", ascending=False)
    if grp.empty:
        st.plotly_chart(no_data_fig(), use_container_width=True)
    else:
        fig_b = go.Figure()
        fig_b.add_trace(go.Bar(
            name="Avg Customer Satisfaction %",
            x=grp["Region"],
            y=grp["Customer_Satisfaction_%"],
            marker_color=HEX_ORANGE,
            text=grp["Customer_Satisfaction_%"],
            textposition="outside",
            textfont=dict(color=C_WHITE),
        ))
        fig_b.add_trace(go.Bar(
            name="Avg Asset Protection Score",
            x=grp["Region"],
            y=grp["Asset_Protection_Score"],
            marker_color=HEX_GREEN,
            text=grp["Asset_Protection_Score"],
            textposition="outside",
            textfont=dict(color=C_WHITE),
        ))
        fig_b.update_layout(barmode="group")
        fig_b = stm_layout(fig_b, "Customer Satisfaction & Asset Protection by Region")
        st.plotly_chart(fig_b, use_container_width=True)


# ─────────────────────────────────────────────────────────────────────────────
# DATA TABLE
# ─────────────────────────────────────────────────────────────────────────────
st.markdown("---")
with st.expander(" View Filtered Employee Records"):
    display_cols = [
        "Employee_ID", "First_Name", "Last_Name", "Region", "Office",
        "Service_Division", "Job_Title", "Employment_Status", "Hire_Date",
        "Training_Status", "SIA_Compliance", "Risk_Level",
        "Performance_Rating", "Customer_Satisfaction_%",
        "Incident_Response_Time_Min", "Tenure_Years",
    ]
    st.dataframe(
        df[display_cols].reset_index(drop=True),
        use_container_width=True,
        height=340,
    )
    st.caption(f"Showing {len(df):,} of {len(df_raw):,} employees after filters.")


# ─────────────────────────────────────────────────────────────────────────────
# EXECUTIVE INSIGHT SUMMARY
# ─────────────────────────────────────────────────────────────────────────────
st.markdown("---")
with st.expander(" Executive Insight Summary — STM Group Workforce Intelligence"):
    st.markdown(f"""
<div style="line-height:1.85; font-size:0.95rem; color:{HEX_WHITE};">

<p><strong style="color:{HEX_ORANGE};"> Monthly Hiring Trends & Recruitment Cycles</strong><br>
Fluctuations in monthly hiring activity reveal the organisation's recruitment rhythm, 
identifying peak intake periods driven by contract renewals, seasonal service demand, 
and business growth. Consistent monitoring enables HR to pre-position recruitment 
capacity and reduce time-to-fill across all regions and service divisions.</p>

<p><strong style="color:{HEX_ORANGE};"> High-Risk Employee Concentrations</strong><br>
Geographic and divisional clustering of high-risk employees exposes operational 
vulnerability hotspots requiring targeted supervisory intervention. Where a single 
region or division carries a disproportionate share of high-risk staff, immediate 
redeployment of senior oversight resources and enhanced monitoring protocols are 
recommended to safeguard service quality and client safety.</p>

<p><strong style="color:{HEX_ORANGE};"> SIA Compliance Gaps & Regulatory Exposure</strong><br>
The ratio of SIA-compliant (Compliant + Verified) staff to the total workforce 
directly measures the organisation's regulatory standing. Any shortfall signals 
licence expiry risks, potential contractual breaches, and exposure to financial 
penalties. Targeted compliance sprints, automated renewal reminders, and divisional 
compliance league tables are recommended interventions.</p>

<p><strong style="color:{HEX_ORANGE};"> Service Division & Sector Distribution</strong><br>
The distribution of staff across divisions — Security, Events, Cleaning, Transport, 
and Training — and the sectors they serve informs resource allocation, specialist 
training investment decisions, and deployment planning. Divisions with the largest 
headcount and highest-risk sectors warrant proportionally greater management 
attention and skill development budgets.</p>

<p><strong style="color:{HEX_ORANGE};"> Incident Response Time Effectiveness</strong><br>
Average incident response time, disaggregated by division and shift type, reveals 
operational readiness gaps. Elevated response times in specific teams or night shifts 
signal the need for additional resources, revised shift patterns, or refreshed 
emergency response protocols. Sustained improvement in response times directly 
correlates with client satisfaction and contract retention.</p>

<p><strong style="color:{HEX_ORANGE};"> Performance Ratings & Continuous Improvement</strong><br>
Performance ratings and continuous improvement scores, segmented by division and 
employment status, provide a clear basis for recognition programmes, structured 
performance management, and targeted learning interventions. Permanent staff 
consistently outperforming contract staff in any metric signals onboarding or 
integration gaps that require structured remediation.</p>

<p><strong style="color:{HEX_ORANGE};"> Strategic Use for Leadership Briefings</strong><br>
This dashboard is designed to serve as a live intelligence tool for daily operational 
briefings, monthly workforce reviews, and board-level reporting. Operations leadership 
and HR teams are encouraged to apply regional and divisional filters to generate 
focused insights, export filtered data tables for further analysis, and use the 3D 
intelligence scatter to identify non-obvious correlations between hiring cohort, 
performance trajectory, and incident response capability.</p>

</div>
""", unsafe_allow_html=True)


# ─────────────────────────────────────────────────────────────────────────────
# FOOTER
# ─────────────────────────────────────────────────────────────────────────────
st.markdown("---")
st.markdown(
    f"""
    <div style="text-align:center; padding:10px 0; opacity:0.55; font-size:0.78rem; color:{HEX_WHITE};">
        STM Group &nbsp;|&nbsp; Workforce Intelligence Dashboard &nbsp;|&nbsp; 
        Powered by Streamlit &amp; Plotly &nbsp;|&nbsp; © 2025 STM Group. All rights reserved.
    </div>
    """,
    unsafe_allow_html=True,
)
