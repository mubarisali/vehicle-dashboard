import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
from datetime import datetime
from dateutil.relativedelta import relativedelta

# ---------------------------
# Config defaults (fallbacks)
# ---------------------------
DEFAULT_DATE_COL = "date"
DEFAULT_VEHICLE_COL = "vehicle"
DEFAULT_MANU_COL = "manufacturer"
DEFAULT_REG_COL = "registrations"
SAMPLE_PATH = "/mnt/data/sample_vahan.csv"

# -------------------------------------------------------
# Cached raw loader (SAFE for old Streamlit)
# -------------------------------------------------------
@st.cache(allow_output_mutation=True)
def load_data_raw(path):
    try:
        if str(path).lower().endswith(".csv"):
            df = pd.read_csv(path)
        else:
            df = pd.read_excel(path, engine="openpyxl")
        return df.copy(), None
    except Exception as e:
        return None, e

# -------------------------------------------------------
# Wrapper that auto-detects columns
# -------------------------------------------------------
def load_data(path):
    df, error = load_data_raw(path)
    if error:
        return None, f"Error loading file: {error}"

    df.columns = df.columns.str.strip().str.lower()

    # column detection
    possible_date_cols = ["date", "month", "registration_date", "reg_date", "dt"]
    possible_vehicle_cols = ["vehicle", "vehicle_type", "type", "category"]
    possible_manu_cols = ["manufacturer", "maker", "brand", "company"]
    possible_reg_cols = ["registrations", "registration", "count", "reg_count", "value"]

    def detect(cols):
        for c in cols:
            if c in df.columns:
                return c
        return None

    mapping = {
        "date": detect(possible_date_cols),
        "vehicle": detect(possible_vehicle_cols),
        "manu": detect(possible_manu_cols),
        "reg": detect(possible_reg_cols)
    }

    return df, mapping


# ---------------------------
# Helper functions
# ---------------------------
def safe_to_datetime(df, col):
    try:
        df[col] = pd.to_datetime(df[col])
        return None
    except Exception as e:
        return str(e)


def percent_change(current, previous):
    if previous in [0, None] or (isinstance(previous, float) and np.isnan(previous)):
        return None
    return ((current - previous) / previous) * 100


def format_growth(value):
    """Format growth percentage with arrow indicator"""
    if value is None or (isinstance(value, float) and np.isnan(value)):
        return "N/A"
    arrow = "↑" if value > 0 else "↓" if value < 0 else "→"
    return f"{arrow} {value:.2f}%"


def format_number(num):
    """Format numbers with commas"""
    if isinstance(num, (int, float)):
        return f"{int(num):,}"
    return num


def aggregate_monthly(df, date_col, vehicle_col, manu_col, reg_col):
    df["period"] = pd.to_datetime(df[date_col]).dt.to_period("M").dt.to_timestamp()
    out = df.groupby(["period", vehicle_col, manu_col])[reg_col].sum().reset_index()
    return out, None


# ---------------------------
# Streamlit UI
# ---------------------------
st.set_page_config(page_title="Vehicle Registration Dashboard", layout="wide", initial_sidebar_state="expanded")

# Custom CSS for professional styling
st.markdown("""
<style>
    /* Main styling */
    .main-header {
        background: linear-gradient(90deg, #1e3c72 0%, #2a5298 100%);
        padding: 20px;
        border-radius: 10px;
        margin-bottom: 20px;
        color: white;
        text-align: center;
    }
    
    /* Metric cards */
    div[data-testid="metric-container"] {
        background-color: #f8f9fa;
        border: 1px solid #e9ecef;
        padding: 15px;
        border-radius: 8px;
        box-shadow: 0 2px 4px rgba(0,0,0,0.1);
    }
    
    div[data-testid="metric-container"] > label {
        font-size: 14px !important;
        color: #6c757d !important;
        font-weight: 600 !important;
    }
    
    div[data-testid="metric-container"] > div {
        font-size: 28px !important;
        font-weight: 700 !important;
        color: #212529 !important;
    }
    
    /* Insight boxes */
    .insight-box {
        background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
        padding: 20px;
        border-radius: 10px;
        color: white;
        margin: 10px 0;
        box-shadow: 0 4px 6px rgba(0,0,0,0.1);
    }
    
    .insight-box h3 {
        margin-top: 0;
        font-size: 18px;
        font-weight: 600;
    }
    
    .insight-item {
        background: rgba(255,255,255,0.1);
        padding: 10px;
        border-radius: 5px;
        margin: 8px 0;
        backdrop-filter: blur(10px);
    }
    
    /* Color indicators */
    .positive {
        color: #10b981;
        font-weight: 600;
    }
    
    .negative {
        color: #ef4444;
        font-weight: 600;
    }
    
    .neutral {
        color: #6b7280;
        font-weight: 600;
    }
    
    /* Tables */
    .dataframe {
        font-size: 14px;
    }
    
    /* Buttons */
    .stDownloadButton button {
        width: 100%;
        background-color: #2563eb;
        color: white;
        border-radius: 8px;
        padding: 10px;
        font-weight: 600;
    }
    
    .stDownloadButton button:hover {
        background-color: #1d4ed8;
    }
    
    /* Section headers */
    .section-header {
        background-color: #f1f5f9;
        padding: 15px;
        border-radius: 8px;
        border-left: 4px solid #2563eb;
        margin: 20px 0 10px 0;
    }
    
    /* Sidebar styling */
    section[data-testid="stSidebar"] {
        background-color: #f8fafc;
    }
</style>
""", unsafe_allow_html=True)

# Header
st.markdown("""
<div class="main-header">
    <h1 style="margin:0; font-size: 36px;">📊 Vehicle Registration Dashboard</h1>
    <p style="margin:5px 0 0 0; font-size: 16px;">Comprehensive Investor Analytics with YoY & QoQ Growth Metrics</p>
</div>
""", unsafe_allow_html=True)

# ===========================
# SIDEBAR - Upload & Settings
# ===========================
st.sidebar.header("⚙️ Upload & Settings")
uploaded_file = st.sidebar.file_uploader("Upload CSV/XLSX", type=["csv", "xlsx"])

use_sample = False
if uploaded_file is None:
    try:
        open(SAMPLE_PATH).close()
        use_sample = st.sidebar.checkbox("Use sample demo data", value=True)
    except:
        pass

theme = st.sidebar.radio("🎨 UI Theme", ["Light", "Dark", "Modern"], index=0)

# Apply theme-specific styling
if theme == "Dark":
    st.markdown("""
    <style>
        .main {background-color: #1e1e1e; color: #ffffff;}
        .stApp {background-color: #1e1e1e;}
        div[data-testid="metric-container"] {background-color: #2d2d2d; border-color: #444;}
        .insight-box {background: linear-gradient(135deg, #434343 0%, #000000 100%);}
    </style>
    """, unsafe_allow_html=True)
elif theme == "Modern":
    st.markdown("""
    <style>
        .main {background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); color: #ffffff;}
        div[data-testid="metric-container"] {background-color: rgba(250, 245, 230, 0.9); color: #000;}
        .insight-box {background: linear-gradient(135deg, #f093fb 0%, #f5576c 100%);}
    </style>
    """, unsafe_allow_html=True)

data_path = uploaded_file if uploaded_file else (SAMPLE_PATH if use_sample else None)
if data_path is None:
    st.info("👆 Please upload a file or use sample data from the sidebar to get started.")
    st.stop()

df, mapping = load_data(data_path)
if df is None:
    st.error(mapping)
    st.stop()

# Column mapping UI
cols = list(df.columns)
with st.sidebar.expander("🔧 Column Mapping", expanded=False):
    st.write(mapping)
    date_col = st.selectbox("Date column", ["(auto)"] + cols)
    vehicle_col = st.selectbox("Vehicle column", ["(auto)"] + cols)
    manu_col = st.selectbox("Manufacturer column", ["(auto)"] + cols)
    reg_col = st.selectbox("Registration column", ["(auto)"] + cols)
    
    use_custom = date_col != "(auto)" or vehicle_col != "(auto)" or manu_col != "(auto)" or reg_col != "(auto)"
    
    if use_custom:
        final_date = date_col if date_col != "(auto)" else mapping["date"]
        final_vehicle = vehicle_col if vehicle_col != "(auto)" else mapping["vehicle"]
        final_manu = manu_col if manu_col != "(auto)" else mapping["manu"]
        final_reg = reg_col if reg_col != "(auto)" else mapping["reg"]
    else:
        final_date = mapping["date"]
        final_vehicle = mapping["vehicle"]
        final_manu = mapping["manu"]
        final_reg = mapping["reg"]

if None in [final_date, final_vehicle, final_manu, final_reg]:
    st.warning("⚠️ Some columns could not be detected. Please map manually in the sidebar.")
    st.stop()

# Convert date
err = safe_to_datetime(df, final_date)
if err:
    st.error(f"❌ Date conversion failed: {err}")
    st.stop()

# Aggregate monthly
df_monthly, _ = aggregate_monthly(df, final_date, final_vehicle, final_manu, final_reg)

# Apply theme to charts
if theme == "Dark":
    plotly_template = "plotly_dark"
elif theme == "Modern":
    plotly_template = "seaborn"
else:
    plotly_template = "plotly_white"

# ===========================
# SIDEBAR - Filters
# ===========================
st.sidebar.markdown("---")
st.sidebar.header("🔍 Filters")

min_date = df_monthly["period"].min()
max_date = df_monthly["period"].max()

# Quick date range presets
preset = st.sidebar.radio("📅 Quick Select", ["Custom", "Last Quarter", "Last 6 Months", "Last Year", "All Time"])
if preset == "Last Quarter":
    start_date = max_date - relativedelta(months=3)
    date_range = (start_date, max_date)
elif preset == "Last 6 Months":
    start_date = max_date - relativedelta(months=6)
    date_range = (start_date, max_date)
elif preset == "Last Year":
    start_date = max_date - relativedelta(years=1)
    date_range = (start_date, max_date)
elif preset == "All Time":
    date_range = (min_date, max_date)
else:
    date_range = st.sidebar.date_input("Custom Date Range", (min_date, max_date))

vehicle_options = sorted(df_monthly[final_vehicle].unique())
vehicle_filter = st.sidebar.multiselect("🚗 Vehicle Category", vehicle_options, default=vehicle_options)

manu_options = sorted(df_monthly[final_manu].unique())
manu_filter = st.sidebar.multiselect("🏭 Manufacturer", manu_options, default=manu_options)

start, end = pd.to_datetime(date_range[0]), pd.to_datetime(date_range[1])

filtered = df_monthly[
    (df_monthly["period"] >= start)
    & (df_monthly["period"] <= end)
    & (df_monthly[final_vehicle].isin(vehicle_filter))
    & (df_monthly[final_manu].isin(manu_filter))
]

if filtered.empty:
    st.warning("⚠️ No data found for selected filters.")
    st.stop()

# ===========================
# KEY METRICS DASHBOARD
# ===========================
st.markdown('<div class="section-header"><h2 style="margin:0;">📈 Key Performance Indicators</h2></div>', unsafe_allow_html=True)

# Calculate overall metrics
total_current = filtered[filtered["period"] == filtered["period"].max()][final_reg].sum()
total_prev_month = filtered[filtered["period"] == (filtered["period"].max() - relativedelta(months=1))][final_reg].sum() if len(filtered["period"].unique()) > 1 else 0
total_prev_year = filtered[filtered["period"] == (filtered["period"].max() - relativedelta(years=1))][final_reg].sum() if len(filtered["period"].unique()) > 12 else 0

col1, col2, col3, col4 = st.columns(4)

with col1:
    mom_change = percent_change(total_current, total_prev_month) if total_prev_month > 0 else None
    st.metric(
        "📊 Total Registrations", 
        format_number(total_current),
        delta=f"{mom_change:.1f}% MoM" if mom_change else "N/A"
    )

with col2:
    # Find top manufacturer
    latest_period = filtered["period"].max()
    top_manu_data = filtered[filtered["period"] == latest_period].groupby(final_manu)[final_reg].sum()
    if not top_manu_data.empty:
        top_manu = top_manu_data.idxmax()
        top_manu_share = (top_manu_data.max() / total_current) * 100
        st.metric("🏆 Top Manufacturer", top_manu, f"{top_manu_share:.1f}% share")
    else:
        st.metric("🏆 Top Manufacturer", "N/A", "N/A")

with col3:
    # Find fastest growing category
    category_pivot = filtered.groupby(["period", final_vehicle])[final_reg].sum().reset_index()
    category_growth = {}
    for cat in vehicle_filter:
        cat_data = category_pivot[category_pivot[final_vehicle] == cat]
        if len(cat_data) >= 2:
            current = cat_data.iloc[-1][final_reg]
            previous = cat_data.iloc[-2][final_reg]
            growth = percent_change(current, previous)
            if growth:
                category_growth[cat] = growth
    
    if category_growth:
        fastest_cat = max(category_growth, key=category_growth.get)
        st.metric("🚀 Fastest Growing Category", fastest_cat, f"{category_growth[fastest_cat]:.1f}%")
    else:
        st.metric("🚀 Fastest Growing Category", "N/A", "N/A")

with col4:
    yoy_growth = percent_change(total_current, total_prev_year) if total_prev_year > 0 else None
    st.metric(
        "📅 YoY Growth", 
        f"{yoy_growth:.1f}%" if yoy_growth else "N/A",
        "Year over Year"
    )

# ===========================
# INSIGHTS SECTION
# ===========================
st.markdown('<div class="section-header"><h2 style="margin:0;">🔍 Investment Insights</h2></div>', unsafe_allow_html=True)

insights_col1, insights_col2 = st.columns(2)

with insights_col1:
    st.markdown("""
    <div class="insight-box">
        <h3>📊 Top Growing Manufacturers</h3>
    """, unsafe_allow_html=True)
    
    # Calculate manufacturer growth
    manu_growth = {}
    for manu in manu_filter:
        manu_data = filtered[filtered[final_manu] == manu].groupby("period")[final_reg].sum().reset_index()
        if len(manu_data) >= 4:
            recent = manu_data.nlargest(3, "period")[final_reg].sum()
            older = manu_data.nsmallest(3, "period")[final_reg].sum()
            growth = percent_change(recent, older)
            if growth:
                manu_growth[manu] = growth
    
    if manu_growth:
        top_3_growth = sorted(manu_growth.items(), key=lambda x: x[1], reverse=True)[:3]
        
        for i, (manu, growth) in enumerate(top_3_growth, 1):
            color = "🟢" if growth > 0 else "🔴"
            st.markdown(f"""
            <div class="insight-item">
                {color} <strong>#{i} {manu}</strong>: {growth:.1f}% growth
            </div>
            """, unsafe_allow_html=True)
    else:
        st.markdown("<p>Insufficient data for trend analysis</p>", unsafe_allow_html=True)
    
    st.markdown("</div>", unsafe_allow_html=True)

with insights_col2:
    st.markdown("""
    <div class="insight-box">
        <h3>⚠️ Notable Observations</h3>
    """, unsafe_allow_html=True)
    
    # Find declining manufacturers
    declining = [(m, g) for m, g in manu_growth.items() if g < -10]
    if declining:
        st.markdown("<p><strong>Manufacturers with &gt;10% decline:</strong></p>", unsafe_allow_html=True)
        for manu, growth in sorted(declining, key=lambda x: x[1])[:3]:
            st.markdown(f"""
            <div class="insight-item">
                🔴 <strong>{manu}</strong>: {growth:.1f}% decline
            </div>
            """, unsafe_allow_html=True)
    else:
        st.markdown("""
        <div class="insight-item">
            ✅ <strong>Market Stability</strong>: No significant declines observed
        </div>
        """, unsafe_allow_html=True)
    
    st.markdown("</div>", unsafe_allow_html=True)

# ===========================
# CATEGORY ANALYSIS
# ===========================
st.markdown('<div class="section-header"><h2 style="margin:0;">🚗 Vehicle Category Analysis</h2></div>', unsafe_allow_html=True)

category_pivot = filtered.groupby(["period", final_vehicle])[final_reg].sum().reset_index()
category_table = category_pivot.pivot(index="period", columns=final_vehicle, values=final_reg).fillna(0)

summary = []
for cat in category_table.columns:
    current = category_table.iloc[-1][cat]
    prev_year = category_table[cat].shift(12).iloc[-1] if len(category_table) > 12 else None
    prev_q = category_table[cat].shift(3).iloc[-1] if len(category_table) > 3 else None
    
    yoy = percent_change(current, prev_year)
    qoq = percent_change(current, prev_q)

    summary.append({
        "Category": cat,
        "Latest Registrations": format_number(current),
        "YoY Growth": format_growth(yoy),
        "QoQ Growth": format_growth(qoq),
    })

summary_df = pd.DataFrame(summary)
st.dataframe(summary_df)

# Visualization selector
viz_option = st.selectbox("Select Visualization", ["📈 Trend Analysis", "📊 Market Share", "📉 Growth Rate"])

if viz_option == "📈 Trend Analysis":
    fig_cat = px.line(
        category_pivot, x="period", y=final_reg, color=final_vehicle,
        title="Monthly Registration Trends by Category",
        template=plotly_template,
        labels={final_reg: "Registrations", "period": "Period"}
    )
    fig_cat.update_layout(hovermode='x unified', height=500)
    st.plotly_chart(fig_cat)

elif viz_option == "📊 Market Share":
    # Market share pie chart
    latest_category = filtered[filtered["period"] == filtered["period"].max()].groupby(final_vehicle)[final_reg].sum().reset_index()
    fig_pie = px.pie(
        latest_category, 
        values=final_reg, 
        names=final_vehicle, 
        title="Current Market Share by Vehicle Category",
        template=plotly_template,
        hole=0.4
    )
    fig_pie.update_traces(textposition='inside', textinfo='percent+label')
    fig_pie.update_layout(height=500)
    st.plotly_chart(fig_pie)

elif viz_option == "📉 Growth Rate":
    # Growth rate visualization
    growth_data = []
    for cat in category_table.columns:
        for i in range(1, len(category_table)):
            current = category_table.iloc[i][cat]
            previous = category_table.iloc[i-1][cat]
            growth = percent_change(current, previous)
            if growth is not None:
                growth_data.append({
                    "Period": category_table.index[i],
                    "Category": cat,
                    "Growth %": growth
                })
    
    if growth_data:
        growth_df = pd.DataFrame(growth_data)
        fig_growth = px.line(
            growth_df, x="Period", y="Growth %", color="Category",
            title="Month-over-Month Growth Rate by Category",
            template=plotly_template
        )
        fig_growth.add_hline(y=0, line_dash="dash", line_color="gray", annotation_text="Zero Growth Line")
        fig_growth.update_layout(hovermode='x unified', height=500)
        st.plotly_chart(fig_growth)

# ===========================
# MANUFACTURER ANALYSIS
# ===========================
st.markdown('<div class="section-header"><h2 style="margin:0;">🏭 Manufacturer Performance Analysis</h2></div>', unsafe_allow_html=True)

manu_pivot = (
    filtered.groupby(["period", final_manu])[final_reg]
    .sum()
    .reset_index()
    .pivot(index="period", columns=final_manu, values=final_reg)
    .fillna(0)
)

manu_summary = []
for manu in manu_pivot.columns:
    current = manu_pivot.iloc[-1][manu]
    prev_year = manu_pivot[manu].shift(12).iloc[-1] if len(manu_pivot) > 12 else None
    prev_q = manu_pivot[manu].shift(3).iloc[-1] if len(manu_pivot) > 3 else None
    
    yoy = percent_change(current, prev_year)
    qoq = percent_change(current, prev_q)

    manu_summary.append({
        "Manufacturer": manu,
        "Latest Registrations": format_number(current),
        "YoY Growth": format_growth(yoy),
        "QoQ Growth": format_growth(qoq),
    })

# Create dataframe and sort
manu_df = pd.DataFrame(manu_summary)
manu_df['_sort_key'] = manu_df['Latest Registrations'].str.replace(',', '').astype(int)
manu_df = manu_df.sort_values('_sort_key', ascending=False).drop('_sort_key', axis=1)

# Show top 10 manufacturers by default
show_all = st.checkbox("📋 Show all manufacturers", value=False)
if show_all:
    st.dataframe(manu_df)
else:
    st.dataframe(manu_df.head(10))
    st.caption(f"Showing top 10 of {len(manu_df)} manufacturers")

# Manufacturer visualizations
viz_option2 = st.selectbox("Select Manufacturer Visualization", ["📈 Stacked Area Chart", "🏆 Top 10 Comparison", "📊 Market Share"])

if viz_option2 == "📈 Stacked Area Chart":
    manu_trend = filtered.groupby(["period", final_manu])[final_reg].sum().reset_index()
    fig_manu = px.area(
        manu_trend, x="period", y=final_reg, color=final_manu,
        title="Manufacturer-wise Registration Trends Over Time",
        template=plotly_template,
        labels={final_reg: "Registrations", "period": "Period"}
    )
    fig_manu.update_layout(hovermode='x unified', height=500)
    st.plotly_chart(fig_manu)

elif viz_option2 == "🏆 Top 10 Comparison":
    # Top 10 manufacturers bar chart
    latest_manu = filtered[filtered["period"] == filtered["period"].max()].groupby(final_manu)[final_reg].sum().nlargest(10).reset_index()
    fig_bar = px.bar(
        latest_manu, x=final_manu, y=final_reg, 
        title="Top 10 Manufacturers - Current Period",
        template=plotly_template,
        labels={final_reg: "Registrations", final_manu: "Manufacturer"},
        color=final_reg,
        color_continuous_scale='Blues'
    )
    fig_bar.update_layout(showlegend=False, height=500)
    st.plotly_chart(fig_bar)

elif viz_option2 == "📊 Market Share":
    # Market share by manufacturer
    latest_manu_all = filtered[filtered["period"] == filtered["period"].max()].groupby(final_manu)[final_reg].sum().reset_index()
    top_10_manu = latest_manu_all.nlargest(10, final_reg)
    
    fig_pie_manu = px.pie(
        top_10_manu, 
        values=final_reg, 
        names=final_manu, 
        title="Market Share - Top 10 Manufacturers",
        template=plotly_template,
        hole=0.4
    )
    fig_pie_manu.update_traces(textposition='inside', textinfo='percent+label')
    fig_pie_manu.update_layout(height=500)
    st.plotly_chart(fig_pie_manu)

# ===========================
# COMPARISON TOOL
# ===========================
st.markdown('<div class="section-header"><h2 style="margin:0;">⚖️ Manufacturer Comparison Tool</h2></div>', unsafe_allow_html=True)

col1, col2 = st.columns(2)
with col1:
    manu1 = st.selectbox("Select First Manufacturer", manu_options, key="manu1")
with col2:
    available_manu2 = [m for m in manu_options if m != manu1]
    manu2 = st.selectbox("Select Second Manufacturer", available_manu2, key="manu2") if available_manu2 else None

if manu1 and manu2:
    comp_data = filtered[filtered[final_manu].isin([manu1, manu2])]
    comp_trend = comp_data.groupby(["period", final_manu])[final_reg].sum().reset_index()
    
    fig_comp = px.line(
        comp_trend, x="period", y=final_reg, color=final_manu,
        title=f"Head-to-Head Comparison: {manu1} vs {manu2}",
        template=plotly_template,
        markers=True,
        labels={final_reg: "Registrations", "period": "Period"}
    )
    fig_comp.update_layout(hovermode='x unified', height=500)
    st.plotly_chart(fig_comp, use_container_width=True)
    
    # Comparison metrics
    comp_col1, comp_col2 = st.columns(2)
    
    latest_period = comp_data["period"].max()
    manu1_latest = comp_data[(comp_data["period"] == latest_period) & (comp_data[final_manu] == manu1)][final_reg].sum()
    manu2_latest = comp_data[(comp_data["period"] == latest_period) & (comp_data[final_manu] == manu2)][final_reg].sum()
    
    with comp_col1:
        st.metric(f"{manu1} - Latest", format_number(manu1_latest))
    
    with comp_col2:
        st.metric(f"{manu2} - Latest", format_number(manu2_latest))

# ===========================
# EXPORT SECTION
# ===========================
st.markdown('<div class="section-header"><h2 style="margin:0;">📥 Export Data & Reports</h2></div>', unsafe_allow_html=True)

col1, col2 = st.columns(2)

with col1:
    st.download_button(
        label="📄 Download Filtered Data (CSV)",
        data=filtered.to_csv(index=False).encode("utf-8"),
        file_name="filtered_vehicle_data.csv",
        mime="text/csv"
    )

with col2:
    # Create summary report
    summary_report = pd.concat([
        pd.DataFrame(summary),
        pd.DataFrame([{"Category": "", "Latest Registrations": "", "YoY Growth": "", "QoQ Growth": ""}]),
        manu_df.head(20)
    ])
    st.download_button(
        label="📊 Download Summary Report (CSV)",
        data=summary_report.to_csv(index=False).encode("utf-8"),
        file_name="summary_report.csv",
        mime="text/csv"
    )

# Footer
st.markdown("---")
st.markdown("""
<div style="text-align: center; color: #6b7280; padding: 20px;">
    <p><strong>💡 Pro Tips:</strong></p>
    <p>• Use quick date presets in the sidebar for faster analysis</p>
    <p>• Compare manufacturers side-by-side to identify market leaders</p>
    <p>• Export data for deeper analysis in your preferred tools</p>
    <p style="margin-top: 15px; font-size: 12px;">Built with ❤️ for investors | Data-driven insights for better decisions</p>
</div>
""", unsafe_allow_html=True)