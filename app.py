import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
from datetime import datetime
import io

st.set_page_config(
    page_title="Swastik Poha - Production & Downtime Dashboard",
    layout="wide"
)

# --- Helper: Convert DataFrame to Clean Excel Bytes (cached) ---
@st.cache_data
def convert_df_to_excel(df, sheet_name="Sheet1"):
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name=sheet_name, index=False)
    buffer.seek(0)
    return buffer.getvalue()

# --- All 30 Standard DPR Downtime Factors ---
DOWNTIME_COLS = [
    'Roll Change Over', 'Sealer Issue', 'RM Shortage', 'Taplon tape Issue',
    'Eye mark', 'Horizontal & vertical cleaning', 'Hopper Jam & Bucket Elevator',
    'Puller belt', 'Change in Plane', 'Pouch Pilup (Dhaglo)', 'Labour Issue',
    'Operator not on m/c', 'Roll quality issue', 'Pouch conveyor issue',
    'Multi weigher head issue', 'Emergency Stoppage (dusting)', 'Low Air Pressure',
    'Printer Setup (issue)', 'Power Cut', 'Machine cleaning', 'Weight Variations',
    'Machine Mantainace', 'Reciproshifter Sieve cleaning', 'Product changeover',
    'Sensor dusting issue', 'Roll Adjustment', 'Rumller Jam (Roller)',
    'Vibrator issue', '(Sortex) Machine Setting', '(Sortex) Poha Block in pipe'
]

ALL_MACHINES = [f"Machine {i}" for i in range(1, 8)]
HALF_KG_MACHINES = {"Machine 2", "Machine 3"}   # 500g line
HALF_KG_TARGET = 3274
ONE_KG_TARGET = 2777
RECON_TOLERANCE_MINS = 0.5

def get_machine_target(mach_name):
    return HALF_KG_TARGET if mach_name in HALF_KG_MACHINES else ONE_KG_TARGET

def sort_key(mach_str):
    d = "".join([c for c in str(mach_str) if c.isdigit()])
    return int(d) if d else 999

# --- Sidebar: File Upload ---
st.sidebar.title("📂 DPR Data Source")
uploaded_file = st.sidebar.file_uploader(
    "Upload Daily DPR Excel File", type=["xlsx", "xls", "csv"]
)

if uploaded_file is None:
    st.info("👆 Please upload your Daily DPR Excel file (e.g. Testing_File_Updated.xlsx) in the sidebar to view the dashboard.")
    st.stop()

# --- Read Data ---
excel_obj = pd.ExcelFile(uploaded_file)
sheet = st.sidebar.selectbox("Select Sheet:", excel_obj.sheet_names, index=0)
df_raw = pd.read_excel(uploaded_file, sheet_name=sheet)

# Clean raw dataframe
df = df_raw.dropna(subset=['Date', 'Machine No']).copy()
df['Date'] = pd.to_datetime(df['Date'], errors='coerce').dt.date
df = df[df['Date'].notna()].copy()

def clean_mach_name(v):
    s = str(v).split('.')[0].strip()
    return f"Machine {s}" if s.isdigit() else str(v).strip()

df['Machine'] = df['Machine No'].apply(clean_mach_name)
df['Product'] = df['Product Name'].fillna('General').astype(str).str.strip()
df['SKU'] = df['SKU'].fillna('General').astype(str).str.strip()

# Numeric conversions & safeguards
df['Actual_Output'] = pd.to_numeric(df['Actual Output(Pkts)'], errors='coerce').fillna(0).clip(lower=0)
df['Working_Time'] = pd.to_numeric(df['Working Time'], errors='coerce').fillna(0).clip(lower=0)
df['Total_Downtime'] = pd.to_numeric(df['Total Downtime'], errors='coerce').fillna(0).clip(lower=0)

df['ON_Time_Mins'] = (df['Working_Time'] - df['Total_Downtime']).clip(lower=0)
df['ON_Time_Hrs'] = df['ON_Time_Mins'] / 60

safe_on_hrs = df['ON_Time_Hrs'].replace(0, np.nan)
df['Actual_Per_Hour'] = (df['Actual_Output'] / safe_on_hrs).fillna(0).round(0)
df['Hourly_Target'] = df['Machine'].apply(get_machine_target)

safe_working = df['Working_Time'].replace(0, np.nan)
df['Efficiency_Pct'] = ((df['ON_Time_Mins'] / safe_working) * 100).fillna(0).round(1)

# --- Header ---
st.title("Swastik Poha - Production & Downtime Dashboard")
st.caption("Daily Packing Performance | Efficiency Trends & Modular Analytics")
st.markdown("---")

# --- Scope & Date Selection ---
st.sidebar.markdown("---")
st.sidebar.subheader("📅 Scope & Date Selection")
scope_mode = st.sidebar.radio(
    "View Mode:", ["Single Date Analysis", "Entire Month Aggregated"], index=0
)

available_dates = sorted(df['Date'].unique(), reverse=True)

if scope_mode == "Single Date Analysis":
    selected_date = st.sidebar.selectbox("Select Date:", options=available_dates, index=0)
    active_df = df[df['Date'] == selected_date].copy()
    date_tag = str(selected_date)
else:
    st.sidebar.write(f"Analyzing all {len(available_dates)} operating days.")
    active_df = df.copy()
    first_day, last_day = min(available_dates), max(available_dates)
    date_tag = f"{first_day}_to_{last_day}"

# --- Machine Selection & Comparison Controls ---
st.subheader("🔍 Machine Selection & Comparison")

col_btn1, col_btn2, col_btn3, col_btn4 = st.columns(4)
if "selected_machines_state" not in st.session_state:
    st.session_state.selected_machines_state = ALL_MACHINES

with col_btn1:
    if st.button("⚖️ Compare 500g Lines (M2 vs M3)", use_container_width=True):
        st.session_state.selected_machines_state = ["Machine 2", "Machine 3"]
with col_btn2:
    if st.button("⚖️ Compare 1000g Lines (M1, M4-M7)", use_container_width=True):
        st.session_state.selected_machines_state = ["Machine 1", "Machine 4", "Machine 5", "Machine 6", "Machine 7"]
with col_btn3:
    if st.button("🔄 Select All 7 Machines", use_container_width=True):
        st.session_state.selected_machines_state = ALL_MACHINES
with col_btn4:
    if st.button("🧹 Clear Selection", use_container_width=True):
        st.session_state.selected_machines_state = []

selected_machines = st.multiselect(
    "Choose Specific Machines to Analyze & Compare:",
    options=ALL_MACHINES,
    default=st.session_state.selected_machines_state
)

# Product & SKU filters
filter_c1, filter_c2 = st.columns(2)
with filter_c1:
    prod_choices = ["All Products"] + sorted(list(df['Product'].unique()))
    selected_prod = st.selectbox("Product Filter:", options=prod_choices, index=0)

with filter_c2:
    sku_choices = ["All SKUs"] + sorted(list(df['SKU'].unique()))
    selected_sku = st.selectbox("SKU Filter:", options=sku_choices, index=0)

# Filter application
filtered_df = active_df.copy()
if selected_machines:
    filtered_df = filtered_df[filtered_df['Machine'].isin(selected_machines)]
else:
    st.warning("⚠️ No machines selected. Please select at least one machine from the box above.")
    st.stop()

if selected_prod != "All Products":
    filtered_df = filtered_df[filtered_df['Product'] == selected_prod]
if selected_sku != "All SKUs":
    filtered_df = filtered_df[filtered_df['SKU'] == selected_sku]

st.markdown("---")

# --- Dynamic KPI Cards ---
total_prod = int(filtered_df['Actual_Output'].sum())
total_dt = int(filtered_df['Total_Downtime'].sum())
total_on_hrs = filtered_df['ON_Time_Hrs'].sum()
total_gross_mins = filtered_df['Working_Time'].sum()

avg_prod_per_hr = int(total_prod / total_on_hrs) if total_on_hrs > 0 else 0
overall_eff = round(((total_gross_mins - total_dt) / total_gross_mins) * 100, 1) if total_gross_mins > 0 else 0

k1, k2, k3, k4 = st.columns(4)
k1.metric("Total Prod'n", f"{total_prod:,} pkts")
k2.metric("Avg / Prod", f"{avg_prod_per_hr:,} pkts/hr")
k3.metric("Efficiency", f"{overall_eff}%")
k4.metric("Total Downtime", f"{total_dt:,} mins")

st.markdown("---")

# --- Machine Aggregations ---
sorted_selected_machines = sorted(selected_machines, key=sort_key)
mach_perf = []
for m in sorted_selected_machines:
    m_data = filtered_df[filtered_df['Machine'] == m]
    if not m_data.empty:
        prod_val = m_data['Actual_Output'].sum()
        on_hrs_val = m_data['ON_Time_Hrs'].sum()
        dt_val = m_data['Total_Downtime'].sum()
        working_val = m_data['Working_Time'].sum()
        rate = int(prod_val / on_hrs_val) if on_hrs_val > 0 else 0
        sku_val = ", ".join(m_data['SKU'].unique())
        m_eff = round(((working_val - dt_val) / working_val) * 100, 1) if working_val > 0 else 0.0
    else:
        prod_val = 0
        on_hrs_val = 0
        dt_val = 0
        rate = 0
        sku_val = "Idle / Off"
        m_eff = 0.0

    mach_perf.append({
        "Machine": m,
        "Production": prod_val,
        "Downtime_Mins": dt_val,
        "Net_ON_Hours": round(on_hrs_val, 2),
        "Actual_Per_Hour": rate,
        "Target_Rate": get_machine_target(m),
        "Efficiency": m_eff,
        "SKU": sku_val
    })

df_selected_m = pd.DataFrame(mach_perf)

# --- Section 1: Per-Hour Production ---
st.subheader("⚡ Machine Wise Per-Hour Production (Packets / Net ON Hour)")
fig_per_hr = px.bar(
    df_selected_m,
    x="Machine",
    y="Actual_Per_Hour",
    text="Actual_Per_Hour",
    color="Machine",
    color_discrete_sequence=px.colors.qualitative.Bold,
    hover_data={"SKU": True, "Actual_Per_Hour": True, "Target_Rate": True}
)
fig_per_hr.update_traces(texttemplate="%{text:,.0f} pkts/hr", textposition="outside")
fig_per_hr.update_layout(
    xaxis_title="Selected Machines (M2 & M3: 500g @ 3,274 Target | M1, M4-M7: 1000g @ 2,777 Target)",
    yaxis_title="Packets / Net ON Hour",
    height=380,
    showlegend=False,
    margin=dict(l=20, r=20, t=30, b=20)
)
fig_per_hr.update_xaxes(categoryorder='array', categoryarray=sorted_selected_machines)
st.plotly_chart(fig_per_hr, use_container_width=True)

df_export_per_hr = df_selected_m[["Machine", "SKU", "Actual_Per_Hour", "Target_Rate", "Net_ON_Hours"]].copy()
df_export_per_hr.columns = ["Machine", "Pack Size (SKU)", "Actual Speed (pkts/hr)",
                            "Target Benchmark (pkts/hr)", "Net Operating Run (Hrs)"]
df_export_per_hr["Variance (pkts/hr)"] = (
    df_export_per_hr["Actual Speed (pkts/hr)"] - df_export_per_hr["Target Benchmark (pkts/hr)"]
)

st.download_button(
    label="📥 Download Per-Hour Production Excel (.xlsx)",
    data=convert_df_to_excel(df_export_per_hr, "PerHour_Production"),
    file_name=f"Per_Hour_Production_{date_tag}.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)

st.markdown("---")

# --- Section 2: Machine Wise Efficiency Comparison (Line Chart) ---
st.subheader("📈 Machine Wise Efficiency Comparison (%)")

fig_eff = go.Figure()
fig_eff.add_trace(go.Scatter(
    x=df_selected_m['Machine'],
    y=df_selected_m['Efficiency'],
    mode='lines+markers+text',
    name="Machine Efficiency",
    line=dict(color="#1971c2", width=3),
    marker=dict(
        size=11,
        color=["#2b8a3e" if e >= 90 else ("#f59f00" if e >= 80 else "#e03131")
               for e in df_selected_m['Efficiency']],
        line=dict(width=2, color="#ffffff")
    ),
    text=df_selected_m['Efficiency'].apply(lambda e: f"{e:.1f}%"),
    textposition="top center",
    hovertext=[
        f"<b>{m}</b><br>SKU: {s}<br>Efficiency: <b>{e:.1f}%</b><br>Variance vs 90%: <b>{e - 90:+.1f}%</b>"
        for m, s, e in zip(df_selected_m['Machine'], df_selected_m['SKU'], df_selected_m['Efficiency'])
    ],
    hoverinfo="text"
))

fig_eff.add_hline(
    y=90,
    line_dash="dash",
    line_color="#2b8a3e",
    line_width=2,
    annotation_text="Plant Target Benchmark (90%)",
    annotation_position="bottom right",
    annotation_font=dict(size=12, color="#2b8a3e")
)

fig_eff.update_layout(
    xaxis_title="Machine",
    yaxis_title="Operational Efficiency (%)",
    yaxis_range=[0, max(115, df_selected_m['Efficiency'].max() + 15 if not df_selected_m.empty else 115)],
    height=390,
    showlegend=False,
    margin=dict(l=20, r=20, t=35, b=20)
)
fig_eff.update_xaxes(categoryorder='array', categoryarray=sorted_selected_machines)
st.plotly_chart(fig_eff, use_container_width=True)

df_export_eff = df_selected_m[["Machine", "SKU", "Efficiency", "Net_ON_Hours", "Downtime_Mins"]].copy()
df_export_eff["Target Benchmark (%)"] = 90.0
df_export_eff["Target Variance (%)"] = df_export_eff["Efficiency"] - 90.0
df_export_eff.columns = ["Machine", "Pack Size (SKU)", "Operational Efficiency (%)",
                         "Net Operating Hours", "Total Lost Minutes",
                         "Target Benchmark (%)", "Variance vs 90% Target (%)"]

st.download_button(
    label="📥 Download Machine Efficiency Excel (.xlsx)",
    data=convert_df_to_excel(df_export_eff, "Machine_Efficiency"),
    file_name=f"Machine_Efficiency_Comparison_{date_tag}.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)

st.markdown("---")

# --- Section 3: Machine Wise Output & Downtime (Side-by-Side) ---
b1, b2 = st.columns(2)

with b1:
    st.subheader("Machine Wise Total Production")
    fig_m_prod = px.bar(
        df_selected_m,
        x="Machine",
        y="Production",
        text="Production",
        color="Machine",
        color_discrete_sequence=px.colors.qualitative.Pastel
    )
    fig_m_prod.update_traces(texttemplate="%{text:,.0f}", textposition="outside")
    fig_m_prod.update_layout(height=340, yaxis_title="Total Packets", showlegend=False)
    fig_m_prod.update_xaxes(categoryorder='array', categoryarray=sorted_selected_machines)
    st.plotly_chart(fig_m_prod, use_container_width=True)

    df_export_prod = df_selected_m[["Machine", "SKU", "Production"]].copy()
    df_export_prod.columns = ["Machine", "SKU", "Total Production (Packets)"]
    st.download_button(
        label="📥 Download Total Production Excel (.xlsx)",
        data=convert_df_to_excel(df_export_prod, "Machine_Production"),
        file_name=f"Machine_Total_Production_{date_tag}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

with b2:
    st.subheader("Machine Wise Total Downtime")
    fig_m_dt = px.bar(df_selected_m, x="Machine", y="Downtime_Mins", text="Downtime_Mins")
    fig_m_dt.update_traces(texttemplate="%{text:,.0f}m", textposition="outside", marker_color="#e53935")
    fig_m_dt.update_layout(height=340, yaxis_title="Lost Minutes", showlegend=False)
    fig_m_dt.update_xaxes(categoryorder='array', categoryarray=sorted_selected_machines)
    st.plotly_chart(fig_m_dt, use_container_width=True)

    df_export_dt = df_selected_m[["Machine", "Downtime_Mins", "Net_ON_Hours"]].copy()
    df_export_dt.columns = ["Machine", "Downtime Lost (Minutes)", "Active ON Time (Hours)"]
    st.download_button(
        label="📥 Download Machine Downtime Excel (.xlsx)",
        data=convert_df_to_excel(df_export_dt, "Machine_Downtime"),
        file_name=f"Machine_Total_Downtime_{date_tag}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

st.markdown("---")

# --- Section 4: Downtime Pareto Analysis ---
st.subheader("🎯 Downtime Reasons: Pareto Analysis")

pareto_export = None  # initialized here; set below if a chart is produced

pareto_scope = st.radio(
    "Pareto Data Range:",
    ["Current Machine Selection Only", "All Machines Combined"],
    horizontal=True
)

pareto_source = filtered_df if pareto_scope == "Current Machine Selection Only" else (
    active_df if scope_mode == "Single Date Analysis" else df
)

existing_dt_cols = [c for c in DOWNTIME_COLS if c in pareto_source.columns]

if existing_dt_cols and not pareto_source.empty:
    reason_df = pareto_source[existing_dt_cols].apply(pd.to_numeric, errors='coerce').fillna(0)

    # Reconciliation: reason columns vs Total Downtime, row by row
    row_gap = (reason_df.sum(axis=1) - pareto_source['Total_Downtime'].values).abs()
    mismatch_mask = row_gap > RECON_TOLERANCE_MINS
    if mismatch_mask.any():
        st.warning(
            f"⚠️ {int(mismatch_mask.sum())} row(s) have downtime reason minutes that do not match "
            "'Total Downtime'. The Pareto total may differ from the KPI total."
        )
        with st.expander("View mismatched rows"):
            mismatch_view = pareto_source.loc[mismatch_mask, ["Date", "Machine", "Total_Downtime"]].copy()
            mismatch_view["Sum of Reason Minutes"] = reason_df.loc[mismatch_mask].sum(axis=1).values
            st.dataframe(mismatch_view, use_container_width=True, hide_index=True)

    dt_totals = reason_df.sum().reset_index()
    dt_totals.columns = ['Downtime_Reason', 'Minutes']
    dt_totals = dt_totals.sort_values(by='Minutes', ascending=False)

    show_all_factors = st.checkbox("Show all 30 downtime factors (including 0m items)", value=False)
    if not show_all_factors:
        chart_dt = dt_totals[dt_totals['Minutes'] > 0].copy()
    else:
        chart_dt = dt_totals.copy()

    if not chart_dt.empty:
        total_loss = chart_dt['Minutes'].sum()
        chart_dt['Cumulative_Pct'] = (chart_dt['Minutes'].cumsum() / (total_loss if total_loss > 0 else 1)) * 100

        fig_pareto = make_subplots(specs=[[{"secondary_y": True}]])
        fig_pareto.add_trace(
            go.Bar(
                x=chart_dt['Downtime_Reason'],
                y=chart_dt['Minutes'],
                name="Lost Minutes",
                marker_color="#ef5350",
                text=chart_dt['Minutes'].apply(lambda x: f"{int(x)}m" if x > 0 else "0m"),
                textposition="outside"
            ),
            secondary_y=False
        )
        fig_pareto.add_trace(
            go.Scatter(
                x=chart_dt['Downtime_Reason'],
                y=chart_dt['Cumulative_Pct'],
                name="Cumulative 80/20 %",
                mode="lines+markers",
                line=dict(color="#1e88e5", width=2.5)
            ),
            secondary_y=True
        )
        fig_pareto.add_hline(
            y=80, line_dash="dot", line_color="#f59f00",
            annotation_text="80% Vital Few Cutoff", secondary_y=True
        )

        fig_pareto.update_yaxes(title_text="Downtime (Minutes)", secondary_y=False)
        fig_pareto.update_yaxes(title_text="Cumulative %", range=[0, 105], secondary_y=True)
        fig_pareto.update_layout(
            height=430,
            margin=dict(l=20, r=20, t=30, b=120),
            xaxis_tickangle=-45,
            showlegend=False
        )
        st.plotly_chart(fig_pareto, use_container_width=True)

        pareto_export = dt_totals.copy()
        tot_mins = pareto_export['Minutes'].sum()
        pareto_export['Cumulative_Percentage'] = (
            pareto_export['Minutes'].cumsum() / (tot_mins if tot_mins > 0 else 1)
        ) * 100
        pareto_export.columns = ["Downtime Fault Category", "Lost Duration (Minutes)", "Cumulative 80/20 (%)"]

        st.download_button(
            label="📥 Download Pareto Downtime Analysis Excel (.xlsx)",
            data=convert_df_to_excel(pareto_export, "Pareto_Downtime"),
            file_name=f"Pareto_Downtime_Loss_{date_tag}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    else:
        st.success("No downtime recorded for selected machines.")

st.markdown("---")

# --- Section 5: Summary Ledger Table ---
st.subheader("📋 Date Wise / Machine Wise Details Summary Ledger")
summary_display = filtered_df[[
    "Date", "Machine", "Product", "SKU", "Working_Time",
    "Total_Downtime", "ON_Time_Mins", "ON_Time_Hrs",
    "Actual_Output", "Actual_Per_Hour", "Efficiency_Pct"
]].copy()

summary_display["sort_rank"] = summary_display["Machine"].apply(sort_key)
summary_display = (
    summary_display.sort_values(by=["Date", "sort_rank"]).drop(columns=["sort_rank"])
)

summary_display.columns = [
    "Date", "Machine", "Product", "SKU", "Working Time (m)",
    "Total DT (m)", "ON Time (m)", "ON Time (hrs)",
    "Actual Output (Pkts)", "Actual Prod / Hr", "Efficiency (%)"
]

st.dataframe(summary_display, use_container_width=True, hide_index=True)

st.download_button(
    label="📥 Download Detailed Shift Ledger Excel (.xlsx)",
    data=convert_df_to_excel(summary_display, "Shift_Ledger"),
    file_name=f"Shift_Ledger_Summary_{date_tag}.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)

# --- Section 6: Master Executive Workbook ---
st.markdown("---")
st.subheader("📦 Master Executive Workbook (All Metrics in One File)")

kpi_export_df = pd.DataFrame([{
    "Report Generated": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    "Date Analyzed": date_tag,
    "Machines Selected": ", ".join(sorted_selected_machines),
    "Total Production (Pkts)": total_prod,
    "Average Production / Hour": avg_prod_per_hr,
    "Overall Plant Efficiency (%)": overall_eff,
    "Total Downtime (Mins)": total_dt
}])

excel_master_buffer = io.BytesIO()
with pd.ExcelWriter(excel_master_buffer, engine="openpyxl") as writer:
    kpi_export_df.to_excel(writer, sheet_name="KPI_Overview", index=False)
    df_export_per_hr.to_excel(writer, sheet_name="PerHour_Production", index=False)
    df_export_eff.to_excel(writer, sheet_name="Machine_Efficiency", index=False)
    df_export_prod.to_excel(writer, sheet_name="Total_Production", index=False)
    df_export_dt.to_excel(writer, sheet_name="Machine_Downtime", index=False)
    if pareto_export is not None:
        pareto_export.to_excel(writer, sheet_name="Pareto_Analysis", index=False)
    summary_display.to_excel(writer, sheet_name="Detailed_Shift_Ledger", index=False)

excel_master_buffer.seek(0)

st.download_button(
    label="📊 Download Complete Master Workbook (.xlsx)",
    data=excel_master_buffer.getvalue(),
    file_name=f"Swastik_Poha_Complete_Executive_Report_{date_tag}.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    use_container_width=True
)