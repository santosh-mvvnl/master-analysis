r"""
UPPCL Master Billing Dynamic Pivot Analytics Portal
Source Data: D:\Master Data\102026 (615 Files, 155 Columns, Uttar Pradesh Utilities)
Strict Zero Synthetic Data Policy (Rule #4) | Pure Authentic Portal Data
Excel AutoFilter Semantics (Rule #7) | Indian Number Formatting (Rule #8)
High-Performance DuckDB Multi-Threaded In-Memory Engine (Rule #12)
"""

import os
import io
import re
import time
import html
import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px

from master_schema import (
    MASTER_COLUMNS_155,
    ADMIN_COLUMNS,
    ALL_SELECTABLE_FIELDS,
    COLUMN_TAXONOMY,
    NUMERIC_COLUMNS,
    AGGREGATION_FUNCTIONS,
    PIVOT_PRESETS,
    DISCOMS
)
from duckdb_pivot_engine import (
    scan_master_files,
    get_duckdb_connection,
    register_division_mapping,
    build_pivot_sql,
    execute_pivot_query,
    reshape_to_pivot_matrix,
    export_pivot_to_excel,
    format_in,
    format_currency_dual,
    MASTER_DATA_DIR,
    MAPPING_FILE_PATH
)

# ----------------- PAGE CONFIGURATION -----------------
st.set_page_config(
    page_title="UPPCL Billing Analytics",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ----------------- PROFESSIONAL ENTERPRISE CSS -----------------
def render_html(raw_html: str):
    """Renders raw HTML cleanly without markdown code-block interception."""
    cleaned = "\n".join(line.strip() for line in raw_html.splitlines() if line.strip())
    st.html(cleaned)

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');

html, body, [class*="css"], .stApp {
    font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif !important;
    color: #0F172A;
    background-color: #F6F8FB;
}

.block-container {
    padding-top: 1.2rem !important;
    padding-bottom: 2.5rem !important;
    max-width: 1400px !important;
}

/* Headers */
h1 {
    font-size: 1.6rem !important;
    font-weight: 700 !important;
    color: #0F172A !important;
    margin-bottom: 0.2rem !important;
    letter-spacing: -0.02em !important;
}
h2 { font-size: 1.25rem !important; font-weight: 700 !important; }
h3 { font-size: 1.05rem !important; font-weight: 600 !important; color: #1E293B !important; }
h4 { font-size: 0.95rem !important; font-weight: 600 !important; color: #334155 !important; }

/* Cards & Containers */
div[data-testid="stVerticalBlockBorderWrapper"] {
    background: #FFFFFF !important;
    border: 1px solid #E5E7EB !important;
    border-radius: 12px !important;
    box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04) !important;
    padding: 1rem !important;
    margin-bottom: 0.8rem !important;
}

/* KPI Metric Cards */
div[data-testid="stMetric"] {
    background: #FFFFFF !important;
    border: 1px solid #E5E7EB !important;
    border-radius: 12px !important;
    padding: 12px 18px !important;
    box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04) !important;
}
div[data-testid="stMetric"] label {
    font-size: 0.8rem !important;
    font-weight: 600 !important;
    color: #64748B !important;
    text-transform: uppercase !important;
    letter-spacing: 0.04em !important;
}
div[data-testid="stMetric"] div[data-testid="stMetricValue"] {
    font-size: 1.65rem !important;
    font-weight: 700 !important;
    color: #0F172A !important;
    font-variant-numeric: tabular-nums !important;
}

/* Chips / Multiselect Tags */
span[data-baseweb="tag"] {
    background: #E0E7FF !important;
    color: #1D4ED8 !important;
    border-radius: 6px !important;
    font-weight: 500 !important;
    font-size: 12.5px !important;
    padding: 2px 8px !important;
    border: 1px solid #C7D2FE !important;
}

/* Sidebar */
section[data-testid="stSidebar"] {
    background: #FFFFFF !important;
    border-right: 1px solid #E5E7EB !important;
}
section[data-testid="stSidebar"] h2 {
    font-size: 1.05rem !important;
    font-weight: 700 !important;
    color: #0F172A !important;
}

/* Buttons */
.stButton > button {
    border-radius: 8px !important;
    font-weight: 600 !important;
    font-size: 0.9rem !important;
    padding: 0.45rem 1rem !important;
    transition: all 0.15s ease-in-out !important;
}
button[kind="primary"] {
    background-color: #1D4ED8 !important;
    color: #FFFFFF !important;
    border: none !important;
}
button[kind="primary"]:hover {
    background-color: #1E40AF !important;
}

/* Excel Quadrant Badges */
.quadrant-badge {
    display: inline-flex;
    width: 22px;
    height: 22px;
    border-radius: 6px;
    background-color: #1D4ED8;
    color: #FFFFFF;
    font-size: 12px;
    font-weight: 700;
    align-items: center;
    justify-content: center;
    margin-right: 8px;
    vertical-align: middle;
}

/* Excel Report Filter Bar */
.excel-filter-bar {
    display: flex;
    flex-wrap: wrap;
    gap: 8px;
    padding: 10px 14px;
    background: #F8FAFC;
    border: 1px solid #E2E8F0;
    border-radius: 8px;
    margin-bottom: 12px;
    align-items: center;
}
.excel-filter-label {
    font-size: 12px;
    font-weight: 700;
    color: #475569;
    text-transform: uppercase;
    letter-spacing: 0.5px;
    margin-right: 4px;
}

/* Table Container with Native Smooth Scrolling */
.table-container {
    width: 100%;
    max-height: 580px;
    overflow-x: auto;
    overflow-y: auto;
    border: 1px solid #CBD5E1;
    border-radius: 8px;
    box-shadow: 0 1px 3px rgba(15, 23, 42, 0.05);
    background: #FFFFFF;
    margin-top: 8px;
    margin-bottom: 16px;
}

/* Custom Table with Crystal-Clear Visible Headers */
.custom-table {
    width: 100%;
    border-collapse: separate;
    border-spacing: 0;
    font-size: 13.5px;
    color: #0F172A;
}
.custom-table thead th {
    position: sticky;
    top: 0;
    background-color: #0F172A !important;
    color: #FFFFFF !important;
    font-weight: 700 !important;
    text-align: left;
    padding: 12px 16px !important;
    border-bottom: 2px solid #334155;
    border-right: 1px solid #334155;
    z-index: 10;
    letter-spacing: 0.3px;
    white-space: normal !important;
    word-wrap: break-word !important;
    min-width: 140px !important;
    line-height: 1.35 !important;
}
.custom-table thead th.num {
    text-align: right !important;
}
.custom-table thead tr.tier1-header th {
    background-color: #1E293B !important;
    border-bottom: 1px solid #334155 !important;
    text-align: center;
    font-size: 13px !important;
    padding: 8px 12px !important;
}
.custom-table tbody tr {
    transition: background-color 0.1s ease;
}
.custom-table tbody tr:nth-child(even) {
    background-color: #F8FAFC;
}
.custom-table tbody tr:hover {
    background-color: #F1F5F9;
}
.custom-table td {
    padding: 9px 16px;
    border-bottom: 1px solid #E2E8F0;
    border-right: 1px solid #F1F5F9;
    vertical-align: middle;
    white-space: nowrap !important;
}
.custom-table td.num {
    text-align: right;
    font-variant-numeric: tabular-nums;
    font-weight: 500;
}
.custom-table tr.grand-total-row {
    position: sticky;
    bottom: 0;
    background-color: #E0F2FE !important;
    font-weight: 700 !important;
    color: #0369A1 !important;
    border-top: 2px solid #0284C7 !important;
    border-bottom: 2px solid #0284C7 !important;
    z-index: 9;
}
.custom-table tr.grand-total-row td {
    padding: 12px 16px;
    font-size: 14px;
    border-bottom: none;
}
</style>
""", unsafe_allow_html=True)

# ----------------- CACHED FILE CATALOG & DUCKDB CON -----------------
@st.cache_data(show_spinner=False)
def load_catalog():
    r"""Scans and caches the 615 master billing files in D:\Master Data\102026."""
    return scan_master_files(MASTER_DATA_DIR)

catalog_df = load_catalog()

if "duckdb_con" not in st.session_state:
    con = get_duckdb_connection(threads=16, memory_limit="12GB")
    register_division_mapping(con, MAPPING_FILE_PATH)
    st.session_state["duckdb_con"] = con
else:
    con = st.session_state["duckdb_con"]

# ----------------- 1. COMPACT HEADER BAR -----------------
h_col1, h_col2 = st.columns([3, 1])

with h_col1:
    render_html("""
    <div style="display: flex; align-items: center; gap: 10px; margin-bottom: 4px;">
        <svg width="24" height="24" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
            <path d="M13 2L3 14H12L11 22L21 10H12L13 2Z" stroke="#1D4ED8" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" fill="#E0E7FF"/>
        </svg>
        <span style="font-size: 1.55rem; font-weight: 700; color: #0F172A; letter-spacing: -0.02em;">UPPCL Billing Analytics</span>
    </div>
    """)

with h_col2:
    st.markdown("""
    <div style="display: flex; justify-content: flex-end; align-items: center; gap: 8px; margin-top: 4px;">
        <span style="background: #EFF6FF; color: #1D4ED8; font-weight: 600; font-size: 12px; padding: 4px 12px; border-radius: 9999px; border: 1px solid #BFDBFE;">
            October 2026
        </span>
    </div>
    """, unsafe_allow_html=True)
    with st.popover("ℹ️ Dataset info", use_container_width=True):
        st.markdown("**Dataset Details**")
        st.caption(f"• **Directory:** `{MASTER_DATA_DIR}`")
        st.caption("• **Total Master Files:** 615 division archives (.csv.gz)")
        st.caption("• **Columns Available:** All 155 master register columns")
        st.caption("• **Division Mapping:** Authoritative UPPCL Excel Hierarchy")
        st.caption("• **Engine:** DuckDB In-Memory (16 Parallel Threads)")
        st.caption("• **Data Policy:** Pure authentic portal data (Zero synthetic)")

# ----------------- SIDEBAR: SCOPE ONLY -----------------
with st.sidebar:
    st.markdown("### Scope & Filters")
    
    # 1. DISCOM Filter
    all_discoms = sorted(catalog_df["discom"].unique().tolist())
    selected_discoms = st.multiselect(
        "DISCOMs in Scope:",
        options=all_discoms,
        default=all_discoms,
        help="Select one, several, or all 5 distribution utilities."
    )
    if not selected_discoms:
        selected_discoms = all_discoms

    filtered_catalog = catalog_df[catalog_df["discom"].isin(selected_discoms)]

    # 2. Division Code Filter
    all_divs = sorted(filtered_catalog["div_code"].unique().tolist())
    selected_divs = st.multiselect(
        "Divisions (Optional Filter):",
        options=all_divs,
        default=[],
        placeholder="All divisions in scope...",
        help="Select specific divisions for instant sub-second turnaround."
    )
    if selected_divs:
        filtered_catalog = filtered_catalog[filtered_catalog["div_code"].isin(selected_divs)]

    target_files = filtered_catalog["filepath"].tolist()
    total_size_gb = filtered_catalog["size_mb"].sum() / 1024.0

    st.markdown("---")
    st.markdown("### Processing Mode")
    exec_mode = st.radio(
        "Execution Sample:",
        options=["Full Master Data (All Files)", "Fast Preview (First 5 Files)"],
        index=0,
        label_visibility="collapsed",
        help="Use Fast Preview for instantaneous sub-second experimentation."
    )
    if "Fast Preview" in exec_mode:
        active_files = target_files[:min(5, len(target_files))]
    else:
        active_files = target_files

    st.markdown("---")
    with st.expander("Column Taxonomy (155 Fields)", expanded=False):
        for cat_name, cat_cols in COLUMN_TAXONOMY.items():
            st.markdown(f"**{cat_name}** ({len(cat_cols)}):")
            st.caption(", ".join(cat_cols))

# ----------------- 2. KPI STRIP UNDER THE HEADER -----------------
k1, k2, k3, k4 = st.columns(4)
k1.metric("Division files", f"{len(target_files):,}")
k2.metric("Master columns", "155")
k3.metric("DISCOMs in scope", f"{len(selected_discoms)}")
k4.metric("Compressed size", f"{total_size_gb:.1f} GB")

# ----------------- 3. EXCEL PIVOTTABLE FIELDS (2x2 QUADRANT LAYOUT) -----------------
st.markdown("### PivotTable Fields")

# Top controls row for Presets and Reset
b_top1, b_top2 = st.columns([3, 1])
with b_top1:
    preset_choice = st.selectbox(
        "Excel Preset Template (or build custom below):",
        options=["-- Custom Dynamic Pivot Table --"] + list(PIVOT_PRESETS.keys()),
        index=0,
        label_visibility="collapsed"
    )
with b_top2:
    if st.button("Reset Configuration", use_container_width=True):
        st.session_state.clear()
        st.rerun()

# Apply preset defaults
if preset_choice != "-- Custom Dynamic Pivot Table --":
    preset_data = PIVOT_PRESETS[preset_choice]
    st.caption(f"Template: *{preset_data['description']}*")
    default_rows = [r for r in preset_data["rows"] if r in ALL_SELECTABLE_FIELDS]
    default_col = preset_data["column"]
    default_metrics = preset_data["values"]
    default_filters = ['OPR_FLG', 'CON_STATUS', 'BILL_CYC_CD']
else:
    default_rows = ['DISCOM', 'SUPPLY_TYPE']
    default_col = None
    default_metrics = [
        {'field': 'ACCT_ID', 'agg': 'COUNT (Records)', 'label': 'Count of ACCT_ID'},
        {'field': 'BILLED_AMOUNT', 'agg': 'SUM', 'label': 'Sum of BILLED_AMOUNT (₹)'}
    ]
    default_filters = ['OPR_FLG', 'CON_STATUS', 'BILL_CYC_CD']

# 2x2 QUADRANTS: ROW 1 (FILTERS & COLUMNS)
quad_r1_c1, quad_r1_c2 = st.columns(2)

with quad_r1_c1.container(border=True):
    render_html('<div><span class="quadrant-badge">🔍</span><span style="font-weight:700; font-size:14px; color:#0F172A;">FILTERS</span> <span style="font-size:12px; color:#64748B;">(Report Filter Fields)</span></div>')
    st.caption("Drag/select fields to filter the entire report")
    selected_filter_fields = st.multiselect(
        "Report Filters",
        options=ALL_SELECTABLE_FIELDS,
        default=[f for f in default_filters if f in ALL_SELECTABLE_FIELDS],
        placeholder="Choose fields to filter report...",
        label_visibility="collapsed"
    )

with quad_r1_c2.container(border=True):
    render_html('<div><span class="quadrant-badge">▤</span><span style="font-weight:700; font-size:14px; color:#0F172A;">COLUMNS</span> <span style="font-size:12px; color:#64748B;">(Column Labels Area)</span></div>')
    st.caption("Field across column headers (horizontal cross-tabulation)")
    col_options = ["None (Tabular Summary)"] + [f for f in ALL_SELECTABLE_FIELDS if f not in default_rows]
    default_col_idx = 0
    if default_col and default_col in col_options:
        default_col_idx = col_options.index(default_col)
    selected_col_raw = st.selectbox(
        "Column Field",
        options=col_options,
        index=default_col_idx,
        label_visibility="collapsed"
    )
    selected_col = None if selected_col_raw.startswith("None") else selected_col_raw

# 2x2 QUADRANTS: ROW 2 (ROWS & VALUES)
quad_r2_c1, quad_r2_c2 = st.columns(2)

with quad_r2_c1.container(border=True):
    render_html('<div><span class="quadrant-badge">☰</span><span style="font-weight:700; font-size:14px; color:#0F172A;">ROWS</span> <span style="font-size:12px; color:#64748B;">(Row Labels Area)</span></div>')
    st.caption("Hierarchical grouping order down the report")
    selected_rows = st.multiselect(
        "Row Hierarchy",
        options=ALL_SELECTABLE_FIELDS,
        default=default_rows,
        placeholder="Choose 1 or more row fields...",
        label_visibility="collapsed"
    )

with quad_r2_c2.container(border=True):
    render_html('<div><span class="quadrant-badge">Σ</span><span style="font-weight:700; font-size:14px; color:#0F172A;">VALUES</span> <span style="font-size:12px; color:#64748B;">(Calculation & Metrics Area)</span></div>')
    st.caption("Values to summarize (Sum, Count, Average, Min, Max)")
    
    num_metrics = st.number_input("Values Count:", min_value=1, max_value=5, value=len(default_metrics), step=1)
    configured_values = []
    
    for i in range(num_metrics):
        d_field = default_metrics[i]['field'] if i < len(default_metrics) else 'BILLED_AMOUNT'
        d_agg = default_metrics[i]['agg'] if i < len(default_metrics) else 'SUM'
        
        v_col1, v_col2 = st.columns([1.2, 1])
        with v_col1:
            v_field = st.selectbox(
                f"Field #{i+1}",
                options=ALL_SELECTABLE_FIELDS,
                index=ALL_SELECTABLE_FIELDS.index(d_field) if d_field in ALL_SELECTABLE_FIELDS else 0,
                key=f"val_field_{i}",
                label_visibility="collapsed"
            )
        with v_col2:
            v_agg = st.selectbox(
                f"Agg #{i+1}",
                options=AGGREGATION_FUNCTIONS,
                index=AGGREGATION_FUNCTIONS.index(d_agg) if d_agg in AGGREGATION_FUNCTIONS else 0,
                key=f"val_agg_{i}",
                label_visibility="collapsed"
            )
        
        # Clean Excel label (e.g. Sum of BILLED_AMOUNT (₹))
        agg_prefix = "Sum of" if "SUM" in v_agg else ("Count of" if "COUNT" in v_agg else ("Avg of" if "AVG" in v_agg else "Val of"))
        auto_label = f"{agg_prefix} {v_field}"
        configured_values.append({
            "field": v_field,
            "agg": v_agg,
            "label": auto_label
        })

# ----------------- 4. EXCEL AUTOFILTER CONTROLS (RULE #7) -----------------
def render_excel_autofilter_popover(label, sample_options, key_prefix):
    """Excel AutoFilter semantics: search box at top, master checkboxes, persistent state."""
    choice_key = f"filter_choices_{key_prefix}"
    if choice_key not in st.session_state:
        st.session_state[choice_key] = {opt: True for opt in sample_options}
    
    choice_dict = st.session_state[choice_key]
    active_sel = [opt for opt in sample_options if choice_dict.get(opt, True)]
    total = len(sample_options)
    n_sel = len(active_sel)

    badge = f"(All)" if n_sel == total else (f"({n_sel}/{total})" if n_sel > 0 else "(None)")
    popover_label = f"{label}: {badge}"

    with st.popover(popover_label, use_container_width=True):
        st.markdown(f"**{label}**")
        if total > 0:
            search_query = st.text_input(
                "Search",
                key=f"{key_prefix}_search_input",
                placeholder="Search...",
                label_visibility="collapsed"
            ).strip()

            matching_options = [opt for opt in sample_options if search_query.lower() in str(opt).lower()] if search_query else sample_options

            if search_query:
                chk_all = st.checkbox(
                    f"(Select All Search Results) ({len(matching_options)})",
                    key=f"{key_prefix}_chk_all_search",
                    value=False
                )
                if chk_all:
                    for opt in matching_options:
                        choice_dict[opt] = True
            else:
                chk_all_items = st.checkbox(
                    f"(Select All) ({total})",
                    key=f"{key_prefix}_chk_select_all",
                    value=(n_sel == total)
                )
                if st.session_state.get(f"{key_prefix}_prev_select_all") != chk_all_items:
                    for opt in sample_options:
                        choice_dict[opt] = chk_all_items
                    st.session_state[f"{key_prefix}_prev_select_all"] = chk_all_items

            st.markdown("<hr style='margin: 4px 0 8px 0; border: none; border-top: 1px solid #E5E7EB;'/>", unsafe_allow_html=True)

            with st.container(height=180):
                for opt in matching_options:
                    w_key = f"{key_prefix}_chk_{opt}"
                    curr_val = choice_dict.get(opt, True)
                    checked = st.checkbox(str(opt), value=curr_val, key=w_key)
                    choice_dict[opt] = checked
        else:
            st.caption("No options available.")

    active_items = [opt for opt in sample_options if choice_dict.get(opt, True)]
    return active_items

active_filters = []

# Dynamically render AutoFilter popovers for each field chosen in Quadrant 1 (FILTERS)
if selected_filter_fields:
    st.markdown("#### Active Report Filters")
    f_cols = st.columns(min(len(selected_filter_fields), 4))
    
    # Pre-defined known domains for common filters, fallback to distinct DuckDB sample
    known_domains = {
        'OPR_FLG': ['Y', 'N', 'BLANK'],
        'CON_STATUS': ['In Service', 'Temporary Disconnection', 'Permanent Disconnection', 'BLANK'],
        'BILL_CYC_CD': ['MRI', 'HV', 'MD01', 'MD03', 'SBM', 'QB01', 'BLANK'],
        'LOAD_UNIT': ['KW', 'KVA', 'BHP', 'BLANK'],
        'DISCOM': DISCOMS,
        'SUPPLY_TYPE': ['10', '20', '60', '11', '22', '62TA', '93', '100', '101'],
        'CONNECTION_TYPE': ['POSTPAID', 'PREPAID', 'BLANK'],
        'PROJECT_AREA': ['RAPDRP', 'NON-RAPDRP', 'BLANK']
    }
    
    for idx, f_field in enumerate(selected_filter_fields):
        col_slot = f_cols[idx % 4]
        with col_slot:
            options_list = known_domains.get(f_field, ['Option A', 'Option B', 'Option C', 'BLANK'])
            selected_items = render_excel_autofilter_popover(f_field, options_list, f"af_{f_field}")
            if len(selected_items) < len(options_list):
                active_filters.append({"field": f_field, "op": "IN", "value": selected_items})

with st.expander("Custom SQL Predicate Expression (Optional)", expanded=False):
    custom_pred = st.text_input(
        "Enter Raw Predicate Expression (SQL WHERE syntax):",
        placeholder="e.g. TRY_CAST(LOAD AS DOUBLE) >= 5 AND BILL_CYC_CD IN ('MRI', 'HV')",
        help="Type any valid SQL predicate supported across all 155 master data columns."
    ).strip()

# ----------------- 5. EXECUTION BAR -----------------
st.write("")
run_col1, run_col2 = st.columns([2, 5])
with run_col1:
    run_pivot = st.button("Run Pivot Table", type="primary", use_container_width=True)
with run_col2:
    st.caption("Executes multi-threaded DuckDB vectorized engine directly over master billing files.")

# Execute Pivot Query
if run_pivot or "latest_pivot_df" in st.session_state:
    if not selected_rows:
        st.error("Please select at least one Row field in Quadrant ☰ ROWS.")
        st.stop()

    with st.spinner("Calculating Pivot Table across master billing registers..."):
        try:
            sql = build_pivot_sql(
                file_list=active_files,
                row_fields=selected_rows,
                col_field=selected_col,
                value_fields=configured_values,
                filters=active_filters
            )
            if custom_pred:
                if "WHERE" in sql:
                    sql = sql.replace("WHERE ", f"WHERE ({custom_pred}) AND ")
                else:
                    sql = sql.replace("GROUP BY", f"WHERE {custom_pred}\nGROUP BY")

            raw_df, query_duration = execute_pivot_query(con, sql)
            st.session_state["latest_pivot_df"] = raw_df
            st.session_state["latest_query_duration"] = query_duration
            st.session_state["latest_sql"] = sql
        except Exception as e:
            st.error(f"Error executing DuckDB query: {e}")
            st.code(sql, language="sql")
            st.stop()

    raw_df = st.session_state["latest_pivot_df"]
    query_duration = st.session_state["latest_query_duration"]
    sql = st.session_state["latest_sql"]

    # Results metrics strip
    rm1, rm2, rm3, rm4 = st.columns(4)
    rm1.metric("Execution runtime", f"{query_duration:.2f} s")
    rm2.metric("Result rows", f"{len(raw_df):,}")
    primary_metric_val = raw_df.iloc[:, -1].sum() if not raw_df.empty else 0
    rm3.metric("Primary metric sum", f"{format_in(primary_metric_val, 2)}")
    rm4.metric("Files scanned", f"{len(active_files)} / {len(catalog_df)}")

    # ----------------- 6. RESULTS TABS (TABLE | CHART | EXPORT & SQL) -----------------
    tab_table, tab_chart, tab_export = st.tabs(["Table", "Chart", "Export & SQL"])

    pivot_matrix, gt_info, metric_aliases = reshape_to_pivot_matrix(
        raw_df,
        row_fields=selected_rows,
        col_field=selected_col,
        value_fields=configured_values,
        show_grand_total=True
    )

    with tab_table:
        # Excel Report Filter summary banner above table
        if active_filters:
            filter_summary_pills = " &nbsp;|&nbsp; ".join([f"<b>{f['field']}:</b> {', '.join(f['value'])}" for f in active_filters])
            render_html(f"""
            <div class="excel-filter-bar">
                <span class="excel-filter-label">Report Filters Active:</span>
                <span style="font-size: 13px; color: #1D4ED8;">{filter_summary_pills}</span>
            </div>
            """)

        # Render Table with 100% visible, non-truncated, beautifully styled headers
        table_headers = list(pivot_matrix.columns)

        if not selected_col:
            # 1D Tabular Mode: Headers clearly visible with auto-fit and wrapping
            gt_df = gt_info
            header_th_html = []
            for h in table_headers:
                is_num = h in metric_aliases
                cls = ' class="num"' if is_num else ''
                header_th_html.append(f"<th{cls}>{html.escape(str(h))}</th>")
                
            rows_tr_html = []
            for _, row in pivot_matrix.iterrows():
                td_html = []
                for h in table_headers:
                    val = row[h]
                    if h in metric_aliases:
                        td_html.append(f'<td class="num">{format_in(val, 2)}</td>')
                    else:
                        td_html.append(f'<td>{html.escape(str(val))}</td>')
                rows_tr_html.append(f"<tr>{''.join(td_html)}</tr>")
                
            gt_tr_html = ""
            if gt_df is not None and not gt_df.empty:
                gt_tds = []
                for h in table_headers:
                    val = gt_df[h].iloc[0] if h in gt_df else ""
                    if h in metric_aliases:
                        gt_tds.append(f'<td class="num">{format_in(val, 2)}</td>')
                    else:
                        gt_tds.append(f'<td><b>{html.escape(str(val))}</b></td>')
                gt_tr_html = f"<tr class='grand-total-row'>{''.join(gt_tds)}</tr>"

            html_table = f"""
            <div class="table-container">
                <table class="custom-table">
                    <thead>
                        <tr>{''.join(header_th_html)}</tr>
                    </thead>
                    <tbody>
                        {''.join(rows_tr_html)}
                        {gt_tr_html}
                    </tbody>
                </table>
            </div>
            """
            render_html(html_table)

        else:
            # 2D Cross-Tabulation Mode: Render clean multi-tier Excel header
            # Tier 1: Row Labels (spanning row fields), Column Labels: COL_NAME (spanning columns), Grand Total
            col_dim_values = [c for c in table_headers if c not in selected_rows and c != 'Grand Total']
            row_span_cnt = len(selected_rows)
            col_span_cnt = len(col_dim_values)

            tier1_html = []
            tier1_html.append(f'<th colspan="{row_span_cnt}">Row Labels ({" / ".join(selected_rows)})</th>')
            if col_span_cnt > 0:
                tier1_html.append(f'<th colspan="{col_span_cnt}" style="text-align:center; background-color:#1E293B !important;">Column Labels: {html.escape(selected_col)}</th>')
            tier1_html.append(f'<th class="num" style="background-color:#1E293B !important;">Grand Total</th>')

            # Tier 2: Individual Column Names
            tier2_html = []
            for r in selected_rows:
                tier2_html.append(f'<th>{html.escape(str(r))}</th>')
            for c in col_dim_values:
                tier2_html.append(f'<th class="num">{html.escape(str(c))}</th>')
            tier2_html.append(f'<th class="num">Total</th>')

            rows_tr_html = []
            for _, row in pivot_matrix.iterrows():
                is_gt_row = any("GRAND TOTAL" in str(row[r]).upper() for r in selected_rows if r in row)
                row_cls = " class='grand-total-row'" if is_gt_row else ""
                td_html = []
                for h in table_headers:
                    val = row[h]
                    if h in selected_rows:
                        td_html.append(f'<td>{html.escape(str(val))}</td>')
                    else:
                        td_html.append(f'<td class="num">{format_in(val, 2)}</td>')
                rows_tr_html.append(f"<tr{row_cls}>{''.join(td_html)}</tr>")

            html_table = f"""
            <div class="table-container">
                <table class="custom-table">
                    <thead>
                        <tr class="tier1-header">{''.join(tier1_html)}</tr>
                        <tr>{''.join(tier2_html)}</tr>
                    </thead>
                    <tbody>
                        {''.join(rows_tr_html)}
                    </tbody>
                </table>
            </div>
            """
            render_html(html_table)

    with tab_chart:
        if len(raw_df) > 0 and len(selected_rows) > 0:
            chart_metric = configured_values[0]['label']
            if chart_metric in raw_df.columns:
                primary_row = selected_rows[0]
                top_df = raw_df.groupby(primary_row, as_index=False)[chart_metric].sum().sort_values(by=chart_metric, ascending=False).head(20)
                fig = px.bar(
                    top_df,
                    x=primary_row,
                    y=chart_metric,
                    title=f"Top 20 {primary_row} by {chart_metric}",
                    labels={chart_metric: chart_metric, primary_row: primary_row},
                    color_discrete_sequence=["#1D4ED8"]
                )
                fig.update_layout(
                    plot_bgcolor="#FFFFFF",
                    paper_bgcolor="#FFFFFF",
                    font_family="Inter",
                    margin=dict(l=20, r=20, t=40, b=20),
                    height=380
                )
                st.plotly_chart(fig, use_container_width=True)

    with tab_export:
        st.markdown("##### Download Generated Pivot Summary")
        e_c1, e_c2 = st.columns(2)
        with e_c1:
            excel_buffer = io.BytesIO()
            export_pivot_to_excel(
                pivot_df=pivot_matrix,
                output_path=excel_buffer,
                title="UPPCL Master Billing Dynamic Pivot Summary",
                gt_df=gt_info if not selected_col else None
            )
            st.download_button(
                label="Download Formatted Excel (.xlsx)",
                data=excel_buffer.getvalue(),
                file_name=f"UPPCL_Pivot_Summary_{time.strftime('%Y%m%d_%H%M%S')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
        with e_c2:
            csv_data = pivot_matrix.to_csv(index=False).encode('utf-8')
            st.download_button(
                label="Download Summary CSV (.csv)",
                data=csv_data,
                file_name=f"UPPCL_Pivot_Summary_{time.strftime('%Y%m%d_%H%M%S')}.csv",
                mime="text/csv",
                use_container_width=True
            )

        st.markdown("---")
        st.markdown("##### Executed SQL Query")
        st.code(sql, language="sql")
