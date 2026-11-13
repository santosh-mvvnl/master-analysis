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

# ----------------- STREAMLIT PAGE CONFIG -----------------
st.set_page_config(
    page_title="UPPCL Master Billing Dynamic Pivot Portal",
    page_icon="⚡",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ----------------- CUSTOM CSS FOR HIGH VISIBILITY & READABILITY -----------------
def render_html(raw_html: str):
    """Renders raw HTML safely without markdown code-block interception."""
    cleaned = "\n".join(line.strip() for line in raw_html.splitlines() if line.strip())
    st.html(cleaned)

render_html("""
<style>
    /* Global Typography & Palette */
    body, .stApp {
        font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif;
        color: #0f172a;
    }
    .block-container {
        padding-top: 1.5rem !important;
        padding-bottom: 3rem !important;
        max-width: 98% !important;
    }

    /* KPI Summary Cards */
    .kpi-card {
        background-color: #ffffff;
        border: 1px solid #e2e8f0;
        border-radius: 8px;
        padding: 14px 18px;
        box-shadow: 0 1px 3px rgba(0, 0, 0, 0.05);
        margin-bottom: 12px;
        min-height: 95px;
        display: flex;
        flex-direction: column;
        justify-content: center;
    }
    .kpi-title {
        font-size: 12px;
        font-weight: 700;
        color: #475569;
        text-transform: uppercase;
        letter-spacing: 0.5px;
        margin-bottom: 4px;
    }
    .kpi-value {
        font-size: 24px;
        font-weight: 800;
        color: #0f2b48;
        line-height: 1.2;
        font-variant-numeric: tabular-nums;
        white-space: nowrap;
    }
    .kpi-subtext {
        font-size: 11.5px;
        color: #64748b;
        font-weight: 500;
        margin-top: 4px;
    }

    /* Table Container with Smooth Native Scrolling */
    .table-container {
        width: 100%;
        max-height: 600px;
        overflow-x: auto;
        overflow-y: auto;
        border: 1px solid #cbd5e1;
        border-radius: 8px;
        box-shadow: 0 1px 3px rgba(0,0,0,0.06);
        background: #ffffff;
        margin-top: 10px;
        margin-bottom: 20px;
    }

    /* Custom Pivot Table */
    .custom-table {
        width: 100%;
        border-collapse: separate;
        border-spacing: 0;
        font-size: 13px;
        color: #1e293b;
        white-space: nowrap !important;
    }

    /* Sticky Dark Navy Table Header */
    .custom-table thead th {
        position: sticky;
        top: 0;
        background-color: #0f172a !important;
        color: #ffffff !important;
        font-weight: 700;
        text-align: left;
        padding: 10px 14px;
        border-bottom: 2px solid #334155;
        border-right: 1px solid #1e293b;
        z-index: 10;
        letter-spacing: 0.3px;
    }
    .custom-table thead th.num {
        text-align: right;
    }

    /* Table Rows */
    .custom-table tbody tr {
        transition: background-color 0.1s ease;
    }
    .custom-table tbody tr:nth-child(even) {
        background-color: #f8fafc;
    }
    .custom-table tbody tr:hover {
        background-color: #f1f5f9;
    }
    .custom-table td {
        padding: 8px 14px;
        border-bottom: 1px solid #e2e8f0;
        border-right: 1px solid #f1f5f9;
        vertical-align: middle;
    }
    .custom-table td.num {
        text-align: right;
        font-variant-numeric: tabular-nums;
        font-weight: 500;
    }

    /* Sticky Bold Grand Total Row */
    .custom-table tr.grand-total-row {
        position: sticky;
        bottom: 0;
        background-color: #e0f2fe !important;
        font-weight: 700 !important;
        color: #0369a1 !important;
        border-top: 2px solid #0284c7 !important;
        border-bottom: 2px solid #0284c7 !important;
        z-index: 9;
    }
    .custom-table tr.grand-total-row td {
        padding: 11px 14px;
        font-size: 13.5px;
        border-bottom: none;
    }

    /* Action Buttons */
    .stButton>button {
        border-radius: 6px;
        font-weight: 600;
    }
</style>
""")

# ----------------- CACHED FILE CATALOG & DUCKDB CON -----------------
@st.cache_data(show_spinner=False)
def load_catalog():
    r"""Scans and caches the 615 master billing files in D:\Master Data\102026."""
    return scan_master_files(MASTER_DATA_DIR)

catalog_df = load_catalog()

# Initialize DuckDB connection in session state
if "duckdb_con" not in st.session_state:
    con = get_duckdb_connection(threads=16, memory_limit="12GB")
    register_division_mapping(con, MAPPING_FILE_PATH)
    st.session_state["duckdb_con"] = con
else:
    con = st.session_state["duckdb_con"]

# ----------------- PORTAL HEADER -----------------
st.title("⚡ UPPCL Master Billing Dynamic Pivot Analytics Portal")
st.caption(
    "Dataset: **`D:\\Master Data\\102026`** (October 2026 Master Billing Register) | "
    "**615 Division Files** | **155 Master Columns Available for Dynamic Pivot Selection** | "
    "Strict Zero Synthetic Data Policy | Pure Authentic Source Portal Data"
)

# ----------------- SIDEBAR: SCOPE & FAST PRUNING -----------------
with st.sidebar:
    st.header("🎛️ Data Scope & Pruning")
    
    # 1. DISCOM Filter
    all_discoms = sorted(catalog_df["discom"].unique().tolist())
    selected_discoms = st.multiselect(
        "Select DISCOM(s):",
        options=all_discoms,
        default=all_discoms,
        help="Select one, several, or all 5 distribution utilities."
    )
    if not selected_discoms:
        selected_discoms = all_discoms

    # Filter catalog by selected DISCOMs
    filtered_catalog = catalog_df[catalog_df["discom"].isin(selected_discoms)]

    # 2. Division Code Filter (Optional Fast Pruning)
    all_divs = sorted(filtered_catalog["div_code"].unique().tolist())
    selected_divs = st.multiselect(
        "Filter Specific Division(s) [Optional]:",
        options=all_divs,
        default=[],
        placeholder="All divisions in scope...",
        help="Select specific divisions for instant sub-second turnaround."
    )
    if selected_divs:
        filtered_catalog = filtered_catalog[filtered_catalog["div_code"].isin(selected_divs)]

    target_files = filtered_catalog["filepath"].tolist()
    total_mb = filtered_catalog["size_mb"].sum()

    st.info(
        f"**Active Files in Scope:** {len(target_files)} files\n"
        f"**Compressed Size:** {total_mb:,.1f} MB across {len(selected_discoms)} DISCOM(s)"
    )

    # 3. Execution Sample Mode
    exec_mode = st.radio(
        "Query Processing Mode:",
        options=["⚡ Full Master Data (All Files in Scope)", "🚀 Fast Preview (First 5 Files Sample)"],
        index=0,
        help="Use Fast Preview for instantaneous sub-second experimentation with pivot configurations."
    )
    
    if "Fast Preview" in exec_mode:
        active_files = target_files[:min(5, len(target_files))]
    else:
        active_files = target_files

    st.markdown("---")
    st.markdown("#### 📚 Column Taxonomy Explorer")
    with st.expander("Explore All 155 Master Data Columns by Category", expanded=False):
        for cat_name, cat_cols in COLUMN_TAXONOMY.items():
            st.markdown(f"**{cat_name}** ({len(cat_cols)} columns):")
            st.caption(", ".join(cat_cols))
            st.markdown("<hr style='margin:4px 0;'/>", unsafe_allow_html=True)

# ----------------- MAIN PIVOT CONFIGURATION PANEL -----------------
st.markdown("### 📊 Excel Pivot Table Configuration")

# 1. Quick-Start Presets
p_cols = st.columns([3, 1])
with p_cols[0]:
    preset_choice = st.selectbox(
        "⚡ Choose a Quick-Start Pivot Preset (or build a custom pivot below):",
        options=["-- Custom Dynamic Pivot Table --"] + list(PIVOT_PRESETS.keys()),
        index=0
    )
with p_cols[1]:
    st.write("")
    st.write("")
    if st.button("🔄 Reset Configuration", use_container_width=True):
        st.session_state.clear()
        st.rerun()

# Apply Preset if chosen
if preset_choice != "-- Custom Dynamic Pivot Table --":
    preset_data = PIVOT_PRESETS[preset_choice]
    st.caption(f"💡 *{preset_data['description']}*")
    default_rows = [r for r in preset_data["rows"] if r in ALL_SELECTABLE_FIELDS]
    default_col = preset_data["column"]
    default_metrics = preset_data["values"]
else:
    default_rows = ['DISCOM', 'SUPPLY_TYPE']
    default_col = None
    default_metrics = [
        {'field': 'ACCT_ID', 'agg': 'COUNT (Records)', 'label': 'Total Consumers'},
        {'field': 'BILLED_AMOUNT', 'agg': 'SUM', 'label': 'Total Billed Amount (₹)'}
    ]

# 2. Pivot Table Field Chooser (Rows, Columns, Values)
with st.container():
    c_row, c_col = st.columns(2)

    with c_row:
        st.markdown("#### 1️⃣ Row Labels (Hierarchical Grouping)")
        selected_rows = st.multiselect(
            "Select Row Fields (Ordered Hierarchy):",
            options=ALL_SELECTABLE_FIELDS,
            default=default_rows,
            placeholder="Choose 1 or more fields to group rows...",
            help="Select one or multiple columns to build multi-level nested row groupings."
        )

    with c_col:
        st.markdown("#### 2️⃣ Column Labels (Cross-Tabulation)")
        col_options = ["None (Flat / Tabular View)"] + [f for f in ALL_SELECTABLE_FIELDS if f not in selected_rows]
        default_col_idx = 0
        if default_col and default_col in col_options:
            default_col_idx = col_options.index(default_col)
            
        selected_col_raw = st.selectbox(
            "Select Column Field (Optional):",
            options=col_options,
            index=default_col_idx,
            help="Select an optional dimension to create a 2D cross-tabulation pivot matrix."
        )
        selected_col = None if selected_col_raw.startswith("None") else selected_col_raw

    st.markdown("#### 3️⃣ Values & Metric Aggregations")
    st.caption("Add one or more values to summarize. Each value supports customizable aggregation functions.")

    # Number of metrics
    num_metrics = st.number_input(
        "Number of Value Metrics to Calculate:",
        min_value=1,
        max_value=6,
        value=len(default_metrics),
        step=1
    )

    configured_values = []
    v_cols = st.columns(num_metrics)

    for i in range(num_metrics):
        with v_cols[i]:
            st.markdown(f"**Metric #{i+1}**")
            d_field = default_metrics[i]['field'] if i < len(default_metrics) else 'BILLED_AMOUNT'
            d_agg = default_metrics[i]['agg'] if i < len(default_metrics) else 'SUM'
            d_lbl = default_metrics[i]['label'] if i < len(default_metrics) else f"Metric_{i+1}"

            # Field picker
            v_field = st.selectbox(
                f"Field #{i+1}:",
                options=ALL_SELECTABLE_FIELDS,
                index=ALL_SELECTABLE_FIELDS.index(d_field) if d_field in ALL_SELECTABLE_FIELDS else 0,
                key=f"val_field_{i}"
            )
            # Aggregation picker
            v_agg = st.selectbox(
                f"Aggregation #{i+1}:",
                options=AGGREGATION_FUNCTIONS,
                index=AGGREGATION_FUNCTIONS.index(d_agg) if d_agg in AGGREGATION_FUNCTIONS else 0,
                key=f"val_agg_{i}"
            )
            # Label
            v_label = st.text_input(
                f"Custom Label #{i+1}:",
                value=d_lbl,
                key=f"val_lbl_{i}"
            )
            configured_values.append({
                "field": v_field,
                "agg": v_agg,
                "label": v_label
            })

# ----------------- 4. CONTEXTUAL EXCEL AUTOFILTERS (RULE #7 & #12) -----------------
st.markdown("---")
st.markdown("#### 🔍 4️⃣ Contextual Excel AutoFilters & Predicates (Rule #7)")

def render_excel_autofilter_popover(label, sample_options, key_prefix):
    """
    Renders an openable popover filter with exact Excel AutoFilter mechanics:
    top search box, (Select All) / (Select All Search Results), Add current selection to filter.
    """
    choice_key = f"filter_choices_{key_prefix}"
    if choice_key not in st.session_state:
        st.session_state[choice_key] = {opt: True for opt in sample_options}
    
    choice_dict = st.session_state[choice_key]
    active_sel = [opt for opt in sample_options if choice_dict.get(opt, True)]
    total = len(sample_options)
    n_sel = len(active_sel)

    badge = f"All ({total})" if n_sel == total else (f"{n_sel}/{total}" if n_sel > 0 else "0 Selected")
    popover_label = f"{label}: {badge}"

    with st.popover(popover_label, use_container_width=True):
        st.markdown(f"**{label}**")
        if total > 0:
            search_query = st.text_input(
                "Search",
                key=f"{key_prefix}_search_input",
                placeholder="🔍 Search...",
                label_visibility="collapsed"
            ).strip()

            matching_options = [opt for opt in sample_options if search_query.lower() in str(opt).lower()] if search_query else sample_options

            if search_query:
                # Master Search Result Checkbox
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

            st.markdown("<hr style='margin: 4px 0 8px 0; border: none; border-top: 1px solid #e2e8f0;'/>", unsafe_allow_html=True)

            with st.container(height=200):
                for opt in matching_options:
                    w_key = f"{key_prefix}_chk_{opt}"
                    curr_val = choice_dict.get(opt, True)
                    checked = st.checkbox(str(opt), value=curr_val, key=w_key)
                    choice_dict[opt] = checked
        else:
            st.caption("No options available.")

    active_items = [opt for opt in sample_options if choice_dict.get(opt, True)]
    return active_items

# Common AutoFilter dimensions
af_c1, af_c2, af_c3, af_c4 = st.columns(4)

with af_c1:
    af_opr = render_excel_autofilter_popover(
        "Operational Flag (OPR_FLG)",
        ["Y", "N", "BLANK"],
        "af_opr"
    )

with af_c2:
    af_status = render_excel_autofilter_popover(
        "Connection Status (CON_STATUS)",
        ["In Service", "Temporary Disconnection", "Permanent Disconnection", "BLANK"],
        "af_status"
    )

with af_c3:
    af_cyc = render_excel_autofilter_popover(
        "Billing Cycle (BILL_CYC_CD)",
        ["MRI", "HV", "MD01", "MD03", "SBM", "QB01", "BLANK"],
        "af_cyc"
    )

with af_c4:
    af_load_unit = render_excel_autofilter_popover(
        "Load Unit (LOAD_UNIT)",
        ["KW", "KVA", "BHP", "BLANK"],
        "af_load_unit"
    )

# 5. Custom Predicate Builder
with st.expander("➕ Add Custom SQL Filter Predicates (Any of 155 Columns)", expanded=False):
    st.caption("Add targeted predicates on any column (e.g. `LOAD >= 5`, `ARREAR > 50000`, `SUPPLY_TYPE IN ('10', '20')`).")
    custom_pred = st.text_input(
        "Enter Raw Filter Expression (SQL WHERE syntax):",
        placeholder="e.g. TRY_CAST(LOAD AS DOUBLE) >= 5 AND BILL_CYC_CD IN ('MRI', 'HV')",
        help="Type any valid SQL predicate supported by DuckDB."
    ).strip()

# Assemble active filters
active_filters = []
if len(af_opr) < 3:
    active_filters.append({"field": "OPR_FLG", "op": "IN", "value": af_opr})
if len(af_status) < 4:
    active_filters.append({"field": "CON_STATUS", "op": "IN", "value": af_status})
if len(af_cyc) < 7:
    active_filters.append({"field": "BILL_CYC_CD", "op": "IN", "value": af_cyc})
if len(af_load_unit) < 4:
    active_filters.append({"field": "LOAD_UNIT", "op": "IN", "value": af_load_unit})

# ----------------- 5. PIVOT EXECUTION -----------------
st.markdown("---")
btn_col1, btn_col2 = st.columns([2, 5])
with btn_col1:
    run_pivot = st.button("⚡ Generate Pivot Table", type="primary", use_container_width=True)
with btn_col2:
    st.caption("Generates dynamic multi-dimensional aggregations directly across master data files via DuckDB.")

if run_pivot or "latest_pivot_df" in st.session_state:
    if not selected_rows:
        st.error("⚠️ Please select at least one Row Label field.")
        st.stop()

    # Build and execute SQL
    with st.spinner("Executing vectorized multi-threaded DuckDB query across master data..."):
        try:
            sql = build_pivot_sql(
                file_list=active_files,
                row_fields=selected_rows,
                col_field=selected_col,
                value_fields=configured_values,
                filters=active_filters
            )
            # Append custom raw predicate if provided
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
            st.error(f"❌ Error during DuckDB query execution: {e}")
            st.code(sql, language="sql")
            st.stop()

    raw_df = st.session_state["latest_pivot_df"]
    query_duration = st.session_state["latest_query_duration"]
    sql = st.session_state["latest_sql"]

    # ----------------- KPI CARDS -----------------
    st.markdown("#### 📈 Summary KPI Metrics")
    kpi_c1, kpi_c2, kpi_c3, kpi_c4 = st.columns(4)

    total_records_scanned = len(raw_df)
    primary_metric_col = raw_df.columns[-1]
    
    with kpi_c1:
        render_html(f"""
        <div class="kpi-card">
            <div class="kpi-title">Query Runtime</div>
            <div class="kpi-value">{query_duration:.2f} s</div>
            <div class="kpi-subtext">Multi-Threaded Vectorized Execution</div>
        </div>
        """)
        
    with kpi_c2:
        render_html(f"""
        <div class="kpi-card">
            <div class="kpi-title">Result Rows / Groups</div>
            <div class="kpi-value">{format_in(len(raw_df))}</div>
            <div class="kpi-subtext">Aggregated Summary Groups</div>
        </div>
        """)

    with kpi_c3:
        total_val1 = raw_df[configured_values[0]['label']].sum() if configured_values[0]['label'] in raw_df else raw_df.iloc[:, -1].sum()
        render_html(f"""
        <div class="kpi-card">
            <div class="kpi-title">{html.escape(configured_values[0]['label'])}</div>
            <div class="kpi-value" style="color: #0284c7;">{format_in(total_val1, 2)}</div>
            <div class="kpi-subtext">Sum Across In-Scope Records</div>
        </div>
        """)

    with kpi_c4:
        if len(configured_values) > 1:
            total_val2 = raw_df[configured_values[1]['label']].sum() if configured_values[1]['label'] in raw_df else 0
            val2_title = html.escape(configured_values[1]['label'])
            val2_disp = format_in(total_val2, 2)
        else:
            val2_title = "Files Scanned"
            val2_disp = f"{len(active_files)} / {len(catalog_df)}"
        render_html(f"""
        <div class="kpi-card">
            <div class="kpi-title">{val2_title}</div>
            <div class="kpi-value" style="color: #059669;">{val2_disp}</div>
            <div class="kpi-subtext">Active Master Register Scope</div>
        </div>
        """)

    # ----------------- RESHAPED PIVOT TABLE RENDERING -----------------
    st.markdown("#### 📋 Pivot Table Summary Matrix")
    
    pivot_matrix, gt_info, metric_aliases = reshape_to_pivot_matrix(
        raw_df,
        row_fields=selected_rows,
        col_field=selected_col,
        value_fields=configured_values,
        show_grand_total=True
    )

    if not selected_col:
        # Flat / Tabular summary rendering with sticky Grand Total
        gt_df = gt_info
        table_headers = list(pivot_matrix.columns)
        
        # Build HTML table with Indian Number Formatting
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
        # 2D Cross-Tabulation Matrix
        st.write("2D Cross-Tabulation View:")
        st.dataframe(pivot_matrix, use_container_width=True)

    # ----------------- EXPORT TOOLBAR -----------------
    st.markdown("---")
    exp_c1, exp_c2, exp_c3 = st.columns(3)

    with exp_c1:
        # Native styled Excel export (.xlsx)
        excel_buffer = io.BytesIO()
        export_pivot_to_excel(
            pivot_df=raw_df,
            output_path=excel_buffer,
            title="UPPCL Master Billing Dynamic Pivot Summary",
            gt_df=gt_info if not selected_col else None
        )
        st.download_button(
            label="📥 Download Formatted Excel (.xlsx)",
            data=excel_buffer.getvalue(),
            file_name=f"UPPCL_Pivot_Summary_{time.strftime('%Y%m%d_%H%M%S')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )

    with exp_c2:
        # CSV Export
        csv_data = raw_df.to_csv(index=False).encode('utf-8')
        st.download_button(
            label="📄 Download Summary CSV (.csv)",
            data=csv_data,
            file_name=f"UPPCL_Pivot_Summary_{time.strftime('%Y%m%d_%H%M%S')}.csv",
            mime="text/csv",
            use_container_width=True
        )

    with exp_c3:
        with st.popover("🔍 View DuckDB SQL Query", use_container_width=True):
            st.markdown("##### Executed Vectorized SQL:")
            st.code(sql, language="sql")

    # ----------------- INTERACTIVE CHART VIEW -----------------
    if len(raw_df) > 0 and len(selected_rows) > 0:
        with st.expander("📊 Interactive Visual Chart", expanded=False):
            chart_metric = configured_values[0]['label']
            if chart_metric in raw_df.columns:
                primary_row = selected_rows[0]
                top_df = raw_df.groupby(primary_row, as_index=False)[chart_metric].sum().sort_values(by=chart_metric, ascending=False).head(25)
                fig = px.bar(
                    top_df,
                    x=primary_row,
                    y=chart_metric,
                    title=f"Top 25 {primary_row} by {chart_metric}",
                    labels={chart_metric: chart_metric, primary_row: primary_row},
                    color_discrete_sequence=["#0284c7"]
                )
                fig.update_layout(margin=dict(l=20, r=20, t=40, b=20), height=380)
                st.plotly_chart(fig, use_container_width=True)
