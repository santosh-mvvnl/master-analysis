r"""
UPPCL Master Billing Dynamic Pivot Analytics Portal.

Complies with Universal Global Rules:
  - Rule #4:  Pure authentic portal data (zero synthetic/placeholder values)
  - Rule #6:  1:1 summary-to-detail count parity validation & drill-down export
  - Rule #7:  Excel AutoFilter semantics (search unchecked, Add-to-filter, committed base)
  - Rule #8:  Centralized Indian number formatting (`format_in`)
  - Rule #9:  Config-driven paths/settings, dynamic schema discovery, parameterized SQL
  - Rule #12: Cached server-side DuckDB independent-exclusion cascading filters
  - Rule #13.9: Tiered export (native DuckDB COPY CSV/CSV.GZ, styled/streaming Excel)
  - Rule #14: DuckDB as default analytical database engine
"""

from __future__ import annotations

from dataclasses import replace as dc_replace
import html
import io
import json
import os
import re
import tempfile
import time
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

import pandas as pd
import plotly.express as px
import streamlit as st

from analytics_extras import (
    append_audit_sheet_to_xlsx,
    append_query_history,
    apply_derived_kpis,
    delete_query_preset,
    estimate_csv_download_mb,
    load_saved_queries,
    run_data_quality_audit,
    run_mom_comparison,
    save_query_preset,
    write_export_audit_json,
)
from config import CONFIG, compute_dynamic_resources
from download_server import register_download_link
from parquet_cache import (
    MODE_BUILD,
    MODE_LABELS,
    MODE_NONE,
    MODE_USE,
    build_or_refresh_parquet_cache,
    inspect_cache_status,
    resolve_active_file_list,
    resolve_parquet_dir,
)
from nl_query_builder import (
    EXAMPLE_NL_PROMPTS,
    format_editable_sql,
    parse_sql_to_pivot_spec,
    suggest_sql_corrections,
)
from sql_agent import (
    BRAIN_LABEL_MAP,
    BRAIN_OPTIONS,
    AgentSessionState,
    repair_sql_after_error,
    resolve_brain_status,
    run_agent_turn,
    sample_column_formats,
    test_llm_connection,
)
from pipeline.ui_panel import render_billing_workflow_panel
from duckdb_pivot_engine import (
    build_detail_sql,
    build_pivot_sql,
    compute_files_signature,
    configure_logging,
    count_matching_rows,
    _is_schema_mismatch_error,
    derive_dataset_label,
    execute_pivot_batched,
    export_pivot_to_excel,
    export_query_to_csv_native,
    export_query_to_excel_streaming,
    filter_nonempty_files,
    format_filter_chip,
    format_in,
    format_metric_value,
    get_active_duckdb_settings,
    get_distinct_filter_values,
    get_duckdb_connection,
    inline_sql_params,
    is_count_metric,
    normalize_value_specs,
    pick_file_dialog,
    pick_folder_dialog,
    register_division_mapping,
    register_master_data_view,
    reshape_to_pivot_matrix,
    scan_master_files,
    select_export_format,
    validate_custom_predicate,
    validate_mapping_file,
    validate_source_folder,
    verify_count_parity,
)
from master_schema import (
    AGGREGATION_FUNCTIONS,
    PIVOT_PRESETS,
    build_selectable_fields,
    build_taxonomy,
    discover_master_columns,
    make_value_label,
)

logger = configure_logging()

# ----------------- PAGE CONFIGURATION -----------------
st.set_page_config(
    page_title="UPPCL Billing Analytics",
    layout="wide",
    initial_sidebar_state="expanded",
)


def render_html(raw_html: str) -> None:
    """Renders raw HTML cleanly without markdown code-block interception."""
    cleaned = "\n".join(line.strip() for line in raw_html.splitlines() if line.strip())
    st.html(cleaned)


st.markdown(
    """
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
h1 { font-size: 1.6rem !important; font-weight: 700 !important; color: #0F172A !important; margin-bottom: 0.2rem !important; letter-spacing: -0.02em !important; }
h2 { font-size: 1.25rem !important; font-weight: 700 !important; }
h3 { font-size: 1.05rem !important; font-weight: 600 !important; color: #1E293B !important; }
h4 { font-size: 0.95rem !important; font-weight: 600 !important; color: #334155 !important; }

div[data-testid="stVerticalBlockBorderWrapper"] {
    background: #FFFFFF !important;
    border: 1px solid #E5E7EB !important;
    border-radius: 12px !important;
    box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04) !important;
    padding: 0.9rem 1rem !important;
    margin-bottom: 0.75rem !important;
}
div[data-testid="stMetric"] {
    background: #FFFFFF !important;
    border: 1px solid #E5E7EB !important;
    border-radius: 12px !important;
    padding: 12px 18px !important;
    box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04) !important;
}
div[data-testid="stMetric"] label {
    font-size: 0.78rem !important;
    font-weight: 600 !important;
    color: #64748B !important;
    text-transform: uppercase !important;
    letter-spacing: 0.04em !important;
}
div[data-testid="stMetric"] div[data-testid="stMetricValue"] {
    font-size: 1.55rem !important;
    font-weight: 700 !important;
    color: #0F172A !important;
    font-variant-numeric: tabular-nums !important;
}
span[data-baseweb="tag"] {
    background: #E0E7FF !important;
    color: #1D4ED8 !important;
    border-radius: 6px !important;
    font-weight: 500 !important;
    font-size: 12.5px !important;
    padding: 2px 8px !important;
    border: 1px solid #C7D2FE !important;
}
section[data-testid="stSidebar"] {
    background: #FFFFFF !important;
    border-right: 1px solid #E5E7EB !important;
}
.stButton > button {
    border-radius: 8px !important;
    font-weight: 600 !important;
    font-size: 0.9rem !important;
    padding: 0.45rem 1rem !important;
}
button[kind="primary"] {
    background-color: #1D4ED8 !important;
    color: #FFFFFF !important;
    border: none !important;
}
button[kind="primary"]:hover { background-color: #1E40AF !important; }

.quadrant-badge {
    display: inline-flex;
    width: 22px;
    height: 22px;
    border-radius: 6px;
    background-color: #1D4ED8;
    color: #FFFFFF;
    font-size: 11.5px;
    font-weight: 700;
    align-items: center;
    justify-content: center;
    margin-right: 8px;
    vertical-align: middle;
}
.quadrant-badge.amber { background-color: #F59E0B; color: #0F172A; }

.excel-filter-bar {
    display: flex;
    flex-wrap: wrap;
    gap: 8px;
    padding: 10px 14px;
    background: #F8FAFC;
    border: 1px solid #E2E8F0;
    border-radius: 8px;
    margin-bottom: 10px;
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
.parity-badge-ok {
    display: inline-block;
    padding: 3px 10px;
    border-radius: 9999px;
    font-size: 12px;
    font-weight: 600;
    background: #DCFCE7;
    color: #166534;
    border: 1px solid #86EFAC;
}
.parity-badge-warn {
    display: inline-block;
    padding: 3px 10px;
    border-radius: 9999px;
    font-size: 12px;
    font-weight: 600;
    background: #FEE2E2;
    color: #991B1B;
    border: 1px solid #FCA5A5;
}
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
    margin-bottom: 14px;
}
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
    letter-spacing: 0.2px;
    white-space: normal !important;
    word-wrap: break-word !important;
    min-width: 135px !important;
    line-height: 1.35 !important;
}
.custom-table thead th.num { text-align: right !important; }
.custom-table thead tr.tier1-header th {
    background-color: #1E293B !important;
    border-bottom: 1px solid #334155 !important;
    text-align: center;
    font-size: 12.5px !important;
    padding: 8px 12px !important;
}
.custom-table tbody tr:nth-child(even) { background-color: #F8FAFC; }
.custom-table tbody tr:hover { background-color: #F1F5F9; }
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
    padding: 11px 16px;
    font-size: 14px;
    border-bottom: none;
}
a.tbl-link {
    color: #1D4ED8 !important;
    text-decoration: underline !important;
    text-underline-offset: 2px;
    font-weight: 600;
}
a.tbl-link:hover { color: #1E3A8A !important; }
a.tbl-link-gt {
    color: #0369A1 !important;
    text-decoration: underline !important;
    text-underline-offset: 2px;
    font-weight: 700;
}
</style>
""",
    unsafe_allow_html=True,
)


# ----------------- CACHED CATALOG, SCHEMA & DUCKDB CONNECTION -----------------
@st.cache_data(show_spinner=False)
def load_catalog(master_dir: str, glob_pattern: str) -> pd.DataFrame:
    return scan_master_files(master_dir, glob_pattern)


@st.cache_data(show_spinner=False)
def load_source_schema(sample_file: str, sample_mtime: float) -> Tuple[List[str], bool]:
    return discover_master_columns(sample_file)


@st.cache_data(show_spinner=False, max_entries=128)
def cached_distinct_values(
    files_sig: str,
    file_tuple: Tuple[str, ...],
    mapping_path: str,
    target_field: str,
    other_filters_json: str,
    custom_predicate: str,
    case_insensitive: bool = False,
) -> List[str]:
    """Cached server-side DuckDB distinct lookup with independent exclusion (Rule #12)."""
    other_filters = json.loads(other_filters_json) if other_filters_json else []
    eff_cfg = dc_replace(CONFIG, case_insensitive_filters=bool(case_insensitive))
    con_local = get_duckdb_connection(db_path=":memory:")
    try:
        if mapping_path:
            register_division_mapping(con_local, mapping_path, config=eff_cfg)
        else:
            con_local.execute(
                "CREATE OR REPLACE TABLE div_map "
                "(DIV_CODE VARCHAR, DIVISION_NAME VARCHAR, CIRCLE_NAME VARCHAR, ZONE_NAME VARCHAR, DISCOM VARCHAR, DISTRICT VARCHAR)"
            )
        return get_distinct_filter_values(
            con_local,
            list(file_tuple),
            target_field=target_field,
            active_filters=other_filters,
            custom_predicate=custom_predicate,
            config=eff_cfg,
        )
    finally:
        con_local.close()


# ----------------- RULE #15: MANDATORY INTERACTIVE DATA SOURCE SELECTION -----------------
def _clear_loaded_data_state() -> None:
    for k in (
        "latest_pivot_df",
        "latest_query_duration",
        "latest_sql",
        "latest_params",
        "latest_query_sig",
        "latest_snapshot",
        "nl_result",
        "nl_sql_editor",
        "pending_nl_sql_editor",
        "pending_pivot_sync",
        "dq_audit_result",
        "mom_result",
        "sql_agent_state",
    ):
        st.session_state.pop(k, None)


def _init_source_picker_ui() -> None:
    st.session_state.setdefault("src_folder_input", "")
    st.session_state.setdefault("src_mapping_input", "")
    st.session_state.setdefault("src_skip_mapping", False)
    st.session_state.setdefault("src_picker_notice", "")


def _render_source_selector_controls(key_ns: str) -> None:
    """Renders folder/file browse buttons + path inputs + confirmation button (Rule #15)."""
    _init_source_picker_ui()

    st.markdown("**1. Master Data Folder (Required)**")
    st.caption(f"Suggested path (not auto-loaded): `{CONFIG.master_data_dir}`")
    fc1, fc2 = st.columns([3, 1])
    with fc1:
        st.text_input(
            "Master data folder path",
            key=f"src_folder_widget_{key_ns}",
            value=st.session_state["src_folder_input"],
            placeholder="Browse or paste master data folder path...",
            label_visibility="collapsed",
        )
        st.session_state["src_folder_input"] = st.session_state[f"src_folder_widget_{key_ns}"]
    with fc2:
        if st.button("Browse Folder", key=f"btn_browse_dir_{key_ns}", use_container_width=True):
            picked = pick_folder_dialog(
                "Select Master Data Folder",
                initial_dir=st.session_state["src_folder_input"] or CONFIG.master_data_dir,
            )
            if picked is None:
                st.session_state["src_picker_notice"] = (
                    "Native folder dialog unavailable in this environment. Please paste the folder path manually."
                )
            elif picked:
                st.session_state["src_folder_input"] = picked
                st.session_state["src_picker_notice"] = ""
            else:
                st.session_state["src_picker_notice"] = "Folder selection cancelled. No data was imported."
            st.rerun()

    st.markdown("**2. Division Mapping Workbook (Optional Reference)**")
    st.caption(f"Suggested file (not auto-loaded): `{CONFIG.mapping_file_path}`")
    skip_map = st.checkbox(
        "Skip division mapping (use raw columns only)",
        value=bool(st.session_state["src_skip_mapping"]),
        key=f"chk_skip_map_{key_ns}",
    )
    st.session_state["src_skip_mapping"] = skip_map

    if not skip_map:
        mc1, mc2 = st.columns([3, 1])
        with mc1:
            st.text_input(
                "Division mapping file path",
                key=f"src_map_widget_{key_ns}",
                value=st.session_state["src_mapping_input"],
                placeholder="Browse or paste .xlsx mapping workbook path...",
                label_visibility="collapsed",
            )
            st.session_state["src_mapping_input"] = st.session_state[f"src_map_widget_{key_ns}"]
        with mc2:
            if st.button("Browse File", key=f"btn_browse_map_{key_ns}", use_container_width=True):
                picked_f = pick_file_dialog(
                    "Select Division Mapping Workbook",
                    initial_dir=st.session_state["src_mapping_input"] or CONFIG.mapping_file_path,
                )
                if picked_f is None:
                    st.session_state["src_picker_notice"] = (
                        "Native file dialog unavailable in this environment. Please paste the file path manually."
                    )
                elif picked_f:
                    st.session_state["src_mapping_input"] = picked_f
                    st.session_state["src_picker_notice"] = ""
                else:
                    st.session_state["src_picker_notice"] = "Mapping file selection cancelled."
                st.rerun()

    if st.session_state.get("src_picker_notice"):
        st.info(st.session_state["src_picker_notice"])

    if st.button("Confirm & Load Data Sources", key=f"btn_confirm_src_{key_ns}", type="primary", use_container_width=True):
        folder_raw = st.session_state["src_folder_input"].strip().strip('"').strip("'")
        ok_dir, err_dir, preview_df = validate_source_folder(folder_raw, CONFIG.file_glob_pattern)
        if not ok_dir:
            st.error(err_dir)
            return

        map_raw = ""
        if not st.session_state["src_skip_mapping"]:
            map_raw = st.session_state["src_mapping_input"].strip().strip('"').strip("'")
            ok_map, err_map = validate_mapping_file(map_raw)
            if not ok_map:
                st.error(err_map)
                return

        _clear_loaded_data_state()
        for _pk in ("confirmed_parquet_mode", "confirmed_cache_report", "parquet_gate_notice", "parquet_needs_confirm_refresh"):
            st.session_state.pop(_pk, None)
        st.session_state["confirmed_data_dir"] = folder_raw
        st.session_state["confirmed_mapping_path"] = map_raw
        st.session_state["confirmed_skip_mapping"] = bool(st.session_state["src_skip_mapping"])
        st.session_state["confirmed_catalog_df"] = preview_df
        st.session_state["src_picker_notice"] = ""
        st.session_state["duckdb_con_ver"] = 0  # Force fresh div_map registration
        st.rerun()


# Render header before source gate so user sees polished UI immediately
h_col1, h_col2 = st.columns([3, 1])
with h_col1:
    render_html(
        """
        <div style="display:flex; align-items:center; gap:10px; margin-bottom:4px;">
            <svg width="24" height="24" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M13 2L3 14H12L11 22L21 10H12L13 2Z" stroke="#1D4ED8" stroke-width="2.2"
                      stroke-linecap="round" stroke-linejoin="round" fill="#E0E7FF"/>
            </svg>
            <span style="font-size:1.55rem; font-weight:700; color:#0F172A; letter-spacing:-0.02em;">
                UPPCL Billing Analytics
            </span>
        </div>
        """
    )
dynamic_period_label = derive_dataset_label(st.session_state.get("confirmed_data_dir", ""))

with h_col2:
    render_html(
        f"""
        <div style="display:flex; justify-content:flex-end; align-items:center; gap:8px; margin-top:4px;">
            <span style="background:#EFF6FF; color:#1D4ED8; font-weight:600; font-size:12px;
                         padding:4px 12px; border-radius:9999px; border:1px solid #BFDBFE;">
                {html.escape(dynamic_period_label)}
            </span>
        </div>
        """
    )

# Gate: Do NOT silently scan or import any hard-coded path (Rule #15.1)
if "confirmed_data_dir" not in st.session_state:
    st.markdown("### Select Data Sources to Begin (Rule #15)")
    st.caption(
        "No folder or file is imported automatically. Please select your master data folder "
        "and optional division mapping workbook, then click **Confirm & Load Data Sources**."
    )
    with st.container(border=True):
        _render_source_selector_controls("main")
    st.stop()

active_data_dir: str = st.session_state["confirmed_data_dir"]
active_mapping_path: str = st.session_state.get("confirmed_mapping_path", "")
catalog_df: pd.DataFrame = st.session_state["confirmed_catalog_df"]

if "duckdb_con" not in st.session_state or st.session_state.get("duckdb_con_ver") != 2:
    if "duckdb_con" in st.session_state:
        try:
            st.session_state["duckdb_con"].close()
        except Exception:
            pass
    con = get_duckdb_connection(db_path=":memory:")
    mapping_count = register_division_mapping(con, active_mapping_path, config=CONFIG) if active_mapping_path else 0
    if not active_mapping_path:
        con.execute(
            "CREATE OR REPLACE TABLE div_map "
            "(DIV_CODE VARCHAR, DIVISION_NAME VARCHAR, CIRCLE_NAME VARCHAR, ZONE_NAME VARCHAR, DISCOM VARCHAR, DISTRICT VARCHAR)"
        )
    st.session_state["duckdb_con"] = con
    st.session_state["duckdb_con_ver"] = 2
    st.session_state["mapping_count"] = mapping_count
else:
    con = st.session_state["duckdb_con"]
    mapping_count = st.session_state.get("mapping_count", 0)

# Rule #15.2: Mandatory 3-option Parquet Usage Selection immediately after source confirmation
if "confirmed_parquet_mode" not in st.session_state:
    st.markdown("### Select Parquet Processing Mode (Rule #15)")
    _all_src_files = catalog_df["filepath"].tolist()
    _pq_preview = inspect_cache_status(
        active_data_dir,
        _all_src_files,
        con=con,
        verify_sha256=False,
        deep_validate_parquet=False,
    )
    _src_mb = _pq_preview.total_source_bytes / (1024 * 1024)
    _pq_mb = _pq_preview.total_parquet_bytes / (1024 * 1024)
    _free_gib = _pq_preview.free_disk_bytes / (1024 ** 3)

    with st.container(border=True):
        st.caption(
            f"**Selected source:** `{active_data_dir}` &nbsp;|&nbsp; "
            f"**Files:** {format_in(_pq_preview.total_source_files)} ({format_in(_src_mb, 2)} MB) &nbsp;|&nbsp; "
            f"**Parquet folder:** `{_pq_preview.parquet_dir}` &nbsp;|&nbsp; "
            f"**Free disk:** {format_in(_free_gib, 1)} GiB"
        )
        if _pq_preview.parquet_dir_exists:
            st.caption(
                f"**Existing cache:** {format_in(len(_pq_preview.valid_files))} valid | "
                f"{format_in(len(_pq_preview.new_files))} new | "
                f"{format_in(len(_pq_preview.modified_files))} modified | "
                f"{format_in(len(_pq_preview.missing_parquet_files))} missing | "
                f"{format_in(len(_pq_preview.empty_source_files))} empty | "
                f"Cache size: {format_in(_pq_mb, 2)} MB"
            )
        else:
            st.caption("**Existing cache:** No `Parquet/` folder exists yet inside the selected source directory.")

        _pq_choice = st.radio(
            "Choose how DuckDB should process the selected source data:",
            options=[MODE_NONE, MODE_BUILD, MODE_USE],
            index=0,  # Option 1 is first and default-highlighted (never auto-selected)
            format_func=lambda m: MODE_LABELS[m],
            key="pq_mode_radio",
        )
        st.caption(
            "- **Option 1** runs directly on original CSV/CSV.GZ files without creating or using `Parquet/`.\n"
            "- **Option 2** creates/incrementally refreshes ZSTD Parquet files inside `<source_dir>/Parquet/` (original files stay untouched).\n"
            "- **Option 3** strictly validates and uses the existing `<source_dir>/Parquet/` cache (never silently falls back to Option 1)."
        )
        if st.session_state.get("parquet_gate_notice"):
            st.warning(st.session_state["parquet_gate_notice"])

        pb1, pb2, pb3 = st.columns([2, 2, 1.2])
        with pb1:
            _confirm_pq = st.button("Confirm Processing Mode", key="btn_confirm_pq", type="primary", use_container_width=True)
        with pb2:
            _do_refresh_confirm = False
            if st.session_state.get("parquet_needs_confirm_refresh"):
                _do_refresh_confirm = st.button("Refresh Affected Parquet Files", key="btn_refresh_affected_pq", use_container_width=True)
        with pb3:
            if st.button("Cancel", key="btn_cancel_pq", use_container_width=True):
                _clear_loaded_data_state()
                for _ck in ("confirmed_data_dir", "confirmed_mapping_path", "confirmed_skip_mapping", "confirmed_catalog_df", "parquet_gate_notice", "parquet_needs_confirm_refresh"):
                    st.session_state.pop(_ck, None)
                st.rerun()

        if _confirm_pq or _do_refresh_confirm:
            _eff_mode = MODE_BUILD if _do_refresh_confirm else _pq_choice
            if _eff_mode == MODE_NONE:
                st.session_state["confirmed_parquet_mode"] = MODE_NONE
                st.session_state["confirmed_cache_report"] = _pq_preview
                st.session_state.pop("parquet_gate_notice", None)
                st.session_state.pop("parquet_needs_confirm_refresh", None)
                st.rerun()
            elif _eff_mode == MODE_BUILD:
                _pq_prog = st.progress(0.0, text="Preparing incremental Parquet conversion...")
                try:
                    def _on_pq_prog(done: int, total: int, fname: str) -> None:
                        _pq_prog.progress(min(1.0, done / max(1, total)), text=f"Converting {format_in(done)}/{format_in(total)}: {fname}")

                    _updated_rep, _pq_stats = build_or_refresh_parquet_cache(
                        con=con,
                        source_dir=active_data_dir,
                        source_files=_all_src_files,
                        compression=CONFIG.parquet_compression,
                        verify_sha256=CONFIG.parquet_verify_sha256,
                        progress_callback=_on_pq_prog,
                    )
                    _pq_prog.empty()
                    if _pq_stats["failed_files"]:
                        st.error(
                            f"{len(_pq_stats['failed_files'])} file(s) failed conversion; original source files were kept untouched. "
                            f"First error: {_pq_stats['failed_files'][0][1]}"
                        )
                    else:
                        st.session_state["confirmed_parquet_mode"] = MODE_BUILD
                        st.session_state["confirmed_cache_report"] = _updated_rep
                        st.session_state["last_parquet_stats"] = _pq_stats
                        st.session_state.pop("parquet_gate_notice", None)
                        st.session_state.pop("parquet_needs_confirm_refresh", None)
                        st.rerun()
                except Exception as exc:
                    _pq_prog.empty()
                    st.error(f"Parquet cache build failed: {exc}")
            elif _eff_mode == MODE_USE:
                _deep_rep = inspect_cache_status(
                    active_data_dir,
                    _all_src_files,
                    con=con,
                    verify_sha256=CONFIG.parquet_verify_sha256,
                    deep_validate_parquet=True,
                )
                if _deep_rep.is_ready_for_use:
                    st.session_state["confirmed_parquet_mode"] = MODE_USE
                    st.session_state["confirmed_cache_report"] = _deep_rep
                    st.session_state.pop("parquet_gate_notice", None)
                    st.session_state.pop("parquet_needs_confirm_refresh", None)
                    st.rerun()
                else:
                    st.session_state["parquet_needs_confirm_refresh"] = True
                    st.session_state["parquet_gate_notice"] = (
                        "Existing Parquet cache is incomplete, outdated, or corrupted: "
                        + " | ".join(_deep_rep.issues[:5])
                        + ". Click **Refresh Affected Parquet Files** to repair it, choose **Option 1** explicitly, or click **Cancel**."
                    )
                    st.rerun()
    st.stop()

active_parquet_mode: str = st.session_state["confirmed_parquet_mode"]
active_cache_report = st.session_state.get("confirmed_cache_report")
_src_to_pq_map: Dict[str, str] = active_cache_report.source_to_parquet if active_cache_report else {}

# Dynamic source schema discovery (Rule #9)
if active_parquet_mode != MODE_NONE and active_cache_report and active_cache_report.active_parquet_files:
    _s_fp = active_cache_report.active_parquet_files[0]
    source_cols, schema_discovered = load_source_schema(_s_fp, float(os.path.getmtime(_s_fp)))
elif not catalog_df.empty:
    sample_row = catalog_df.iloc[0]
    source_cols, schema_discovered = load_source_schema(
        str(sample_row["filepath"]),
        float(sample_row["mtime"]),
    )
else:
    source_cols, schema_discovered = discover_master_columns("", con=con)

ALL_SELECTABLE_FIELDS = build_selectable_fields(source_cols)
ACTIVE_TAXONOMY = build_taxonomy(ALL_SELECTABLE_FIELDS)


# ----------------- RULE #7 EXCEL AUTOFILTER STATE HELPERS -----------------
def _init_filter_choices(key_prefix: str, all_options: Sequence[str]) -> Dict[str, bool]:
    state_key = f"af_choices_{key_prefix}"
    existing = st.session_state.get(state_key, {})
    merged = {opt: bool(existing.get(opt, True)) for opt in all_options}
    st.session_state[state_key] = merged
    return merged


def _on_af_checkbox_toggle(
    key_prefix: str,
    opt: str,
    is_searching: bool,
    available_options: Sequence[str],
    matching_options: Sequence[str],
) -> None:
    choice_dict = st.session_state[f"af_choices_{key_prefix}"]
    val = bool(st.session_state.get(f"{key_prefix}_chk_{opt}", False))
    add_to_curr = bool(st.session_state.get(f"{key_prefix}_chk_add_to_filter", False))
    committed = st.session_state.get(f"{key_prefix}_committed_base", set())

    if is_searching:
        selected_in_search = {
            o for o in matching_options
            if (bool(st.session_state.get(f"{key_prefix}_chk_{o}", False)) if o != opt else val)
        }
        if not add_to_curr:
            for o in available_options:
                choice_dict[o] = o in selected_in_search
        else:
            for o in available_options:
                choice_dict[o] = (o in committed) or (o in selected_in_search)
        st.session_state[f"{key_prefix}_chk_all_results"] = (
            len(selected_in_search) == len(matching_options) and len(matching_options) > 0
        )
    else:
        choice_dict[opt] = val


def _on_af_toggle_select_all(key_prefix: str, available_options: Sequence[str]) -> None:
    new_val = bool(st.session_state.get(f"{key_prefix}_chk_select_all", True))
    choice_dict = st.session_state[f"af_choices_{key_prefix}"]
    for opt in available_options:
        choice_dict[opt] = new_val
        st.session_state[f"{key_prefix}_chk_{opt}"] = new_val


def _on_af_toggle_search_results(
    key_prefix: str,
    matching_options: Sequence[str],
    available_options: Sequence[str],
) -> None:
    new_val = bool(st.session_state.get(f"{key_prefix}_chk_all_results", False))
    add_to_curr = bool(st.session_state.get(f"{key_prefix}_chk_add_to_filter", False))
    choice_dict = st.session_state[f"af_choices_{key_prefix}"]
    committed = st.session_state.get(f"{key_prefix}_committed_base", set())
    for opt in matching_options:
        st.session_state[f"{key_prefix}_chk_{opt}"] = new_val
    if new_val:
        for opt in available_options:
            choice_dict[opt] = (opt in committed or opt in matching_options) if add_to_curr else (opt in matching_options)
    else:
        for opt in available_options:
            choice_dict[opt] = (opt in committed and opt not in matching_options) if add_to_curr else False


def _on_af_toggle_add_to_filter(
    key_prefix: str,
    matching_options: Sequence[str],
    available_options: Sequence[str],
) -> None:
    add_to_curr = bool(st.session_state.get(f"{key_prefix}_chk_add_to_filter", False))
    choice_dict = st.session_state[f"af_choices_{key_prefix}"]
    committed = st.session_state.get(f"{key_prefix}_committed_base", set())
    chk_all = bool(st.session_state.get(f"{key_prefix}_chk_all_results", False))
    selected_in_search = set(matching_options) if chk_all else {
        opt for opt in matching_options if st.session_state.get(f"{key_prefix}_chk_{opt}", False)
    }
    for opt in available_options:
        choice_dict[opt] = (opt in committed or opt in selected_in_search) if add_to_curr else (opt in selected_in_search)


def render_excel_autofilter_popover(
    label: str,
    available_options: Sequence[str],
    key_prefix: str,
) -> List[str]:
    """
    Renders an Excel AutoFilter popover strictly complying with Rule #7:
      - Permanent top search box
      - Search results start UNCHECKED when a query is entered/changed
      - (Select All Search Results) + Add current selection to filter
      - Persistent committed base snapshot for incremental multi-search merge
      - Pure master checkboxes (no push buttons inside popover)
    """
    choice_dict = _init_filter_choices(key_prefix, available_options)
    base_key = f"{key_prefix}_committed_base"
    if base_key not in st.session_state:
        st.session_state[base_key] = {opt for opt in available_options if choice_dict.get(opt, True)}

    current_search = st.session_state.get(f"{key_prefix}_search_box", "").strip()
    last_search_key = f"{key_prefix}_last_search"
    last_search = st.session_state.get(last_search_key, "")

    if current_search and current_search != last_search:
        st.session_state[base_key] = {opt for opt in available_options if choice_dict.get(opt, True)}
        matching_now = [opt for opt in available_options if current_search.lower() in str(opt).lower()]
        for opt in matching_now:
            st.session_state[f"{key_prefix}_chk_{opt}"] = False
        st.session_state[f"{key_prefix}_chk_all_results"] = False
        st.session_state[f"{key_prefix}_chk_add_to_filter"] = False
        st.session_state[last_search_key] = current_search
    elif not current_search and last_search:
        st.session_state[base_key] = {opt for opt in available_options if choice_dict.get(opt, True)}
        st.session_state[last_search_key] = ""

    active_selected = [opt for opt in available_options if choice_dict.get(opt, True)]
    total = len(available_options)
    n_sel = len(active_selected)

    if total == 0:
        badge = "(0 Available)"
    elif n_sel == total:
        badge = f"(All: {format_in(total)})"
    elif n_sel == 0:
        badge = "(None Selected)"
    elif n_sel == 1:
        single = str(active_selected[0])
        badge = single if len(single) <= 18 else single[:15] + "..."
    else:
        badge = f"({format_in(n_sel)}/{format_in(total)})"

    with st.popover(f"{label}: {badge}", use_container_width=True):
        st.markdown(f"**{label}**")
        if total > 0:
            search_query = st.text_input(
                "Search",
                key=f"{key_prefix}_search_box",
                placeholder="Search values...",
                label_visibility="collapsed",
            ).strip()

            matching_options = (
                [opt for opt in available_options if search_query.lower() in str(opt).lower()]
                if search_query
                else list(available_options)
            )

            if search_query:
                st.session_state.setdefault(f"{key_prefix}_chk_all_results", False)
                st.checkbox(
                    f"(Select All Search Results) ({format_in(len(matching_options))})",
                    key=f"{key_prefix}_chk_all_results",
                    on_change=_on_af_toggle_search_results,
                    args=(key_prefix, matching_options, available_options),
                )
                st.session_state.setdefault(f"{key_prefix}_chk_add_to_filter", False)
                st.checkbox(
                    "Add current selection to filter",
                    key=f"{key_prefix}_chk_add_to_filter",
                    on_change=_on_af_toggle_add_to_filter,
                    args=(key_prefix, matching_options, available_options),
                )
            else:
                st.session_state[f"{key_prefix}_chk_select_all"] = (n_sel == total)
                st.checkbox(
                    f"(Select All) ({format_in(total)})",
                    key=f"{key_prefix}_chk_select_all",
                    on_change=_on_af_toggle_select_all,
                    args=(key_prefix, available_options),
                )

            st.markdown("<hr style='margin:4px 0 8px 0; border:none; border-top:1px solid #E5E7EB;'/>", unsafe_allow_html=True)
            container_h = 220 if len(matching_options) > 6 else min(200, max(76, len(matching_options) * 34))
            with st.container(height=container_h):
                if search_query:
                    if not matching_options:
                        st.caption(f"No matching values for '{search_query}'.")
                    for opt in matching_options:
                        wk = f"{key_prefix}_chk_{opt}"
                        st.session_state.setdefault(wk, False)
                        st.checkbox(
                            str(opt),
                            key=wk,
                            on_change=_on_af_checkbox_toggle,
                            args=(key_prefix, opt, True, available_options, matching_options),
                        )
                else:
                    for opt in available_options:
                        wk = f"{key_prefix}_chk_{opt}"
                        st.session_state[wk] = bool(choice_dict.get(opt, True))
                        st.checkbox(
                            str(opt),
                            key=wk,
                            on_change=_on_af_checkbox_toggle,
                            args=(key_prefix, opt, False, available_options, available_options),
                        )
        else:
            st.caption("No authentic values available in current scope.")

    return active_selected


def reset_all_filters_only(filter_fields: Sequence[str]) -> None:
    """Resets only filter states while keeping pivot field selections intact (Rule #7)."""
    prefixes = [f"af_{f}" for f in filter_fields]
    for key in list(st.session_state.keys()):
        if any(key.startswith(p + "_") or key == f"af_choices_{p}" for p in prefixes):
            del st.session_state[key]
    st.session_state.pop("custom_predicate_input", None)


# ----------------- 1. DATASET INFO BAR (RULE #15 AUDIT TRANSPARENCY) -----------------
_info_l, _info_r = st.columns([3, 1])
with _info_l:
    _map_label = f"`{active_mapping_path}`" if active_mapping_path else "Skipped (raw columns only)"
    _mode_short = {MODE_NONE: "Original CSV/GZ", MODE_BUILD: "Parquet (Built/Refreshed)", MODE_USE: "Parquet (Existing)"}.get(active_parquet_mode, active_parquet_mode)
    st.caption(
        f"**Selected folder:** `{active_data_dir}` &nbsp;|&nbsp; "
        f"**Mode:** {_mode_short} &nbsp;|&nbsp; "
        f"**Mapping:** {_map_label} &nbsp;|&nbsp; "
        f"**Files:** {format_in(len(catalog_df))}"
    )
with _info_r:
    with st.popover("Dataset info", use_container_width=True):
        st.markdown("**Dataset & Engine Details**")
        st.caption(f"Source directory: `{active_data_dir}`")
        st.caption(f"Mapping workbook: `{active_mapping_path or 'Skipped'}`")
        st.caption(f"Total files found: {format_in(len(catalog_df))}")
        st.caption(
            f"Source columns: {format_in(len(source_cols))} "
            f"({'auto-discovered' if schema_discovered else 'reference fallback'})"
        )
        st.caption(f"Mapped divisions: {format_in(mapping_count)}")
        _db_cfg = get_active_duckdb_settings(con)
        _host_res = compute_dynamic_resources(temp_dir=CONFIG.duckdb_temp_dir)
        st.caption(
            f"Host detected: {_host_res.cpu_count} cores | "
            f"{_host_res.available_ram_gib:.1f}/{_host_res.total_ram_gib:.1f} GiB RAM free | "
            f"{_host_res.free_disk_gib:.1f} GiB disk free"
        )
        st.caption(
            f"DuckDB dynamic budget: {_db_cfg.get('threads')} threads | "
            f"{_db_cfg.get('memory_limit')} RAM | spill cap {_db_cfg.get('max_temp_directory_size')}"
        )
        st.caption("Policy: Pure authentic portal data (Zero synthetic values)")

# ----------------- SIDEBAR: DATA SOURCE AUDIT & SCOPE -----------------
with st.sidebar:
    st.markdown("### Data Sources")
    st.caption(f"Folder: `{active_data_dir}`")
    st.caption(f"Mapping: `{active_mapping_path or 'Skipped'}`")
    st.caption(f"Data Mode: `{MODE_LABELS.get(active_parquet_mode, active_parquet_mode)}`")
    if active_parquet_mode != MODE_NONE and active_cache_report:
        st.caption(f"Parquet Cache: `{active_cache_report.parquet_dir}` ({format_in(active_cache_report.total_parquet_bytes / (1024**2), 1)} MB)")
    if st.button("Change Data Sources / Mode", use_container_width=True):
        _clear_loaded_data_state()
        for _k in (
            "confirmed_data_dir", "confirmed_mapping_path", "confirmed_skip_mapping",
            "confirmed_catalog_df", "confirmed_parquet_mode", "confirmed_cache_report",
            "parquet_gate_notice", "parquet_needs_confirm_refresh",
        ):
            st.session_state.pop(_k, None)
        st.rerun()
    st.markdown("---")
    st.markdown("### Scope & Filters")

    all_discoms = sorted(catalog_df["discom"].unique().tolist())
    selected_discoms = st.multiselect(
        "DISCOMs in Scope:",
        options=all_discoms,
        default=all_discoms,
        help="Select one, several, or all distribution utilities.",
    )
    if not selected_discoms:
        selected_discoms = all_discoms

    filtered_catalog = catalog_df[catalog_df["discom"].isin(selected_discoms)]

    all_divs = sorted(d for d in filtered_catalog["div_code"].unique().tolist() if d != CONFIG.missing_value_label)
    selected_divs = st.multiselect(
        "Divisions (Optional Filter):",
        options=all_divs,
        default=[],
        placeholder="All divisions in scope...",
        help="Select specific divisions for sub-second interactive turnaround.",
    )
    if selected_divs:
        filtered_catalog = filtered_catalog[filtered_catalog["div_code"].isin(selected_divs)]

    target_files = filtered_catalog["filepath"].tolist()
    total_size_gb = float(filtered_catalog["size_mb"].sum()) / 1024.0

    st.markdown("---")
    st.markdown("### Processing Mode")
    preview_label = f"Fast Preview (First {CONFIG.preview_file_count} Files)"
    exec_mode = st.radio(
        "Execution Sample:",
        options=["Full Master Data (All Files)", preview_label],
        index=0,
        label_visibility="collapsed",
        help="Use Fast Preview for instant pivot layout experimentation before running full scope.",
    )
    active_src_files = (
        target_files[: min(CONFIG.preview_file_count, len(target_files))]
        if exec_mode == preview_label
        else target_files
    )
    if active_parquet_mode != MODE_NONE and _src_to_pq_map:
        active_files = [_src_to_pq_map[f] for f in active_src_files if f in _src_to_pq_map]
    else:
        active_files = active_src_files

    st.markdown("---")
    st.markdown("### Query & KPI Options")
    opt_case_ins = st.checkbox(
        "Case-insensitive text filters",
        value=bool(st.session_state.get("opt_case_ins", CONFIG.case_insensitive_filters)),
        key="opt_case_ins",
        help="Uses UPPER(TRIM(...)) on = / != / IN text filters (e.g. matches 'y' with 'Y').",
    )
    opt_derived_kpis = st.checkbox(
        "Show derived billing KPIs",
        value=bool(st.session_state.get("opt_derived_kpis", True)),
        key="opt_derived_kpis",
        help="Adds % Share, Collection Efficiency %, Avg Dues/Consumer, Avg Load KW when relevant metrics are present.",
    )
    ACTIVE_CONFIG = dc_replace(CONFIG, case_insensitive_filters=bool(opt_case_ins))

    st.markdown("---")
    _cur_prov = st.session_state.get("ai_provider_sel", CONFIG.nl_llm_provider)
    _brain_ready = (
        _cur_prov == "ollama"
        or (_cur_prov == "gemini" and bool(CONFIG.gemini_api_key or st.session_state.get("ai_api_key_in")))
        or (_cur_prov == "openai_compatible" and bool(CONFIG.nl_llm_api_key or st.session_state.get("ai_oai_key_in")))
    )
    with st.expander("SQL Agent Brain", expanded=not _brain_ready):
        _brain_ids = [b[0] for b in BRAIN_OPTIONS]
        _cfg_prov = "openai_compatible" if CONFIG.nl_llm_provider == "openai" else CONFIG.nl_llm_provider
        _default_idx = _brain_ids.index(_cfg_prov) if _cfg_prov in _brain_ids else 0
        ai_provider = st.selectbox(
            "Select AI Brain:",
            options=_brain_ids,
            index=_default_idx,
            format_func=lambda k: BRAIN_LABEL_MAP.get(k, k),
            key="ai_provider_sel",
            help="Google Gemini (GEMINI_API_KEY) is the default; switch to OpenAI or Local Ollama anytime. Only schema column names, period label, and small non-PII format samples are sent — never consumer identities.",
        )
        ai_api_key = ""
        ai_base_url = ""
        ai_model = ""
        if ai_provider == "gemini":
            ai_api_key = st.text_input(
                "GEMINI_API_KEY:",
                type="password",
                key="ai_api_key_in",
                placeholder="Uses GEMINI_API_KEY env var if blank",
            )
            ai_model = st.text_input(
                "Gemini Model:",
                value=CONFIG.gemini_model,
                key="ai_gem_model_in",
                help="Defaults to Google's rolling `gemini-flash-latest` alias (auto-falls back to `gemini-flash-lite-latest` on HTTP 429/404). Keep billing disabled on your AI Studio project for zero-cost Free Tier usage.",
            )
        elif ai_provider == "ollama":
            ai_base_url = st.text_input("Ollama Base URL:", value=CONFIG.ollama_base_url, key="ai_ollama_url_in")
            ai_model = st.text_input("Ollama Model:", value=CONFIG.ollama_model, key="ai_ollama_model_in")
        else:
            ai_api_key = st.text_input(
                "OPENAI_API_KEY / NL_LLM_API_KEY:",
                type="password",
                key="ai_oai_key_in",
                placeholder="Uses OPENAI_API_KEY or NL_LLM_API_KEY env var if blank",
            )
            ai_base_url = st.text_input("Base URL:", value=CONFIG.nl_llm_base_url, key="ai_base_url_in")
            ai_model = st.text_input("Model:", value=CONFIG.nl_llm_model, key="ai_model_in")

        if st.button("Test Brain Connection", key="btn_test_llm", use_container_width=True):
            with st.spinner("Testing connection..."):
                ok_conn, msg_conn = test_llm_connection(ai_provider, ai_api_key, ai_base_url, ai_model, config=CONFIG)
            if ok_conn:
                st.success(msg_conn)
            else:
                st.warning(msg_conn)

    files_sig = compute_files_signature(
        [
            (str(r.filepath), float(r.size_mb), float(r.mtime))
            for r in filtered_catalog[filtered_catalog["filepath"].isin(active_src_files)].itertuples(index=False)
        ]
    ) + f"|mode={active_parquet_mode}|ci={int(opt_case_ins)}"

    st.markdown("---")
    with st.expander(f"Column Taxonomy ({format_in(len(ALL_SELECTABLE_FIELDS))} Fields)", expanded=False):
        for cat_name, cat_cols in ACTIVE_TAXONOMY.items():
            st.markdown(f"**{cat_name}** ({format_in(len(cat_cols))}):")
            st.caption(", ".join(cat_cols))


# ----------------- 2. KPI STRIP (RULE #8 INDIAN NUMBERING) -----------------
k1, k2, k3, k4 = st.columns(4)
k1.metric("Division files", format_in(len(target_files)))
k2.metric("Source columns", format_in(len(source_cols)))
k3.metric("DISCOMs in scope", format_in(len(selected_discoms)))
k4.metric("Compressed size", f"{format_in(total_size_gb, 2)} GB")


# ----------------- REUSABLE HYPERLINKED PIVOT TABLE RENDERER (RULES #6 & #8) -----------------
def _make_slice_link(
    display_text: str,
    file_list: Sequence[str],
    base_filters: Sequence[Dict[str, Any]],
    extra_filters: Sequence[Dict[str, Any]],
    custom_predicate: str,
    mapping_path: str,
    requested_format: str,
    stem: str,
    is_gt: bool = False,
    expected_count: Optional[int] = None,
) -> str:
    url = register_download_link(
        file_list=file_list,
        filters=list(base_filters) + list(extra_filters),
        custom_predicate=custom_predicate,
        mapping_path=mapping_path,
        requested_format=requested_format,
        filename_stem=stem,
        expected_count=expected_count,
        case_insensitive=bool(st.session_state.get("opt_case_ins", CONFIG.case_insensitive_filters)),
    )
    cls = "tbl-link-gt" if is_gt else "tbl-link"
    return (
        f'<a class="{cls}" href="{html.escape(url)}" target="_blank" '
        f'title="Click to download consumer-wise CSV list (1:1 parity)">'
        f"{display_text}</a>"
    )


def render_linked_pivot_table(
    pivot_matrix: pd.DataFrame,
    gt_info: Optional[pd.DataFrame],
    value_meta: Sequence[Dict[str, str]],
    snap_rows: Sequence[str],
    snap_col: Optional[str],
    snap_files: Sequence[str],
    snap_filters: Sequence[Dict[str, Any]],
    snap_custom_pred: str,
    mapping_path: str,
    export_format: str = "csv",
) -> None:
    """Renders 1D or 2D pivot summary with clickable 1:1 download hyperlinks on every cell."""
    meta_by_col = {m["col"]: m for m in value_meta}

    if not snap_col:
        header_th = [
            f'<th class="num">{html.escape(meta_by_col[c]["label"])}</th>'
            if c in meta_by_col
            else f"<th>{html.escape(str(c))}</th>"
            for c in pivot_matrix.columns
        ]
        def _plain_count_val(raw_val: Any, agg_str: str) -> Optional[int]:
            if not is_count_metric(agg_str) or "DISTINCT" in agg_str.upper():
                return None
            try:
                if raw_val is None or pd.isna(raw_val):
                    return 0
                return int(round(float(raw_val)))
            except Exception:
                return None

        row_count_col = next(
            (c for c in pivot_matrix.columns if c in meta_by_col and is_count_metric(meta_by_col[c]["agg"]) and "DISTINCT" not in meta_by_col[c]["agg"].upper()),
            None,
        )
        body_rows: List[str] = []
        for row_dict in pivot_matrix.to_dict(orient="records"):
            row_filters = [{"field": r, "op": "=", "value": row_dict[r]} for r in snap_rows]
            stem = "_".join(str(row_dict[r]) for r in snap_rows) or "row"
            row_exp_cnt = _plain_count_val(row_dict[row_count_col], meta_by_col[row_count_col]["agg"]) if row_count_col else None
            tds: List[str] = []
            for c in pivot_matrix.columns:
                val = row_dict[c]
                if c in meta_by_col:
                    disp = format_metric_value(val, meta_by_col[c]["agg"])
                    val_exp = _plain_count_val(val, meta_by_col[c]["agg"])
                    cell_exp = val_exp if val_exp is not None else row_exp_cnt
                    linked = _make_slice_link(
                        disp, snap_files, snap_filters, row_filters, snap_custom_pred, mapping_path, export_format, stem,
                        expected_count=cell_exp,
                    )
                    tds.append(f'<td class="num">{linked}</td>')
                else:
                    disp = html.escape(str(val))
                    linked = _make_slice_link(
                        disp, snap_files, snap_filters, row_filters, snap_custom_pred, mapping_path, export_format, stem,
                        expected_count=row_exp_cnt,
                    )
                    tds.append(f"<td>{linked}</td>")
            body_rows.append(f"<tr>{''.join(tds)}</tr>")

        gt_tr = ""
        if gt_info is not None and not gt_info.empty:
            gt_exp_cnt = (
                _plain_count_val(gt_info[row_count_col].iloc[0], meta_by_col[row_count_col]["agg"])
                if row_count_col and row_count_col in gt_info.columns
                else None
            )
            gt_tds: List[str] = []
            for c in pivot_matrix.columns:
                val = gt_info[c].iloc[0] if c in gt_info.columns else ""
                if c in meta_by_col:
                    disp = format_metric_value(val, meta_by_col[c]["agg"])
                else:
                    disp = f"<b>{html.escape(str(val))}</b>"
                linked = _make_slice_link(
                    disp, snap_files, snap_filters, [], snap_custom_pred, mapping_path, export_format, "GRAND_TOTAL",
                    is_gt=True, expected_count=gt_exp_cnt,
                )
                gt_tds.append(f'<td class="num">{linked}</td>' if c in meta_by_col else f"<td>{linked}</td>")
            gt_tr = f"<tr class='grand-total-row'>{''.join(gt_tds)}</tr>"

        render_html(
            f"""
            <div class="table-container">
                <table class="custom-table">
                    <thead><tr>{"".join(header_th)}</tr></thead>
                    <tbody>{"".join(body_rows)}{gt_tr}</tbody>
                </table>
            </div>
            """
        )
        return

    # 2D cross-tab with clear multi-tier Excel headers & exact per-cell hyperlinks
    col_headers = [c for c in pivot_matrix.columns if c not in snap_rows]
    tier1 = [
        f'<th colspan="{len(snap_rows)}">Row Labels ({html.escape(" / ".join(snap_rows))})</th>',
        f'<th colspan="{len(col_headers)}" style="text-align:center;">Column Labels: {html.escape(snap_col)}</th>',
    ]
    tier2 = [f"<th>{html.escape(str(r))}</th>" for r in snap_rows] + [
        f'<th class="num">{html.escape(str(c))}</th>' for c in col_headers
    ]

    def _col_slice_filter(col_header: str) -> List[Dict[str, Any]]:
        token = str(col_header).split(" | ")[-1]
        if token == "Grand Total":
            return []
        return [{"field": snap_col, "op": "=", "value": token}]

    body_rows = []
    for row_dict in pivot_matrix.to_dict(orient="records"):
        row_filters = [{"field": r, "op": "=", "value": row_dict[r]} for r in snap_rows]
        row_stem = "_".join(str(row_dict[r]) for r in snap_rows)
        tds = []
        for c in pivot_matrix.columns:
            val = row_dict[c]
            if c in meta_by_col:
                col_flt = _col_slice_filter(c)
                stem = f"{row_stem}_{c}"
                disp = format_metric_value(val, meta_by_col[c]["agg"])
                linked = _make_slice_link(
                    disp, snap_files, snap_filters, row_filters + col_flt, snap_custom_pred, mapping_path, export_format, stem
                )
                tds.append(f'<td class="num">{linked}</td>')
            else:
                disp = html.escape(str(val))
                linked = _make_slice_link(
                    disp, snap_files, snap_filters, row_filters, snap_custom_pred, mapping_path, export_format, row_stem
                )
                tds.append(f"<td>{linked}</td>")
        body_rows.append(f"<tr>{''.join(tds)}</tr>")

    gt_tr = ""
    if gt_info is not None and not gt_info.empty:
        gt_tds = []
        for c in pivot_matrix.columns:
            val = gt_info[c].iloc[0] if c in gt_info.columns else ""
            if c in meta_by_col:
                col_flt = _col_slice_filter(c)
                stem = f"GRAND_TOTAL_{c}"
                disp = format_metric_value(val, meta_by_col[c]["agg"])
                linked = _make_slice_link(
                    disp, snap_files, snap_filters, col_flt, snap_custom_pred, mapping_path, export_format, stem, is_gt=True
                )
                gt_tds.append(f'<td class="num">{linked}</td>')
            else:
                disp = f"<b>{html.escape(str(val))}</b>"
                linked = _make_slice_link(
                    disp, snap_files, snap_filters, [], snap_custom_pred, mapping_path, export_format, "GRAND_TOTAL", is_gt=True
                )
                gt_tds.append(f"<td>{linked}</td>")
        gt_tr = f"<tr class='grand-total-row'>{''.join(gt_tds)}</tr>"

    render_html(
        f"""
        <div class="table-container">
            <table class="custom-table">
                <thead>
                    <tr class="tier1-header">{"".join(tier1)}</tr>
                    <tr>{"".join(tier2)}</tr>
                </thead>
                <tbody>{"".join(body_rows)}{gt_tr}</tbody>
            </table>
        </div>
        """
    )


# ----------------- 3. ANTIGRAVITY-STYLE CONVERSATIONAL SQL AGENT -----------------
if "sql_agent_state" not in st.session_state:
    st.session_state["sql_agent_state"] = AgentSessionState()
agent_state: AgentSessionState = st.session_state["sql_agent_state"]

if "pending_nl_sql_editor" in st.session_state:
    st.session_state["nl_sql_editor"] = st.session_state.pop("pending_nl_sql_editor")


def _execute_final_sql(final_sql_raw: str) -> None:
    """Validates and executes the submitted SQL over the active Rule #15 source (CSV/GZ or Parquet)."""
    diag_run = suggest_sql_corrections(final_sql_raw, ALL_SELECTABLE_FIELDS, config=ACTIVE_CONFIG)
    if not diag_run["is_safe"]:
        st.error("Please fix the SQL error(s) before running: " + " | ".join(diag_run["errors"]))
        return

    clean_sql = diag_run["corrected_sql"] if (diag_run["corrected_sql"] and final_sql_raw.strip().endswith(";")) else final_sql_raw.strip()
    parsed_spec = parse_sql_to_pivot_spec(clean_sql, ALL_SELECTABLE_FIELDS)
    t0_run = time.perf_counter()
    try:
        with st.spinner(f"Executing final DuckDB SQL over {format_in(len(active_files))} file(s)..."):
            nonempty_files, skipped_empty = filter_nonempty_files(active_files)
            if not nonempty_files:
                raise ValueError("No non-empty master data files remain in scope.")

            ed_df = None
            sql_params: List[Any] = []
            batch_count = 1
            # Prefer RAM-scaled batched execution when possible (fast & OOM-safe for CSV/Parquet)
            can_use_batched = (
                bool(parsed_spec.row_fields)
                and bool(parsed_spec.value_fields)
                and not parsed_spec.custom_predicate
                and not parsed_spec.limit
                and not re.search(r"\b(HAVING|UNION|JOIN|WITH|CASE\s+WHEN)\b", clean_sql, re.IGNORECASE)
                and active_parquet_mode == MODE_NONE
            )
            if can_use_batched:
                ed_vals = normalize_value_specs(parsed_spec.value_fields)
                ed_df, ed_total, ed_elapsed, _b_sql, sql_params, batch_count = execute_pivot_batched(
                    con=con,
                    file_list=nonempty_files,
                    row_fields=parsed_spec.row_fields,
                    col_field=parsed_spec.col_field,
                    value_fields=ed_vals,
                    filters=parsed_spec.filters,
                    custom_predicate="",
                    config=ACTIVE_CONFIG,
                )
            else:
                for use_union in (False, True):
                    try:
                        register_master_data_view(
                            con,
                            nonempty_files,
                            has_mapping=bool(active_mapping_path),
                            union_by_name=use_union,
                        )
                        ed_df = con.execute(clean_sql).df()
                        break
                    except Exception as run_exc:
                        if not use_union and _is_schema_mismatch_error(run_exc):
                            continue
                        raise
                ed_elapsed = time.perf_counter() - t0_run
                ed_vals = normalize_value_specs(parsed_spec.value_fields) if parsed_spec.value_fields else []
                ed_total = count_matching_rows(
                    con,
                    file_list=nonempty_files,
                    filters=parsed_spec.filters,
                    custom_predicate=parsed_spec.custom_predicate,
                    config=ACTIVE_CONFIG,
                )

            # Align SQL aliases with pivot value spec when running custom edited SELECT directly
            if not can_use_batched and ed_df is not None and ed_vals and parsed_spec.row_fields:
                raw_cols = list(ed_df.columns)
                for idx_m, m_info in enumerate(ed_vals):
                    if m_info["alias"] not in ed_df.columns and (len(parsed_spec.row_fields) + idx_m) < len(raw_cols):
                        m_info["alias"] = raw_cols[len(parsed_spec.row_fields) + idx_m]

        append_query_history(
            {
                "source": active_data_dir,
                "mode": active_parquet_mode,
                "sql": clean_sql,
                "matched_rows": ed_total,
                "elapsed_sec": round(ed_elapsed, 2),
            },
            CONFIG.saved_queries_path,
        )

        # Populate standard results snapshot so Table/Chart/Export/Audit/MoM tabs all work seamlessly
        if parsed_spec.row_fields and ed_vals:
            st.session_state["latest_pivot_df"] = ed_df
            st.session_state["latest_query_duration"] = ed_elapsed
            st.session_state["latest_sql"] = clean_sql
            st.session_state["latest_params"] = sql_params
            st.session_state["latest_query_sig"] = f"agent|{hash(clean_sql)}|{files_sig}"
            st.session_state["latest_snapshot"] = {
                "files": list(nonempty_files),
                "rows": list(parsed_spec.row_fields),
                "col": parsed_spec.col_field,
                "values": list(ed_vals),
                "filters": list(parsed_spec.filters),
                "custom_pred": parsed_spec.custom_predicate,
                "total_matching_rows": ed_total,
                "batch_count": batch_count,
                "skipped_empty": skipped_empty,
            }
            st.session_state.pop("raw_sql_only_df", None)
        else:
            st.session_state["raw_sql_only_df"] = (ed_df, ed_elapsed, clean_sql)
            st.session_state.pop("latest_pivot_df", None)

        agent_state.messages.append(
            {
                "role": "assistant",
                "content": f"Done! Executed SQL in **{ed_elapsed:.2f} s** across **{format_in(len(nonempty_files))}** file(s) — **{format_in(ed_total)}** matching consumer row(s), **{format_in(len(ed_df))}** result row(s). Scroll down to review the summary and click any blue value to download its consumer-wise `.csv` list.",
            }
        )
        st.session_state.pop("last_sql_error", None)
        st.rerun()
    except Exception as exc:
        logger.exception("Final SQL execution failed")
        err_msg = f"SQL execution error: {exc}"
        st.session_state["last_sql_error"] = (clean_sql, str(exc))
        st.error(err_msg)
        agent_state.messages.append({"role": "assistant", "content": f"Execution failed: `{exc}`\n\nClick **Ask Agent to Fix Error** below or reply with how you want to adjust the query."})


# Option A: Single AI Agent + 5-Stage Deterministic Monthly Billing Workflow
render_billing_workflow_panel(
    active_data_dir=active_data_dir,
    active_mapping_path=active_mapping_path,
    active_parquet_mode=active_parquet_mode,
    ai_provider=ai_provider,
    ai_api_key=ai_api_key,
    ai_base_url=ai_base_url,
    ai_model=ai_model,
    case_insensitive=bool(opt_case_ins),
    config=CONFIG,
)

# Header action bar inside workspace
ag_h1, ag_h2, ag_h3, ag_h4 = st.columns([2.6, 1.1, 1.1, 0.8])
with ag_h1:
    st.markdown("### SQL Analytics Agent")
    _p_id, _p_live, _brain_lbl = resolve_brain_status(
        CONFIG,
        runtime_provider=ai_provider,
        runtime_api_key=ai_api_key,
        runtime_base_url=ai_base_url,
        runtime_model=ai_model,
    )
    _badge_color = "#166534" if _p_live else "#92400E"
    _badge_bg = "#DCFCE7" if _p_live else "#FEF3C7"
    render_html(
        f'<span style="display:inline-block; background:{_badge_bg}; color:{_badge_color}; '
        f'font-size:12px; font-weight:600; padding:2px 10px; border-radius:999px; margin-bottom:4px;">'
        f'{html.escape(_brain_lbl)}</span>'
    )
    st.caption("Chat to build & refine your query, then submit **Run Final SQL**. Only schema & small non-PII format samples are shared with your selected brain.")
with ag_h2:
    with st.popover("Column & Value Peek", use_container_width=True):
        peek_col = st.selectbox("Inspect column:", options=ALL_SELECTABLE_FIELDS, key="ag_peek_col")
        if st.button("Load Top Values", key="btn_ag_peek", use_container_width=True):
            try:
                peek_vals = cached_distinct_values(
                    files_sig=files_sig,
                    file_tuple=tuple(active_files),
                    mapping_path=active_mapping_path,
                    target_field=peek_col,
                    other_filters_json="[]",
                    custom_predicate="",
                    case_insensitive=bool(opt_case_ins),
                )
                st.session_state["ag_peek_result"] = (peek_col, peek_vals[:40])
            except Exception as exc:
                st.error(f"Could not inspect `{peek_col}`: {exc}")
        if "ag_peek_result" in st.session_state:
            pk_name, pk_vals = st.session_state["ag_peek_result"]
            st.caption(f"**`{pk_name}`** ({len(pk_vals)} authentic sample values):")
            st.code(", ".join(pk_vals) if pk_vals else "(No values)", language="text")
with ag_h3:
    _sq_store = load_saved_queries(CONFIG.saved_queries_path)
    _sq_names = sorted(_sq_store.get("presets", {}).keys())
    with st.popover("Saved Queries", use_container_width=True):
        _chosen_sq = st.selectbox("Load preset:", options=["-- Select --"] + _sq_names, key="ag_sq_sel")
        if st.button("Load Into Draft SQL", key="btn_ag_load_sq", disabled=(_chosen_sq == "-- Select --"), use_container_width=True):
            _p = _sq_store["presets"].get(_chosen_sq, {})
            if _p.get("sql"):
                agent_state.draft_sql = _p["sql"]
                agent_state.spec = parse_sql_to_pivot_spec(_p["sql"], ALL_SELECTABLE_FIELDS)
                st.session_state["pending_nl_sql_editor"] = _p["sql"]
                agent_state.messages.append({"role": "assistant", "content": f"Loaded saved preset **`{_chosen_sq}`** into Draft SQL. Say any changes or click **Run Final SQL**."})
                st.rerun()
        _save_name = st.text_input("Save current Draft SQL as:", key="ag_save_name", placeholder="e.g. MRI High Load DISCOM")
        if st.button("Save Preset", key="btn_ag_save_sq", use_container_width=True, disabled=not bool(agent_state.draft_sql)):
            if _save_name.strip():
                save_query_preset(_save_name.strip(), {"sql": st.session_state.get("nl_sql_editor") or agent_state.draft_sql}, CONFIG.saved_queries_path)
                st.success(f"Saved '{_save_name.strip()}'.")
                st.rerun()
        if _chosen_sq != "-- Select --" and st.button("Delete Selected", key="btn_ag_del_sq", use_container_width=True):
            delete_query_preset(_chosen_sq, CONFIG.saved_queries_path)
            st.rerun()
with ag_h4:
    if st.button("New Chat", key="btn_ag_new_chat", use_container_width=True):
        st.session_state["sql_agent_state"] = AgentSessionState()
        st.session_state.pop("nl_sql_editor", None)
        st.session_state.pop("latest_pivot_df", None)
        st.session_state.pop("raw_sql_only_df", None)
        st.rerun()

# Conversation thread
with st.container(border=True):
    if not agent_state.messages:
        with st.chat_message("assistant"):
            st.markdown(
                "Hi! Tell me in plain English what billing report you need — I will help clarify any column names or filters, "
                "draft the DuckDB SQL query for your review, and run it only when you submit **Run Final SQL**."
            )
            st.caption("Quick examples to click:")
            ex_cols = st.columns(3)
            for idx, ex_txt in enumerate(EXAMPLE_NL_PROMPTS[:3]):
                short_lbl = ex_txt[:46] + ("..." if len(ex_txt) > 46 else "")
                if ex_cols[idx].button(short_lbl, key=f"btn_ex_chip_{idx}", use_container_width=True):
                    _col_samples = sample_column_formats(con, active_files, ex_txt, ALL_SELECTABLE_FIELDS, config=ACTIVE_CONFIG)
                    res = run_agent_turn(
                        agent_state,
                        ex_txt,
                        ALL_SELECTABLE_FIELDS,
                        config=ACTIVE_CONFIG,
                        period_label=dynamic_period_label,
                        column_samples=_col_samples,
                        runtime_provider=ai_provider,
                        runtime_api_key=ai_api_key,
                        runtime_base_url=ai_base_url,
                        runtime_model=ai_model,
                    )
                    if res.draft_sql:
                        st.session_state["pending_nl_sql_editor"] = res.draft_sql
                    st.rerun()
    else:
        for chat_m in agent_state.messages:
            with st.chat_message(chat_m["role"]):
                st.markdown(chat_m["content"])

# Single Antigravity-style prompt input box
chat_prompt = st.chat_input(
    "Ask your SQL Agent (e.g. 'DISCOM wise count of consumers and billed consumers based on last bill date where opr flag must be Y')..."
)
if chat_prompt:
    with st.spinner("Sampling dataset formats & thinking..."):
        _col_samples = sample_column_formats(con, active_files, chat_prompt, ALL_SELECTABLE_FIELDS, config=ACTIVE_CONFIG)
        turn_res = run_agent_turn(
            agent_state,
            chat_prompt,
            ALL_SELECTABLE_FIELDS,
            config=ACTIVE_CONFIG,
            period_label=dynamic_period_label,
            column_samples=_col_samples,
            runtime_provider=ai_provider,
            runtime_api_key=ai_api_key,
            runtime_base_url=ai_base_url,
            runtime_model=ai_model,
        )
    if turn_res.action == "reset":
        st.session_state.pop("nl_sql_editor", None)
        st.session_state.pop("latest_pivot_df", None)
        st.session_state.pop("raw_sql_only_df", None)
        st.session_state.pop("last_sql_error", None)
        st.rerun()
    elif turn_res.action == "run" and turn_res.draft_sql:
        st.session_state["pending_nl_sql_editor"] = turn_res.draft_sql
        _execute_final_sql(turn_res.draft_sql)
    else:
        if turn_res.draft_sql:
            st.session_state["pending_nl_sql_editor"] = turn_res.draft_sql
        st.rerun()

# Live Draft SQL Card (editable + suggestive corrections + error self-repair + final submission button)
if agent_state.draft_sql or st.session_state.get("nl_sql_editor"):
    with st.container(border=True):
        st.markdown("##### Draft DuckDB SQL (`master_data` view) — Review, Edit & Submit")
        edited_sql = st.text_area(
            "Draft SQL",
            key="nl_sql_editor",
            height=165,
            label_visibility="collapsed",
        )
        agent_state.draft_sql = edited_sql
        diag = suggest_sql_corrections(edited_sql, ALL_SELECTABLE_FIELDS, config=ACTIVE_CONFIG)
        for err_msg in diag["errors"]:
            st.error(err_msg)
        if diag["suggestions"]:
            st.info("**Suggestive SQL Corrections:**\n" + "\n".join(f"- {s}" for s in diag["suggestions"]))

        sb1, sb2, sb3, sb4 = st.columns([1.6, 1.4, 1.5, 2.0])
        with sb1:
            run_final_clicked = st.button("Run Final SQL", key="btn_run_final_sql", type="primary", use_container_width=True)
        with sb2:
            can_fix = bool(diag["suggestions"] and diag["corrected_sql"] and diag["corrected_sql"] != edited_sql.strip())
            if st.button("Apply Suggested Fix", key="btn_apply_sql_fix", disabled=not can_fix, use_container_width=True):
                agent_state.draft_sql = diag["corrected_sql"]
                st.session_state["pending_nl_sql_editor"] = diag["corrected_sql"]
                st.rerun()
        with sb3:
            _has_err = "last_sql_error" in st.session_state
            if st.button("Ask Agent to Fix Error", key="btn_agent_repair_sql", disabled=not _has_err, use_container_width=True):
                f_sql, f_err = st.session_state["last_sql_error"]
                with st.spinner("Diagnosing DuckDB error & drafting fix..."):
                    _col_samples = sample_column_formats(con, active_files, f_sql + " " + f_err, ALL_SELECTABLE_FIELDS, config=ACTIVE_CONFIG)
                    rep_res = repair_sql_after_error(
                        agent_state, f_sql, f_err, ALL_SELECTABLE_FIELDS,
                        config=ACTIVE_CONFIG, period_label=dynamic_period_label,
                        column_samples=_col_samples, runtime_provider=ai_provider,
                        runtime_api_key=ai_api_key, runtime_base_url=ai_base_url, runtime_model=ai_model,
                    )
                if rep_res.draft_sql:
                    st.session_state["pending_nl_sql_editor"] = rep_res.draft_sql
                st.session_state.pop("last_sql_error", None)
                st.rerun()
        with sb4:
            st.caption(
                f"Scope: **{format_in(len(active_files))}** file(s) | "
                f"Mode: **{'Original CSV/GZ' if active_parquet_mode == MODE_NONE else 'Parquet Cache'}**"
            )

        if run_final_clicked:
            _execute_final_sql(edited_sql)

# Non-grouped raw SQL preview if user ran a SELECT without GROUP BY
if "raw_sql_only_df" in st.session_state:
    _rdf, _relap, _rsql = st.session_state["raw_sql_only_df"]
    st.markdown(f"#### SQL Query Results ({format_in(len(_rdf))} rows in {_relap:.2f} s)")
    st.dataframe(_rdf, use_container_width=True)
    st.download_button(
        "Download Result CSV",
        data=_rdf.to_csv(index=False).encode("utf-8"),
        file_name=f"UPPCL_SQL_Result_{time.strftime('%Y%m%d_%H%M%S')}.csv",
        mime="text/csv",
    )


# ----------------- 6. RESULTS AREA (TABLE | CHART | DRILL-DOWN & EXPORT) -----------------
if "latest_pivot_df" in st.session_state and "latest_snapshot" in st.session_state:
    raw_df: pd.DataFrame = st.session_state["latest_pivot_df"]
    query_duration: float = st.session_state["latest_query_duration"]
    sql: str = st.session_state["latest_sql"]
    params: List[Any] = st.session_state["latest_params"]
    snap: Dict[str, Any] = st.session_state["latest_snapshot"]

    snap_rows: List[str] = snap["rows"]
    snap_col: Optional[str] = snap["col"]
    snap_vals: List[Dict[str, str]] = snap["values"]
    snap_filters: List[Dict[str, Any]] = snap["filters"]
    snap_custom_pred: str = snap["custom_pred"]
    snap_files: List[str] = snap["files"]
    total_matching_rows: int = snap["total_matching_rows"]

    pivot_matrix, gt_info, value_meta = reshape_to_pivot_matrix(
        raw_df,
        row_fields=snap_rows,
        col_field=snap_col,
        value_fields=snap_vals,
        show_grand_total=True,
    )
    meta_by_col = {m["col"]: m for m in value_meta}

    # KPI metrics strip (Rule #8)
    rm1, rm2, rm3, rm4 = st.columns(4)
    rm1.metric("Execution runtime", f"{query_duration:.2f} s")
    rm2.metric("Matching records", format_in(total_matching_rows))
    rm3.metric("Summary groups", format_in(len(raw_df)))
    rm4.metric("Files scanned", f"{format_in(len(snap_files))} / {format_in(len(catalog_df))}")

    tab_table, tab_chart, tab_export, tab_audit, tab_mom = st.tabs(
        ["Table", "Chart", "Drill-Down, Export & SQL", "Data Quality Audit", "MoM Comparison"]
    )

    with tab_table:
        if snap_filters or snap_custom_pred:
            parts = []
            for f in snap_filters:
                f_lbl, f_disp = format_filter_chip(f)
                parts.append(f"<b>{html.escape(f_lbl)}</b> {html.escape(f_disp)}")
            if snap_custom_pred:
                parts.append(f"<b>Custom:</b> <code>{html.escape(snap_custom_pred)}</code>")
            render_html(
                f"""
                <div class="excel-filter-bar">
                    <span class="excel-filter-label">Active Filters:</span>
                    <span style="font-size:13px; color:#1D4ED8;">{" &nbsp;|&nbsp; ".join(parts)}</span>
                </div>
                """
            )

        if pivot_matrix.empty:
            st.info("No records match the active filters.")
        else:
            est_mb = estimate_csv_download_mb(total_matching_rows, len(source_cols) + 6)
            st.caption(
                f"Click any blue value, row label, or **GRAND TOTAL** link below to download its consumer-wise `.csv` list "
                f"(Grand Total est. ~{format_in(est_mb, 1)} MB uncompressed CSV across {format_in(total_matching_rows)} row(s))."
            )
            render_linked_pivot_table(
                pivot_matrix=pivot_matrix,
                gt_info=gt_info,
                value_meta=value_meta,
                snap_rows=snap_rows,
                snap_col=snap_col,
                snap_files=snap_files,
                snap_filters=snap_filters,
                snap_custom_pred=snap_custom_pred,
                mapping_path=active_mapping_path,
                export_format="csv",
            )
            if opt_derived_kpis and not snap_col and not raw_df.empty:
                kpi_df = apply_derived_kpis(raw_df.rename(columns={v["alias"]: v["label"] for v in snap_vals}), snap_vals)
                extra_cols = [c for c in kpi_df.columns if c not in {s["label"] for s in snap_vals} and c not in snap_rows]
                if extra_cols:
                    with st.expander("Derived Utility Billing KPIs (% Share, Coll. Eff. %, Avg Dues / Load)", expanded=False):
                        st.dataframe(kpi_df[list(snap_rows) + extra_cols], use_container_width=True, hide_index=True)

        # Quick 1:1 count parity notice for COUNT metrics
        count_specs = [v for v in snap_vals if is_count_metric(v["agg"]) and "DISTINCT" not in v["agg"].upper()]
        if count_specs and count_specs[0]["alias"] in raw_df.columns:
            sum_of_counts = int(round(float(raw_df[count_specs[0]["alias"]].sum())))
            parity_ok, parity_msg = verify_count_parity(total_matching_rows, sum_of_counts, label="Summary vs Source")
            badge_cls = "parity-badge-ok" if parity_ok else "parity-badge-warn"
            render_html(f'<span class="{badge_cls}">{html.escape(parity_msg)}</span>')

    with tab_chart:
        if raw_df.empty:
            st.info("No data to chart.")
        else:
            metric_options = {v["label"]: v for v in snap_vals if v["alias"] in raw_df.columns}
            if metric_options:
                chosen_label = st.selectbox("Chart Metric:", options=list(metric_options.keys()), index=0)
                chosen_spec = metric_options[chosen_label]
                primary_row = snap_rows[0]
                chart_df = (
                    raw_df.groupby(primary_row, as_index=False)[chosen_spec["alias"]]
                    .sum()
                    .sort_values(by=chosen_spec["alias"], ascending=False)
                    .head(CONFIG.max_chart_groups)
                )
                chart_df["_formatted"] = chart_df[chosen_spec["alias"]].map(
                    lambda x: format_metric_value(x, chosen_spec["agg"])
                )
                fig = px.bar(
                    chart_df,
                    x=primary_row,
                    y=chosen_spec["alias"],
                    text="_formatted",
                    title=f"Top {CONFIG.max_chart_groups} {primary_row} by {chosen_label}",
                    labels={chosen_spec["alias"]: chosen_label, primary_row: primary_row},
                    color_discrete_sequence=["#1D4ED8"],
                )
                fig.update_traces(
                    textposition="outside",
                    hovertemplate=f"{primary_row}: %{{x}}<br>{chosen_label}: %{{text}}<extra></extra>",
                )
                fig.update_layout(
                    plot_bgcolor="#FFFFFF",
                    paper_bgcolor="#FFFFFF",
                    font_family="Inter",
                    margin=dict(l=20, r=20, t=48, b=20),
                    height=420,
                )
                st.plotly_chart(fig, use_container_width=True)
            else:
                st.info("Select a valid metric to render chart.")

    with tab_export:
        st.markdown("##### 1. Export Summary Pivot Table")
        e_c1, e_c2 = st.columns(2)
        with e_c1:
            excel_df = pivot_matrix.copy()
            if not snap_col:
                excel_df = excel_df.rename(columns={m["col"]: m["label"] for m in value_meta})
                gt_excel = gt_info.rename(columns={m["col"]: m["label"] for m in value_meta}) if gt_info is not None else None
                meta_excel = [{**m, "col": m["label"]} for m in value_meta]
            else:
                gt_excel = gt_info
                meta_excel = value_meta

            excel_buffer = io.BytesIO()
            export_pivot_to_excel(
                pivot_df=excel_df,
                output_path=excel_buffer,
                title=f"UPPCL Billing Analytics — {dynamic_period_label}",
                row_fields=snap_rows,
                gt_df=gt_excel,
                value_meta=meta_excel,
                config=CONFIG,
            )
            st.download_button(
                label="Download Summary Excel (.xlsx)",
                data=excel_buffer.getvalue(),
                file_name=f"UPPCL_Pivot_Summary_{time.strftime('%Y%m%d_%H%M%S')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
        with e_c2:
            csv_bytes = excel_df.to_csv(index=False).encode("utf-8")
            st.download_button(
                label="Download Summary CSV (.csv)",
                data=csv_bytes,
                file_name=f"UPPCL_Pivot_Summary_{time.strftime('%Y%m%d_%H%M%S')}.csv",
                mime="text/csv",
                use_container_width=True,
            )

        st.markdown("---")
        st.markdown("##### 2. Drill-Down Detailed Record List (Strict 1:1 Parity — Rules #6 & #13.9)")
        st.caption(
            "Select Grand Total or any specific row group below to export the exact source records "
            "contributing to that summary count using tiered DuckDB exports."
        )

        # Build selectable drill-down targets from the summary table
        group_options: List[str] = ["GRAND TOTAL (All Filtered Records)"]
        group_rows: Dict[str, Dict[str, Any]] = {}
        for idx, rec in enumerate(raw_df.head(500).to_dict(orient="records")):
            label_parts = [f"{r}={rec[r]}" for r in snap_rows]
            if snap_col:
                label_parts.append(f"{snap_col}={rec[snap_col]}")
            g_label = " | ".join(label_parts)
            if g_label not in group_rows:
                group_options.append(g_label)
                group_rows[g_label] = rec

        d_c1, d_c2 = st.columns([2.2, 1])
        with d_c1:
            selected_group = st.selectbox("Drill-down slice:", options=group_options, index=0)
        with d_c2:
            detail_fmt = st.selectbox("Export format:", options=["auto", "csv", "csv.gz", "xlsx"], index=0)

        if st.button("Prepare Verified Detail Export", use_container_width=True):
            drill_filters = list(snap_filters)
            if selected_group != "GRAND TOTAL (All Filtered Records)":
                rec = group_rows[selected_group]
                for r in snap_rows:
                    drill_filters.append({"field": r, "op": "=", "value": rec[r]})
                if snap_col:
                    drill_filters.append({"field": snap_col, "op": "=", "value": rec[snap_col]})

            expected_cnt = count_matching_rows(
                con,
                file_list=snap_files,
                filters=drill_filters,
                custom_predicate=snap_custom_pred,
                config=ACTIVE_CONFIG,
            )
            total_cols = len(source_cols) + 6
            resolved_fmt, fmt_notice = select_export_format(expected_cnt, total_cols, detail_fmt, config=ACTIVE_CONFIG)
            if fmt_notice:
                st.info(fmt_notice)

            detail_sql, detail_params = build_detail_sql(
                file_list=snap_files,
                filters=drill_filters,
                custom_predicate=snap_custom_pred,
                config=ACTIVE_CONFIG,
            )

            out_dir = Path(CONFIG.output_dir)
            out_dir.mkdir(parents=True, exist_ok=True)
            stamp = time.strftime("%Y%m%d_%H%M%S")
            out_file = out_dir / f"UPPCL_Detail_List_{stamp}.{resolved_fmt}"

            with st.spinner(f"Exporting {format_in(expected_cnt)} detail row(s) as .{resolved_fmt}..."):
                if resolved_fmt == "csv":
                    actual_cnt, elapsed = export_query_to_csv_native(con, detail_sql, detail_params, out_file, compress_gzip=False)
                elif resolved_fmt == "csv.gz":
                    actual_cnt, elapsed = export_query_to_csv_native(con, detail_sql, detail_params, out_file, compress_gzip=True)
                else:
                    actual_cnt, elapsed = export_query_to_excel_streaming(con, detail_sql, detail_params, out_file, config=ACTIVE_CONFIG)

            parity_ok, parity_msg = verify_count_parity(expected_cnt, actual_cnt, label=out_file.name)
            _audit_meta = {
                "source_dir": active_data_dir,
                "mapping_path": active_mapping_path or "Skipped",
                "parquet_mode": active_parquet_mode,
                "slice": selected_group,
                "filters": drill_filters,
                "custom_predicate": snap_custom_pred,
                "expected_rows": expected_cnt,
                "actual_rows": actual_cnt,
                "parity_status": "OK" if parity_ok else "MISMATCH",
                "format": resolved_fmt,
                "elapsed_sec": round(elapsed, 2),
                "case_insensitive": bool(opt_case_ins),
            }
            write_export_audit_json(out_file, _audit_meta)
            st.success(f"{parity_msg} | Saved to `{out_file}` (+ `.meta.json` audit) | Elapsed: {elapsed:.2f} s")
            if expected_cnt <= CONFIG.inline_detail_download_max_rows and out_file.exists():
                mime_map = {
                    "csv": "text/csv",
                    "csv.gz": "application/gzip",
                    "xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                }
                st.download_button(
                    label=f"Download {out_file.name} ({format_in(actual_cnt)} rows)",
                    data=out_file.read_bytes(),
                    file_name=out_file.name,
                    mime=mime_map.get(resolved_fmt, "application/octet-stream"),
                    use_container_width=True,
                )
            elif expected_cnt > CONFIG.inline_detail_download_max_rows:
                st.caption(
                    f"File saved directly to disk (`{out_file}`) because {format_in(expected_cnt)} rows "
                    f"exceeds inline browser download limit ({format_in(CONFIG.inline_detail_download_max_rows)})."
                )

        st.markdown("---")
        st.markdown("##### 3. Executed Parameterized DuckDB SQL")
        st.code(inline_sql_params(sql, params), language="sql")

    with tab_audit:
        st.markdown("##### Data Quality & Completeness Audit (Authentic Source Data)")
        st.caption("Checks empty 0-row files, duplicate `ACCT_ID`s, unmapped `DIV_CODE`s, blank/null %, and `LOAD` vs `LOAD_KW` conversion.")
        if st.button("Run Data Quality Audit", key="btn_run_dq_audit", type="primary"):
            with st.spinner(f"Auditing {format_in(len(active_files))} active file(s)..."):
                st.session_state["dq_audit_result"] = run_data_quality_audit(
                    con, active_files, has_mapping=bool(active_mapping_path), config=ACTIVE_CONFIG
                )
        if "dq_audit_result" in st.session_state:
            aud = st.session_state["dq_audit_result"]
            ak1, ak2, ak3, ak4 = st.columns(4)
            ak1.metric("Total Rows", format_in(aud["total_rows"]))
            ak2.metric("Empty Files Skipped", format_in(aud["skipped_empty"]))
            ak3.metric("Duplicate ACCT_IDs", format_in(aud["duplicate_acct_count"]))
            ak4.metric("Unmapped DIV_CODEs", format_in(aud["unmapped_div_count"]))
            if not aud["column_null_df"].empty:
                st.markdown("**Key Column Completeness**")
                st.dataframe(aud["column_null_df"], use_container_width=True, hide_index=True)
            if not aud["load_unit_df"].empty:
                st.markdown("**LOAD vs LOAD_KW Conversion Breakdown**")
                st.dataframe(aud["load_unit_df"], use_container_width=True, hide_index=True)
            if not aud["unmapped_div_df"].empty:
                st.markdown("**Top Unmapped Division Codes**")
                st.dataframe(aud["unmapped_div_df"], use_container_width=True, hide_index=True)

    with tab_mom:
        st.markdown("##### Month-over-Month (MoM) Comparison (Rule #15 Interactive Folder Pick)")
        st.caption("Select a previous-period folder explicitly to compare Consumers, Billed, Paid, and Outstanding side-by-side.")
        mm1, mm2, mm3 = st.columns([2.5, 1.0, 1.2])
        with mm1:
            mom_prev_dir = st.text_input(
                "Previous period folder path:",
                value=st.session_state.get("mom_prev_dir", ""),
                key="mom_prev_dir_input",
                placeholder="Paste or browse previous period folder (e.g. D:\\Master Data\\102026)...",
            ).strip()
            st.session_state["mom_prev_dir"] = mom_prev_dir
        with mm2:
            if st.button("Browse Prev Folder", key="btn_browse_mom", use_container_width=True):
                picked_prev = pick_folder_dialog("Select Previous Period Master Folder", initial_dir=mom_prev_dir or active_data_dir)
                if picked_prev:
                    st.session_state["mom_prev_dir"] = picked_prev
                    st.rerun()
        with mm3:
            mom_group = st.selectbox("Group by:", options=[c for c in ("DISCOM", "ZONE_NAME", "CIRCLE_NAME", "SUPPLY_TYPE", "BILL_CYC_CD") if c in ALL_SELECTABLE_FIELDS], index=0, key="mom_group_sel")
        if st.button("Run MoM Comparison", key="btn_run_mom", type="primary"):
            ok_p, err_p, prev_cat = validate_source_folder(mom_prev_dir, CONFIG.file_glob_pattern)
            if not ok_p:
                st.error(err_p)
            else:
                prev_files = prev_cat["filepath"].tolist()
                with st.spinner("Computing authentic Month-over-Month deltas in DuckDB..."):
                    st.session_state["mom_result"] = run_mom_comparison(
                        con, active_files, prev_files, group_field=mom_group, filters=snap_filters, custom_predicate=snap_custom_pred, config=ACTIVE_CONFIG
                    )
        if "mom_result" in st.session_state:
            mdf = st.session_state["mom_result"]
            if mdf.empty:
                st.info("No matching records found for comparison.")
            else:
                st.dataframe(mdf, use_container_width=True, hide_index=True)
                st.download_button(
                    "Download MoM Comparison CSV",
                    data=mdf.to_csv(index=False).encode("utf-8"),
                    file_name=f"UPPCL_MoM_Comparison_{time.strftime('%Y%m%d_%H%M%S')}.csv",
                    mime="text/csv",
                )
