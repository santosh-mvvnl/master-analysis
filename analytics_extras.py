r"""
Extended Analytics Utilities for UPPCL Master Billing Analysis.

Provides:
  - Saved Queries / Named Presets & Query History persistence (JSON)
  - Derived Utility Billing KPIs (Collection Efficiency %, % Share, Avg Load KW, Avg Arrear)
  - Data Quality & Completeness Audit (empty files, unmapped divisions, duplicate ACCT_ID, null %)
  - Month-over-Month (MoM) authentic comparative summary
  - Pre-download CSV size estimation
  - Export Audit Trail sidecar (`.meta.json`) and Excel `Export Audit` worksheet
"""

from __future__ import annotations

import json
import logging
import os
import time
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

import duckdb
import openpyxl
from openpyxl.styles import Font, PatternFill
import pandas as pd

from config import CONFIG, AppConfig
from duckdb_pivot_engine import (
    _build_files_from_clause,
    _build_where_clause,
    _field_expr,
    filter_nonempty_files,
    format_in,
    quote_ident,
)

logger = logging.getLogger(__name__)

_MAX_HISTORY = 30


# ----------------- 1. SAVED QUERIES / PRESETS & HISTORY -----------------
def _default_store() -> Dict[str, Any]:
    return {"presets": {}, "history": []}


def load_saved_queries(store_path: Optional[Path] = None) -> Dict[str, Any]:
    path = Path(store_path) if store_path else CONFIG.saved_queries_path
    if not path.is_file():
        return _default_store()
    try:
        with open(path, "r", encoding="utf-8") as fh:
            data = json.load(fh)
        if not isinstance(data, dict):
            return _default_store()
        data.setdefault("presets", {})
        data.setdefault("history", [])
        return data
    except Exception as exc:
        logger.warning("Could not read saved queries from %s: %s", path, exc)
        return _default_store()


def _write_store(data: Dict[str, Any], store_path: Optional[Path] = None) -> Path:
    path = Path(store_path) if store_path else CONFIG.saved_queries_path
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(".json.tmp")
    with open(tmp, "w", encoding="utf-8") as fh:
        json.dump(data, fh, indent=2)
    os.replace(tmp, path)
    return path


def save_query_preset(name: str, payload: Dict[str, Any], store_path: Optional[Path] = None) -> Path:
    clean_name = str(name or "").strip()
    if not clean_name:
        raise ValueError("Preset name cannot be empty.")
    data = load_saved_queries(store_path)
    entry = dict(payload)
    entry["saved_at"] = time.strftime("%Y-%m-%d %H:%M:%S")
    data["presets"][clean_name] = entry
    return _write_store(data, store_path)


def delete_query_preset(name: str, store_path: Optional[Path] = None) -> bool:
    data = load_saved_queries(store_path)
    if name not in data["presets"]:
        return False
    del data["presets"][name]
    _write_store(data, store_path)
    return True


def append_query_history(entry: Dict[str, Any], store_path: Optional[Path] = None) -> None:
    data = load_saved_queries(store_path)
    rec = dict(entry)
    rec["run_at"] = time.strftime("%Y-%m-%d %H:%M:%S")
    hist: List[Dict[str, Any]] = list(data.get("history", []))
    hist.insert(0, rec)
    data["history"] = hist[:_MAX_HISTORY]
    try:
        _write_store(data, store_path)
    except Exception as exc:
        logger.debug("Query history persist skipped: %s", exc)


# ----------------- 2. DERIVED UTILITY BILLING KPIS -----------------
def apply_derived_kpis(
    df: pd.DataFrame,
    value_specs: Sequence[Dict[str, str]],
    include_share_pct: bool = True,
    include_collection_eff: bool = True,
    include_avg_per_consumer: bool = True,
) -> pd.DataFrame:
    """
    Appends authentic ratio/percentage KPI columns derived purely from the
    summary DataFrame's existing aggregated sums & counts (zero synthetic data).
    """
    if df is None or df.empty:
        return df.copy() if isinstance(df, pd.DataFrame) else pd.DataFrame()

    out = df.copy()

    def _find_col(field_upper: str, agg_tokens: Sequence[str]) -> Optional[str]:
        for s in value_specs:
            alias = s.get("alias", "")
            label = s.get("label", "")
            col = alias if alias in out.columns else (label if label in out.columns else None)
            if not col:
                continue
            if str(s.get("field", "")).upper() == field_upper and any(t in str(s.get("agg", "")).upper() for t in agg_tokens):
                return col
        return None

    cnt_col = None
    for s in value_specs:
        if "COUNT" in str(s.get("agg", "")).upper() and "DISTINCT" not in str(s.get("agg", "")).upper():
            c = s.get("alias", "") if s.get("alias", "") in out.columns else (s.get("label", "") if s.get("label", "") in out.columns else None)
            if c:
                cnt_col = c
                break

    if include_share_pct and cnt_col:
        tot = float(pd.to_numeric(out[cnt_col], errors="coerce").fillna(0).sum())
        if tot > 0:
            out["% Share of Consumers"] = (pd.to_numeric(out[cnt_col], errors="coerce").fillna(0) / tot * 100.0).round(2)

    billed_col = _find_col("BILLED_AMOUNT", ("SUM",))
    paid_col = _find_col("TOTAL_PAY_AMT", ("SUM",)) or _find_col("PAY_AMT", ("SUM",))
    if include_collection_eff and billed_col and paid_col:
        b = pd.to_numeric(out[billed_col], errors="coerce").replace(0, pd.NA)
        p = pd.to_numeric(out[paid_col], errors="coerce")
        out["Collection Efficiency (%)"] = (p / b * 100.0).astype("Float64").round(2)

    arrear_col = _find_col("TOTAL_OUTSTANDING", ("SUM",)) or _find_col("ARREAR", ("SUM",))
    if include_avg_per_consumer and cnt_col and arrear_col:
        c_num = pd.to_numeric(out[cnt_col], errors="coerce").replace(0, pd.NA)
        a_num = pd.to_numeric(out[arrear_col], errors="coerce")
        out["Avg Dues per Consumer (INR)"] = (a_num / c_num).astype("Float64").round(2)

    load_col = _find_col("LOAD_KW", ("SUM",))
    if include_avg_per_consumer and cnt_col and load_col:
        c_num = pd.to_numeric(out[cnt_col], errors="coerce").replace(0, pd.NA)
        l_num = pd.to_numeric(out[load_col], errors="coerce")
        out["Avg Load (KW)"] = (l_num / c_num).astype("Float64").round(2)

    return out


# ----------------- 3. DATA QUALITY & COMPLETENESS AUDIT -----------------
def run_data_quality_audit(
    con: duckdb.DuckDBPyConnection,
    file_list: Sequence[str],
    has_mapping: bool = True,
    key_columns: Optional[Sequence[str]] = None,
    config: AppConfig = CONFIG,
) -> Dict[str, Any]:
    """
    Runs a pure authentic data-quality audit over `file_list` (CSV/CSV.GZ or Parquet):
    empty file count, total rows, duplicate ACCT_ID count, unmapped DIV_CODEs,
    blank/null % per key column, and LOAD vs LOAD_KW unit breakdown.
    """
    t0 = time.perf_counter()
    nonempty, skipped_empty = filter_nonempty_files(file_list)
    if not nonempty:
        return {
            "total_files": len(file_list),
            "nonempty_files": 0,
            "skipped_empty": skipped_empty,
            "total_rows": 0,
            "elapsed_sec": 0.0,
            "column_null_df": pd.DataFrame(),
            "unmapped_div_df": pd.DataFrame(),
            "load_unit_df": pd.DataFrame(),
            "distinct_acct_id": 0,
            "duplicate_acct_count": 0,
        }

    from_clause = _build_files_from_clause(nonempty, needs_admin_join=False, union_by_name=False)
    try:
        cols_present = {
            str(r[0]).upper(): str(r[0])
            for r in con.execute(f"DESCRIBE SELECT * {from_clause} LIMIT 0").fetchall()
        }
    except Exception:
        from_clause = _build_files_from_clause(nonempty, needs_admin_join=False, union_by_name=True)
        cols_present = {
            str(r[0]).upper(): str(r[0])
            for r in con.execute(f"DESCRIBE SELECT * {from_clause} LIMIT 0").fetchall()
        }

    audit_cols = [cols_present[c.upper()] for c in (key_columns or config.key_audit_columns) if c.upper() in cols_present]

    sel_parts = ["COUNT(*) AS __tot__"]
    if "ACCT_ID" in cols_present:
        sel_parts.append(f"COUNT(DISTINCT NULLIF(TRIM(CAST(d.{quote_ident(cols_present['ACCT_ID'])} AS VARCHAR)), '')) AS __dist_acct__")
    for idx, col in enumerate(audit_cols):
        sel_parts.append(
            f"SUM(CASE WHEN NULLIF(TRIM(CAST(d.{quote_ident(col)} AS VARCHAR)), '') IS NULL THEN 1 ELSE 0 END) AS __null_{idx}__"
        )

    row = con.execute(f"SELECT {', '.join(sel_parts)} {from_clause}").fetchone()
    total_rows = int(row[0]) if row else 0
    pos = 1
    distinct_acct = 0
    if "ACCT_ID" in cols_present:
        distinct_acct = int(row[pos] or 0) if row else 0
        pos += 1

    null_rows = []
    for idx, col in enumerate(audit_cols):
        n_null = int(row[pos + idx] or 0) if row else 0
        pct = (n_null / total_rows * 100.0) if total_rows > 0 else 0.0
        null_rows.append({"Column": col, "Total Rows": total_rows, "Blank / Null Count": n_null, "Blank %": round(pct, 2)})
    column_null_df = pd.DataFrame(null_rows)

    unmapped_div_df = pd.DataFrame()
    if has_mapping and "DIV_CODE" in cols_present:
        div_col = quote_ident(cols_present["DIV_CODE"])
        unmapped_div_df = con.execute(
            f"""
            SELECT UPPER(TRIM(CAST(d.{div_col} AS VARCHAR))) AS "DIV_CODE",
                   COUNT(*) AS "Consumer Count"
            {from_clause}
            LEFT JOIN div_map m ON UPPER(TRIM(CAST(d.{div_col} AS VARCHAR))) = m."DIV_CODE"
            WHERE m."DIV_CODE" IS NULL AND NULLIF(TRIM(CAST(d.{div_col} AS VARCHAR)), '') IS NOT NULL
            GROUP BY 1
            ORDER BY 2 DESC
            LIMIT 100
            """
        ).df()

    load_unit_df = pd.DataFrame()
    if "LOAD" in cols_present and "LOAD_UNIT" in cols_present:
        load_kw_sql = _field_expr("LOAD_KW", config=config)
        lu_col = quote_ident(cols_present["LOAD_UNIT"])
        ld_col = quote_ident(cols_present["LOAD"])
        load_unit_df = con.execute(
            f"""
            SELECT COALESCE(NULLIF(UPPER(TRIM(CAST(d.{lu_col} AS VARCHAR))), ''), '-') AS "LOAD_UNIT",
                   COUNT(*) AS "Consumers",
                   SUM(CASE WHEN TRY_CAST(TRIM(CAST(d.{ld_col} AS VARCHAR)) AS DOUBLE) >= 5 THEN 1 ELSE 0 END) AS "Raw LOAD >= 5",
                   SUM(CASE WHEN TRY_CAST({load_kw_sql} AS DOUBLE) >= 5 THEN 1 ELSE 0 END) AS "Converted LOAD_KW >= 5"
            {from_clause}
            GROUP BY 1
            ORDER BY 2 DESC
            """
        ).df()

    return {
        "total_files": len(file_list),
        "nonempty_files": len(nonempty),
        "skipped_empty": skipped_empty,
        "total_rows": total_rows,
        "distinct_acct_id": distinct_acct,
        "duplicate_acct_count": max(0, total_rows - distinct_acct) if "ACCT_ID" in cols_present else 0,
        "unmapped_div_count": int(len(unmapped_div_df)),
        "unmapped_div_df": unmapped_div_df,
        "column_null_df": column_null_df,
        "load_unit_df": load_unit_df,
        "elapsed_sec": time.perf_counter() - t0,
    }


# ----------------- 4. MONTH-OVER-MONTH (MoM) COMPARISON -----------------
def run_mom_comparison(
    con: duckdb.DuckDBPyConnection,
    curr_files: Sequence[str],
    prev_files: Sequence[str],
    group_field: str = "DISCOM",
    filters: Optional[Sequence[Dict[str, Any]]] = None,
    custom_predicate: Optional[str] = None,
    config: AppConfig = CONFIG,
) -> pd.DataFrame:
    """
    Computes side-by-side authentic comparison between Current and Previous period datasets
    for Consumer Count, Billed Amount, Paid Amount, and Total Outstanding.
    """
    def _agg(flist: Sequence[str], suffix: str) -> pd.DataFrame:
        nonempty, _ = filter_nonempty_files(flist)
        if not nonempty:
            return pd.DataFrame()
        from_c = _build_files_from_clause(nonempty, needs_admin_join=True, union_by_name=False)
        where_c, params = _build_where_clause(filters=filters, custom_predicate=custom_predicate, config=config)
        g_expr = _field_expr(group_field, config=config)
        cols_set = {
            str(r[0]).upper()
            for r in con.execute(f"DESCRIBE SELECT * {_build_files_from_clause(nonempty[:1], needs_admin_join=False)} LIMIT 0").fetchall()
        }
        def _num_sum(col: str, alias: str) -> str:
            if col in cols_set:
                return f'COALESCE(SUM(TRY_CAST(d.{quote_ident(col)} AS DOUBLE)), 0) AS "{alias}"'
            return f'CAST(0 AS DOUBLE) AS "{alias}"'
        sql = (
            f"SELECT {g_expr} AS {quote_ident(group_field)}, "
            f'COUNT(*) AS "Consumers_{suffix}", '
            f'{_num_sum("BILLED_AMOUNT", f"Billed_{suffix}")}, '
            f'{_num_sum("TOTAL_PAY_AMT", f"Paid_{suffix}")}, '
            f'{_num_sum("TOTAL_OUTSTANDING", f"Outstanding_{suffix}")} '
            f"{from_c}{where_c} GROUP BY 1 ORDER BY 1"
        )
        return con.execute(sql, params).df()

    df_curr = _agg(curr_files, "Curr")
    df_prev = _agg(prev_files, "Prev")
    if df_curr.empty and df_prev.empty:
        return pd.DataFrame()
    merged = pd.merge(df_curr, df_prev, on=group_field, how="outer")
    for base in ("Consumers", "Billed", "Paid", "Outstanding"):
        c_col, p_col = f"{base}_Curr", f"{base}_Prev"
        if c_col not in merged.columns:
            merged[c_col] = 0.0
        if p_col not in merged.columns:
            merged[p_col] = 0.0
        merged[c_col] = pd.to_numeric(merged[c_col], errors="coerce").fillna(0.0)
        merged[p_col] = pd.to_numeric(merged[p_col], errors="coerce").fillna(0.0)
        merged[f"{base}_Diff"] = merged[c_col] - merged[p_col]
        merged[f"{base}_Pct_Chg"] = (
            merged[f"{base}_Diff"] / merged[p_col].replace(0, pd.NA) * 100.0
        ).astype("Float64").round(2)
    return merged.sort_values(by=group_field).reset_index(drop=True)


# ----------------- 5. PRE-DOWNLOAD SIZE ESTIMATE & EXPORT AUDIT -----------------
def estimate_csv_download_mb(row_count: int, col_count: int, avg_bytes_per_cell: float = 11.5) -> float:
    """Rough uncompressed CSV size estimate (MB) to warn users before huge downloads."""
    return max(0.0, (max(0, int(row_count)) * max(1, int(col_count)) * avg_bytes_per_cell) / (1024 * 1024))


def write_export_audit_json(export_path: Path, audit_meta: Dict[str, Any]) -> Path:
    """Writes a lightweight `.meta.json` sidecar alongside an exported report."""
    meta_path = Path(str(export_path) + ".meta.json")
    payload = {
        "export_file": str(export_path),
        "generated_at": time.strftime("%Y-%m-%d %H:%M:%S"),
        **audit_meta,
    }
    with open(meta_path, "w", encoding="utf-8") as fh:
        json.dump(payload, fh, indent=2, default=str)
    return meta_path


def append_audit_sheet_to_xlsx(xlsx_path: Path, audit_meta: Dict[str, Any]) -> None:
    """Appends an `Export Audit` worksheet to an existing `.xlsx` workbook."""
    if not xlsx_path.is_file():
        return
    wb = openpyxl.load_workbook(xlsx_path)
    if "Export Audit" in wb.sheetnames:
        del wb["Export Audit"]
    ws = wb.create_sheet("Export Audit")
    hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    hdr_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    ws.append(["Audit Field", "Value"])
    for ci in (1, 2):
        c = ws.cell(row=1, column=ci)
        c.font, c.fill = hdr_font, hdr_fill
    for k, v in audit_meta.items():
        ws.append([str(k), json.dumps(v, default=str) if isinstance(v, (dict, list)) else str(v)])
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 78
    wb.save(xlsx_path)
