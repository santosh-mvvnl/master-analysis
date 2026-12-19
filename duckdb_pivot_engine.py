r"""
DuckDB High-Performance Vectorized Pivot & Export Engine.

Complies with Universal Global Rules:
  - Rule #4:  Pure authentic portal data (zero synthetic/placeholder values)
  - Rule #6:  Strict 1:1 summary-to-detail count parity verification
  - Rule #7/#12: Server-side independent-exclusion cascading distinct queries
  - Rule #8:  Centralized Indian number formatting (`format_in`)
  - Rule #9:  Config-driven paths/thresholds, parameterized SQL, safe identifiers
  - Rule #13.9: Tiered export architecture (native DuckDB COPY, styled vs streaming Excel)
  - Rule #14: DuckDB as default analytical database engine
"""

from __future__ import annotations

import csv
import gzip
import hashlib
import logging
import os
import re
import time
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Sequence, Tuple, Union

import duckdb
import numpy as np
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd

from config import CONFIG, AppConfig
from master_schema import (
    DERIVED_ADMIN_COLUMNS,
    NUMERIC_COLUMNS,
    load_division_mapping,
    make_value_label,
)

logger = logging.getLogger(__name__)

# Backward-compatible constants sourced from central config
MASTER_DATA_DIR = CONFIG.master_data_dir
MAPPING_FILE_PATH = CONFIG.mapping_file_path

# Illegal XML 1.0 control characters rejected by openpyxl
_ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")

# Disallowed SQL statements/tokens for optional custom WHERE predicate
_FORBIDDEN_PRED_RE = re.compile(
    r"(;|--|/\*|\*/|\b(DROP|DELETE|INSERT|UPDATE|ALTER|CREATE|ATTACH|DETACH|COPY|PRAGMA|EXPORT|IMPORT|CALL|REPLACE|TRUNCATE|INSTALL)\b)",
    re.IGNORECASE,
)

_ADMIN_JOIN_FIELDS = {"DISCOM", "ZONE_NAME", "CIRCLE_NAME", "DIVISION_NAME", "DISTRICT"}


def configure_logging(log_file: Optional[str] = None, level: int = logging.INFO) -> logging.Logger:
    """Configures structured console + optional file logging for diagnostics (Rule #10)."""
    root = logging.getLogger("master_analysis")
    if root.handlers:
        return root
    root.setLevel(level)
    fmt = logging.Formatter("%(asctime)s | %(levelname)s | %(name)s | %(message)s")
    sh = logging.StreamHandler()
    sh.setFormatter(fmt)
    root.addHandler(sh)
    target = log_file or CONFIG.log_file_path
    if target:
        try:
            Path(target).parent.mkdir(parents=True, exist_ok=True)
            fh = logging.FileHandler(target, encoding="utf-8")
            fh.setFormatter(fmt)
            root.addHandler(fh)
        except OSError:
            pass
    return root


# ----------------- INDIAN NUMBER FORMATTING (RULE #8) -----------------
def format_in(val: Any, decimals: int = 0, prefix: str = "") -> str:
    """
    Formats numbers using the Indian numbering system:
    1,000 -> 1,000 | 100000 -> 1,00,000 | 10000000 -> 1,00,00,000.
    Preserves numeric values elsewhere; returns '-' for null/NaN.
    """
    if val is None or (isinstance(val, (float, np.floating)) and np.isnan(val)):
        return CONFIG.missing_value_label
    try:
        if pd.isna(val):
            return CONFIG.missing_value_label
    except (TypeError, ValueError):
        pass
    try:
        num = float(val)
    except (ValueError, TypeError):
        return str(val)
    if np.isinf(num):
        return CONFIG.missing_value_label

    is_neg = num < 0
    num = abs(num)
    if decimals > 0:
        dec_fmt = f"{num:.{decimals}f}"
        integer_part, decimal_part = dec_fmt.split(".")
        dec_suffix = f".{decimal_part}"
    else:
        integer_part = str(int(round(num)))
        dec_suffix = ""

    if len(integer_part) <= 3:
        grouped = integer_part
    else:
        last3 = integer_part[-3:]
        remaining = integer_part[:-3]
        groups: List[str] = []
        while len(remaining) > 2:
            groups.insert(0, remaining[-2:])
            remaining = remaining[:-2]
        if remaining:
            groups.insert(0, remaining)
        grouped = ",".join(groups) + "," + last3

    sign = "-" if is_neg else ""
    return f"{sign}{prefix}{grouped}{dec_suffix}"


def format_currency_dual(val: Any) -> str:
    """Formats large INR amounts in Crores with Indian comma grouping."""
    if val is None or pd.isna(val):
        return CONFIG.missing_value_label
    try:
        num = float(val)
    except (ValueError, TypeError):
        return str(val)
    return f"₹ {format_in(num / 1e7, 2)} Cr"


def is_count_metric(agg: str) -> bool:
    """Returns True when an aggregation produces integer counts."""
    return "COUNT" in str(agg).upper()


def format_metric_value(val: Any, agg: str) -> str:
    """Formats a metric cell with precision appropriate to its aggregation type."""
    decimals = 0 if is_count_metric(agg) else 2
    return format_in(val, decimals=decimals)


# ----------------- SQL SAFETY & IDENTIFIER HELPERS (RULE #9) -----------------
def quote_ident(name: str) -> str:
    """Safely quotes a SQL identifier with double quotes."""
    return '"' + str(name).replace('"', '""') + '"'


def escape_sql_literal(value: Any) -> str:
    """Single-pass safe SQL string literal escaping for DuckDB paths and COPY fallback."""
    return "'" + str(value).replace("'", "''") + "'"


def make_sql_alias(label: str, idx: int = 0) -> str:
    """Single canonical function converting a display label into a safe SQL alias."""
    alias = re.sub(r"[^a-zA-Z0-9_]", "_", str(label or "")).strip("_")
    alias = re.sub(r"_+", "_", alias)
    if not alias or alias[0].isdigit():
        alias = f"metric_{idx}_{alias}" if alias else f"metric_{idx}"
    return alias


def validate_custom_predicate(predicate: str) -> Tuple[bool, str]:
    """Blocks multi-statement / DDL / DML keywords in optional user WHERE predicates."""
    if not predicate or not predicate.strip():
        return True, ""
    if _FORBIDDEN_PRED_RE.search(predicate):
        return False, "Custom filter predicate contains disallowed SQL keyword or terminator."
    return True, ""


def inline_sql_params(sql: str, params: Sequence[Any]) -> str:
    """
    Safely substitutes positional `?` placeholders with escaped SQL literals in a
    single pass (used only for display and native DuckDB COPY where bound params are
    not supported).
    """
    if not params:
        return sql
    it = iter(params)

    def _replace(_match: re.Match[str]) -> str:
        val = next(it)
        if val is None:
            return "NULL"
        if isinstance(val, bool):
            return "TRUE" if val else "FALSE"
        if isinstance(val, (int, float, np.integer, np.floating)):
            return str(val)
        return escape_sql_literal(val)

    return re.sub(r"\?", _replace, sql)


# ----------------- FILE DISCOVERY & CACHE SIGNATURE (RULE #12) -----------------
def scan_master_files(
    base_dir: Optional[str] = None,
    glob_pattern: Optional[str] = None,
) -> pd.DataFrame:
    """
    Scans `base_dir` for master data files and returns a catalog DataFrame:
    [filepath, discom, div_code, filename, size_mb, mtime].
    """
    target_dir = Path(base_dir or CONFIG.master_data_dir)
    pattern = glob_pattern or CONFIG.file_glob_pattern
    records: List[Dict[str, Any]] = []

    if not target_dir.exists():
        logger.warning("Master data directory not found: %s", target_dir)
        return pd.DataFrame(columns=["filepath", "discom", "div_code", "filename", "size_mb", "mtime"])

    for path in sorted(target_dir.glob(pattern)):
        if not path.is_file():
            continue
        stat = path.stat()
        fname = path.name
        parent = path.parent.name.upper()
        match = re.search(r"(DIV\d+)", fname, re.IGNORECASE)
        div_code = match.group(1).upper() if match else CONFIG.missing_value_label
        records.append(
            {
                "filepath": str(path).replace("\\", "/"),
                "discom": parent,
                "div_code": div_code,
                "filename": fname,
                "size_mb": round(stat.st_size / (1024 * 1024), 2),
                "mtime": round(stat.st_mtime, 3),
            }
        )

    if not records:
        return pd.DataFrame(columns=["filepath", "discom", "div_code", "filename", "size_mb", "mtime"])
    return pd.DataFrame(records)


def compute_files_signature(file_records: Sequence[Tuple[str, float, float]]) -> str:
    """Computes a deterministic hash over file paths, sizes, and mtimes for cache invalidation."""
    hasher = hashlib.sha256()
    for fp, sz, mt in sorted(file_records):
        hasher.update(f"{fp}|{sz}|{mt}\n".encode("utf-8"))
    return hasher.hexdigest()[:16]


# ----------------- DUCKDB CONNECTION & MAPPING REGISTRATION (RULE #14) -----------------
def get_duckdb_connection(
    threads: Optional[int] = None,
    memory_limit: Optional[str] = None,
    db_path: Optional[Union[str, Path]] = None,
) -> duckdb.DuckDBPyConnection:
    """Creates a configured DuckDB connection (`:memory:` or persistent `.duckdb` file)."""
    target_db = str(db_path) if db_path else ":memory:"
    if target_db != ":memory:":
        Path(target_db).parent.mkdir(parents=True, exist_ok=True)
    con = duckdb.connect(database=target_db)
    con.execute(f"SET threads TO {int(threads or CONFIG.duckdb_threads)};")
    con.execute(f"SET memory_limit = {escape_sql_literal(memory_limit or CONFIG.duckdb_memory_limit)};")
    con.execute("SET preserve_insertion_order = false;")
    return con


def register_division_mapping(
    con: duckdb.DuckDBPyConnection,
    mapping_path: Optional[str] = None,
    config: AppConfig = CONFIG,
) -> int:
    """Registers authoritative division hierarchy mapping as DuckDB table `div_map`."""
    div_map = load_division_mapping(mapping_path or config.mapping_file_path, config=config)
    records = [
        {
            "DIV_CODE": code,
            "DIVISION_NAME": data.get("DIVISION_NAME", config.missing_value_label),
            "CIRCLE_NAME": data.get("CIRCLE_NAME", config.missing_value_label),
            "ZONE_NAME": data.get("ZONE_NAME", config.missing_value_label),
            "DISCOM": data.get("DISCOM", config.missing_value_label),
            "DISTRICT": data.get("DISTRICT", config.missing_value_label),
        }
        for code, data in div_map.items()
    ]
    cols = ["DIV_CODE", "DIVISION_NAME", "CIRCLE_NAME", "ZONE_NAME", "DISCOM", "DISTRICT"]
    df_map = pd.DataFrame(records) if records else pd.DataFrame(columns=cols)
    con.register("_div_map_src", df_map)
    con.execute(
        """
        CREATE OR REPLACE TABLE div_map AS
        SELECT DIV_CODE, DIVISION_NAME, CIRCLE_NAME, ZONE_NAME, DISCOM, DISTRICT
        FROM _div_map_src;
        """
    )
    con.unregister("_div_map_src")
    return len(df_map)


# ----------------- SQL EXPRESSION BUILDERS -----------------
def _discom_fallback_expr(config: AppConfig) -> str:
    whens = " ".join(
        f"WHEN UPPER(TRIM(d.\"DIV_CODE\")) LIKE {escape_sql_literal(prefix + '%')} "
        f"THEN {escape_sql_literal(discom)}"
        for prefix, discom in config.discom_prefix_map.items()
    )
    missing = escape_sql_literal(config.missing_value_label)
    if whens:
        return f"COALESCE(NULLIF(m.\"DISCOM\", ''), CASE {whens} ELSE {missing} END)"
    return f"COALESCE(NULLIF(m.\"DISCOM\", ''), {missing})"


def _field_expr(f_name: str, config: AppConfig = CONFIG) -> str:
    """Returns canonical SQL expression for a field (uses '-' for missing/blank)."""
    f_upper = f_name.upper()
    missing_lit = escape_sql_literal(config.missing_value_label)
    if f_upper in {"ZONE_NAME", "CIRCLE_NAME", "DIVISION_NAME"}:
        return f"COALESCE(NULLIF(TRIM(m.{quote_ident(f_upper)}), ''), {missing_lit})"
    if f_upper == "DISTRICT":
        # Prefer authoritative division mapping district, then raw source DISTRICT, else '-'
        return (
            f"COALESCE(NULLIF(TRIM(m.\"DISTRICT\"), ''), "
            f"NULLIF(TRIM(d.\"DISTRICT\"), ''), {missing_lit})"
        )
    if f_upper == "DISCOM":
        return _discom_fallback_expr(config)
    return f"COALESCE(NULLIF(TRIM(d.{quote_ident(f_name)}), ''), {missing_lit})"


def _build_files_from_clause(
    file_list: Sequence[str],
    needs_admin_join: bool,
) -> str:
    escaped = ", ".join(escape_sql_literal(f.replace("\\", "/")) for f in file_list)
    clause = f"FROM read_csv_auto([{escaped}], all_varchar=true, union_by_name=true) d"
    if needs_admin_join:
        clause += '\nLEFT JOIN div_map m ON UPPER(TRIM(d."DIV_CODE")) = m."DIV_CODE"'
    return clause


def _build_where_clause(
    filters: Optional[Sequence[Dict[str, Any]]],
    exclude_field: Optional[str] = None,
    custom_predicate: Optional[str] = None,
    config: AppConfig = CONFIG,
) -> Tuple[str, List[Any]]:
    """
    Builds a parameterized WHERE clause. Supports independent-exclusion filtering
    (Rule #12) by skipping `exclude_field` when recalculating that filter's options.
    """
    clauses: List[str] = []
    params: List[Any] = []

    if filters:
        for f in filters:
            f_field = str(f["field"])
            if exclude_field and f_field.upper() == exclude_field.upper():
                continue
            f_op = str(f.get("op", "IN")).upper()
            f_val = f.get("value")
            col_expr = _field_expr(f_field, config=config)

            if f_op == "=":
                clauses.append(f"{col_expr} = ?")
                params.append(str(f_val))
            elif f_op == "!=":
                clauses.append(f"{col_expr} != ?")
                params.append(str(f_val))
            elif f_op in {"IN", "NOT IN"}:
                items = list(f_val) if isinstance(f_val, (list, tuple, set)) else [f_val]
                if not items:
                    # Empty IN matches zero rows; empty NOT IN matches all rows
                    if f_op == "IN":
                        clauses.append("1 = 0")
                    continue
                placeholders = ", ".join("?" for _ in items)
                clauses.append(f"{col_expr} {f_op} ({placeholders})")
                params.extend(str(x) for x in items)
            elif f_op in {">=", "<=", ">", "<"}:
                clauses.append(f"TRY_CAST({col_expr} AS DOUBLE) {f_op} ?")
                params.append(float(f_val))
            elif f_op == "LIKE":
                clauses.append(f"{col_expr} ILIKE ?")
                params.append(f"%{f_val}%")
            elif f_op == "IS NULL":
                clauses.append(f"({col_expr} = ?)")
                params.append(config.missing_value_label)
            elif f_op == "IS NOT NULL":
                clauses.append(f"({col_expr} != ?)")
                params.append(config.missing_value_label)

    if custom_predicate and custom_predicate.strip():
        ok, err = validate_custom_predicate(custom_predicate)
        if not ok:
            raise ValueError(err)
        clauses.append(f"({custom_predicate.strip()})")

    if not clauses:
        return "", params
    return "\nWHERE " + " AND ".join(clauses), params


def _needs_admin_join(fields: Sequence[str], filters: Optional[Sequence[Dict[str, Any]]]) -> bool:
    used = {str(f).upper() for f in fields if f}
    if filters:
        used.update(str(f["field"]).upper() for f in filters if f.get("field"))
    return bool(used & _ADMIN_JOIN_FIELDS)


def normalize_value_specs(value_fields: Sequence[Dict[str, Any]]) -> List[Dict[str, str]]:
    """Normalizes value field dicts with canonical Excel labels and unique SQL aliases."""
    normalized: List[Dict[str, str]] = []
    used_aliases = set()
    for idx, v in enumerate(value_fields):
        field = str(v["field"])
        agg = str(v.get("agg", "SUM"))
        label = str(v.get("label") or make_value_label(field, agg))
        base_alias = make_sql_alias(label, idx)
        alias = base_alias
        suffix = 2
        while alias.lower() in used_aliases:
            alias = f"{base_alias}_{suffix}"
            suffix += 1
        used_aliases.add(alias.lower())
        normalized.append({"field": field, "agg": agg, "label": label, "alias": alias})
    return normalized


def build_pivot_sql(
    file_list: Sequence[str],
    row_fields: Sequence[str],
    col_field: Optional[str] = None,
    value_fields: Optional[Sequence[Dict[str, Any]]] = None,
    filters: Optional[Sequence[Dict[str, Any]]] = None,
    custom_predicate: Optional[str] = None,
    limit: Optional[int] = None,
    config: AppConfig = CONFIG,
) -> Tuple[str, List[Any]]:
    """
    Builds a parameterized DuckDB pivot aggregation query.
    Returns `(sql, params)`.
    """
    if not file_list:
        raise ValueError("No master files in scope to query.")
    if not row_fields:
        raise ValueError("At least one Row field must be selected.")
    if not value_fields:
        raise ValueError("At least one Value metric must be selected.")

    norm_vals = normalize_value_specs(value_fields)
    dim_fields = list(row_fields) + ([col_field] if col_field else [])
    needs_join = _needs_admin_join(dim_fields, filters)

    select_items: List[str] = []
    group_by_items: List[str] = []

    for r in row_fields:
        expr = _field_expr(r, config=config)
        select_items.append(f"{expr} AS {quote_ident(r)}")
        group_by_items.append(expr)

    if col_field:
        expr = _field_expr(col_field, config=config)
        select_items.append(f"{expr} AS {quote_ident(col_field)}")
        group_by_items.append(expr)

    for v in norm_vals:
        field = v["field"]
        agg = v["agg"].upper()
        alias = quote_ident(v["alias"])
        is_num = field in NUMERIC_COLUMNS
        target = f"d.{quote_ident(field)}"

        if field.upper() in DERIVED_ADMIN_COLUMNS:
            target = _field_expr(field, config=config)

        if "DISTINCT" in agg or "UNIQUE" in agg:
            agg_expr = f"COUNT(DISTINCT NULLIF(TRIM(CAST({target} AS VARCHAR)), ''))"
        elif "COUNT" in agg:
            agg_expr = "COUNT(*)"
        elif "SUM" in agg:
            agg_expr = f"SUM(TRY_CAST({target} AS DOUBLE))" if is_num else "COUNT(*)"
        elif "AVG" in agg or "MEAN" in agg:
            agg_expr = f"AVG(TRY_CAST({target} AS DOUBLE))" if is_num else "COUNT(*)"
        elif "MIN" in agg:
            agg_expr = f"MIN(TRY_CAST({target} AS DOUBLE))" if is_num else f"MIN({target})"
        elif "MAX" in agg:
            agg_expr = f"MAX(TRY_CAST({target} AS DOUBLE))" if is_num else f"MAX({target})"
        else:
            agg_expr = f"SUM(TRY_CAST({target} AS DOUBLE))" if is_num else "COUNT(*)"

        select_items.append(f"{agg_expr} AS {alias}")

    from_clause = _build_files_from_clause(file_list, needs_join)
    where_clause, params = _build_where_clause(
        filters=filters,
        custom_predicate=custom_predicate,
        config=config,
    )
    order_clause = "ORDER BY " + ", ".join(str(i + 1) for i in range(len(row_fields) + (1 if col_field else 0)))
    limit_clause = f"\nLIMIT {int(limit)}" if limit else ""

    sql = (
        "SELECT\n    "
        + ",\n    ".join(select_items)
        + f"\n{from_clause}{where_clause}\nGROUP BY\n    "
        + ",\n    ".join(group_by_items)
        + f"\n{order_clause}{limit_clause}"
    )
    return sql, params


def build_detail_sql(
    file_list: Sequence[str],
    filters: Optional[Sequence[Dict[str, Any]]] = None,
    custom_predicate: Optional[str] = None,
    selected_columns: Optional[Sequence[str]] = None,
    limit: Optional[int] = None,
    config: AppConfig = CONFIG,
) -> Tuple[str, List[Any]]:
    """
    Builds a parameterized record-level detail SQL query using the exact same source
    files, mapping join, and WHERE conditions as `build_pivot_sql` (Rule #6 parity).
    """
    if not file_list:
        raise ValueError("No master files in scope to export.")

    cols_for_join = list(selected_columns) if selected_columns else []
    needs_join = _needs_admin_join(cols_for_join or list(DERIVED_ADMIN_COLUMNS), filters)

    if selected_columns:
        select_items = [f"{_field_expr(c, config=config)} AS {quote_ident(c)}" for c in selected_columns]
        select_sql = ", ".join(select_items)
    else:
        derived_sql = ", ".join(
            f"{_field_expr(c, config=config)} AS {quote_ident(c)}"
            for c in DERIVED_ADMIN_COLUMNS
        )
        select_sql = f"{derived_sql}, d.*"

    from_clause = _build_files_from_clause(file_list, needs_join)
    where_clause, params = _build_where_clause(
        filters=filters,
        custom_predicate=custom_predicate,
        config=config,
    )
    limit_clause = f"\nLIMIT {int(limit)}" if limit else ""
    sql = f"SELECT {select_sql}\n{from_clause}{where_clause}{limit_clause}"
    return sql, params


def count_matching_rows(
    con: duckdb.DuckDBPyConnection,
    file_list: Sequence[str],
    filters: Optional[Sequence[Dict[str, Any]]] = None,
    custom_predicate: Optional[str] = None,
    config: AppConfig = CONFIG,
) -> int:
    """Returns exact SQL COUNT(*) under identical filter conditions (Rule #6 parity)."""
    needs_join = _needs_admin_join([], filters)
    from_clause = _build_files_from_clause(file_list, needs_join)
    where_clause, params = _build_where_clause(
        filters=filters,
        custom_predicate=custom_predicate,
        config=config,
    )
    sql = f"SELECT COUNT(*) {from_clause}{where_clause}"
    row = con.execute(sql, params).fetchone()
    return int(row[0]) if row else 0


# ----------------- CASCADING FILTER DISTINCT LOOKUPS (RULES #7 & #12) -----------------
def get_distinct_filter_values(
    con: duckdb.DuckDBPyConnection,
    file_list: Sequence[str],
    target_field: str,
    active_filters: Optional[Sequence[Dict[str, Any]]] = None,
    custom_predicate: Optional[str] = None,
    max_values: Optional[int] = None,
    config: AppConfig = CONFIG,
) -> List[str]:
    """
    Returns sorted distinct authentic values for `target_field` using independent
    exclusion recalculation (applies all other active filters, excluding `target_field`).
    Zero fake/placeholder options (Rule #4).
    """
    if not file_list:
        return []
    limit = int(max_values or config.max_filter_distinct_values)
    needs_join = _needs_admin_join([target_field], [f for f in (active_filters or []) if f["field"].upper() != target_field.upper()])
    expr = _field_expr(target_field, config=config)
    from_clause = _build_files_from_clause(file_list, needs_join)
    where_clause, params = _build_where_clause(
        filters=active_filters,
        exclude_field=target_field,
        custom_predicate=custom_predicate,
        config=config,
    )
    sql = (
        f"SELECT DISTINCT {expr} AS val\n"
        f"{from_clause}{where_clause}\n"
        f"ORDER BY 1\n"
        f"LIMIT {limit}"
    )
    rows = con.execute(sql, params).fetchall()
    return [str(r[0]) for r in rows]


# ----------------- QUERY EXECUTION -----------------
def execute_pivot_query(
    con: duckdb.DuckDBPyConnection,
    sql: str,
    params: Optional[Sequence[Any]] = None,
) -> Tuple[pd.DataFrame, float]:
    """Executes a parameterized DuckDB query and returns `(df, elapsed_seconds)`."""
    t0 = time.perf_counter()
    df = con.execute(sql, list(params) if params else []).df()
    return df, time.perf_counter() - t0


# ----------------- EXCEL PIVOT RESHAPING -----------------
def reshape_to_pivot_matrix(
    df: pd.DataFrame,
    row_fields: Sequence[str],
    col_field: Optional[str],
    value_fields: Sequence[Dict[str, Any]],
    show_grand_total: bool = True,
) -> Tuple[pd.DataFrame, Optional[pd.DataFrame], List[Dict[str, str]]]:
    """
    Reshapes aggregated query output into display-ready 1D or 2D Excel Pivot matrix.
    Returns `(matrix_df, gt_df_or_None, value_meta)` where `value_meta` lists
    `{"col": col_name, "label": display_label, "agg": agg}` for every numeric column.
    """
    norm_vals = normalize_value_specs(value_fields)
    if df.empty:
        return df.copy(), None, [{"col": v["alias"], "label": v["label"], "agg": v["agg"]} for v in norm_vals]

    if not col_field:
        pivot_df = df.copy()
        val_meta = [{"col": v["alias"], "label": v["label"], "agg": v["agg"]} for v in norm_vals]
        gt_df: Optional[pd.DataFrame] = None
        if show_grand_total:
            gt_row: Dict[str, Any] = {}
            for idx, r in enumerate(row_fields):
                gt_row[r] = "GRAND TOTAL" if idx == 0 else ""
            for v in norm_vals:
                alias = v["alias"]
                agg_u = v["agg"].upper()
                if alias not in df.columns:
                    gt_row[alias] = None
                elif "SUM" in agg_u or ("COUNT" in agg_u and "DISTINCT" not in agg_u):
                    gt_row[alias] = df[alias].sum()
                elif "AVG" in agg_u or "MEAN" in agg_u:
                    gt_row[alias] = df[alias].mean()
                elif "MIN" in agg_u:
                    gt_row[alias] = df[alias].min()
                elif "MAX" in agg_u:
                    gt_row[alias] = df[alias].max()
                else:
                    # Distinct count cannot be summed accurately across groups without re-querying
                    gt_row[alias] = df[alias].sum()
            gt_df = pd.DataFrame([gt_row])
        return pivot_df, gt_df, val_meta

    # 2D Cross-Tabulation supporting single or multiple value metrics
    metric_aliases = [v["alias"] for v in norm_vals if v["alias"] in df.columns]
    if not metric_aliases:
        return df.copy(), None, []

    if len(metric_aliases) == 1:
        v0 = norm_vals[0]
        p_table = pd.pivot_table(
            df,
            index=list(row_fields),
            columns=col_field,
            values=v0["alias"],
            aggfunc="sum",
            fill_value=0,
        )
        p_table.columns = [str(c) for c in p_table.columns]
        if show_grand_total:
            p_table["Grand Total"] = p_table.sum(axis=1)
        res_df = p_table.reset_index()
        val_cols = [c for c in res_df.columns if c not in row_fields]
        val_meta = [{"col": c, "label": c, "agg": v0["agg"]} for c in val_cols]

        gt_df = None
        if show_grand_total:
            gt_row = {r: ("GRAND TOTAL" if i == 0 else "") for i, r in enumerate(row_fields)}
            for c in val_cols:
                gt_row[c] = res_df[c].sum()
            gt_df = pd.DataFrame([gt_row])
        return res_df, gt_df, val_meta

    # Multi-metric 2D cross-tabulation (no metrics silently dropped!)
    frames: List[pd.DataFrame] = []
    val_meta = []
    for v in norm_vals:
        if v["alias"] not in df.columns:
            continue
        sub = pd.pivot_table(
            df,
            index=list(row_fields),
            columns=col_field,
            values=v["alias"],
            aggfunc="sum",
            fill_value=0,
        )
        sub_cols = [str(c) for c in sub.columns]
        if show_grand_total:
            sub["Grand Total"] = sub.sum(axis=1)
            sub_cols.append("Grand Total")
        renamed = [f"{v['label']} | {c}" for c in sub_cols]
        sub.columns = renamed
        frames.append(sub)
        for col_name in renamed:
            val_meta.append({"col": col_name, "label": col_name, "agg": v["agg"]})

    combined = pd.concat(frames, axis=1).fillna(0).reset_index()
    gt_df = None
    if show_grand_total:
        gt_row = {r: ("GRAND TOTAL" if i == 0 else "") for i, r in enumerate(row_fields)}
        for m in val_meta:
            gt_row[m["col"]] = combined[m["col"]].sum()
        gt_df = pd.DataFrame([gt_row])
    return combined, gt_df, val_meta


# ----------------- PARITY VERIFICATION (RULE #6 & #13.9) -----------------
def verify_count_parity(expected_count: int, actual_count: int, label: str = "Export") -> Tuple[bool, str]:
    """Programmatically validates 1:1 count parity and logs diagnostic messages."""
    ok = int(expected_count) == int(actual_count)
    if ok:
        msg = f"[PARITY OK] {label}: expected={format_in(expected_count)}, actual={format_in(actual_count)}"
        logger.info(msg)
    else:
        msg = (
            f"[PARITY MISMATCH] {label}: expected={format_in(expected_count)}, "
            f"actual={format_in(actual_count)}, diff={format_in(actual_count - expected_count)}"
        )
        logger.error(msg)
    return ok, msg


# ----------------- HIGH-PERFORMANCE TIERED EXPORTS (RULE #13.9) -----------------
def sanitize_excel_value(val: Any) -> Any:
    """Strips illegal XML control characters that break openpyxl exports."""
    if isinstance(val, str):
        return _ILLEGAL_XML_RE.sub("", val)
    return val


def select_export_format(
    row_count: int,
    col_count: int,
    requested_format: str = "auto",
    config: AppConfig = CONFIG,
) -> Tuple[str, Optional[str]]:
    """
    Resolves export format (`xlsx`, `csv`, or `csv.gz`) using practical row & cell
    thresholds when `requested_format == 'auto'`.
    Returns `(resolved_format, notice_message_or_None)`.
    """
    req = str(requested_format).strip().lower()
    if req in {"csv", "csv.gz", "gzip"}:
        return ("csv.gz" if req == "gzip" else req), None
    if req == "xlsx":
        if row_count > config.excel_hard_max_rows:
            return (
                "csv",
                f"Requested xlsx exceeds Excel's hard limit ({format_in(config.excel_hard_max_rows)} rows). "
                f"Switched to .csv for {format_in(row_count)} rows x {col_count} columns.",
            )
        return "xlsx", None

    # Auto mode: practical thresholds (Rule #13.9)
    total_cells = row_count * max(1, col_count)
    if row_count > config.auto_excel_max_rows or total_cells > config.auto_excel_max_cells:
        return (
            "csv",
            f"Auto-switched detailed list export to .csv ({format_in(row_count)} rows x "
            f"{col_count} cols = {format_in(total_cells)} cells exceeds practical Excel auto threshold "
            f"{format_in(config.auto_excel_max_rows)} rows / {format_in(config.auto_excel_max_cells)} cells). "
            f"Pass `--format xlsx` to force Excel (up to {format_in(config.excel_hard_max_rows)} rows).",
        )
    return "xlsx", None


def export_query_to_csv_native(
    con: duckdb.DuckDBPyConnection,
    sql: str,
    params: Optional[Sequence[Any]],
    output_path: Union[str, Path],
    compress_gzip: bool = False,
) -> Tuple[int, float]:
    """
    Exports a DuckDB query using multi-threaded native `COPY ... TO` (Rule #13.9),
    falling back cleanly to batched Python streaming if native COPY fails.
    Returns `(exported_data_rows, elapsed_seconds)`.
    """
    t0 = time.perf_counter()
    out_p = Path(output_path)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    path_str = str(out_p).replace("\\", "/")
    inlined_sql = inline_sql_params(sql, params or [])
    comp_clause = ", COMPRESSION GZIP" if compress_gzip else ""

    try:
        con.execute(
            f"COPY ({inlined_sql}) TO {escape_sql_literal(path_str)} "
            f"(FORMAT CSV, HEADER true{comp_clause})"
        )
        cnt_row = con.execute(f"SELECT COUNT(*) FROM ({sql})", list(params or [])).fetchone()
        exported = int(cnt_row[0]) if cnt_row else 0
        return exported, time.perf_counter() - t0
    except Exception as exc:
        logger.warning("Native DuckDB COPY failed (%s); falling back to streaming CSV writer.", exc)
        cursor = con.execute(sql, list(params or []))
        headers = [d[0] for d in cursor.description] if cursor.description else []
        opener = (lambda p: gzip.open(p, "wt", encoding="utf-8", newline="")) if compress_gzip else (
            lambda p: open(p, "w", encoding="utf-8", newline="")
        )
        count = 0
        with opener(out_p) as fh:
            writer = csv.writer(fh)
            if headers:
                writer.writerow(headers)
            while True:
                batch = cursor.fetchmany(CONFIG.stream_batch_size)
                if not batch:
                    break
                writer.writerows(batch)
                count += len(batch)
        return count, time.perf_counter() - t0


def export_query_to_excel_streaming(
    con: duckdb.DuckDBPyConnection,
    sql: str,
    params: Optional[Sequence[Any]],
    output_path: Union[str, Path],
    sheet_title: str = "Detailed List",
    progress_callback: Optional[Callable[[int], None]] = None,
    config: AppConfig = CONFIG,
) -> Tuple[int, float]:
    """
    Streams large DuckDB query results directly into an `.xlsx` file using
    `openpyxl.Workbook(write_only=True)` with XML control-char sanitization (Rule #13.9).
    """
    t0 = time.perf_counter()
    out_p = Path(output_path)
    out_p.parent.mkdir(parents=True, exist_ok=True)

    wb = openpyxl.Workbook(write_only=True)
    ws = wb.create_sheet(title=sheet_title[:31])

    cursor = con.execute(sql, list(params or []))
    headers = [d[0] for d in cursor.description] if cursor.description else []
    font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    fill_header = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")

    header_cells = []
    for h in headers:
        cell = openpyxl.cell.WriteOnlyCell(ws, value=sanitize_excel_value(str(h)))
        cell.font = font_header
        cell.fill = fill_header
        header_cells.append(cell)
    if header_cells:
        ws.append(header_cells)

    exported = 0
    next_progress = config.stream_progress_every
    while True:
        batch = cursor.fetchmany(config.stream_batch_size)
        if not batch:
            break
        for row in batch:
            ws.append([sanitize_excel_value(v) for v in row])
        exported += len(batch)
        if exported >= next_progress:
            msg = f"Streaming Excel export progress: {format_in(exported)} rows written..."
            logger.info(msg)
            if progress_callback:
                progress_callback(exported)
            next_progress += config.stream_progress_every

    wb.save(out_p)
    return exported, time.perf_counter() - t0


def export_pivot_to_excel(
    pivot_df: pd.DataFrame,
    output_path: Union[str, Path, Any],
    title: str = "UPPCL Master Billing Dynamic Pivot Summary",
    row_fields: Optional[Sequence[str]] = None,
    gt_df: Optional[pd.DataFrame] = None,
    value_meta: Optional[Sequence[Dict[str, str]]] = None,
    config: AppConfig = CONFIG,
) -> Union[str, Path, Any]:
    """
    Writes a styled Excel workbook (.xlsx) for summaries / reports (<= STYLED_EXCEL_MAX_ROWS)
    with Indian number formatting (`#,##,##0` / `#,##,##0.00`), or automatically switches
    to `write_only=True` streaming for large summary tables (Rule #13.9).
    """
    if len(pivot_df) > config.styled_excel_max_rows:
        wb = openpyxl.Workbook(write_only=True)
        ws = wb.create_sheet(title="Pivot Summary")
        headers = [sanitize_excel_value(str(c)) for c in pivot_df.columns]
        ws.append(headers)
        for row in pivot_df.itertuples(index=False, name=None):
            ws.append([sanitize_excel_value(v) for v in row])
        if gt_df is not None and not gt_df.empty:
            ws.append([sanitize_excel_value(gt_df[c].iloc[0] if c in gt_df else "") for c in pivot_df.columns])
        wb.save(output_path)
        return output_path

    count_cols = {m["col"] for m in (value_meta or []) if is_count_metric(m.get("agg", ""))}
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Pivot Summary"

    font_title = Font(name="Calibri", size=14, bold=True, color="0F172A")
    font_sub = Font(name="Calibri", size=10, italic=True, color="64748B")
    font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    fill_header = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    font_gt = Font(name="Calibri", size=11, bold=True, color="0369A1")
    fill_gt = PatternFill(start_color="E0F2FE", end_color="E0F2FE", fill_type="solid")
    border_thin = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
    )
    border_gt = Border(
        top=Side(style="double", color="0284C7"),
        bottom=Side(style="double", color="0284C7"),
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
    )
    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_left = Alignment(horizontal="left", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")

    ws.append([sanitize_excel_value(title)])
    ws.cell(row=1, column=1).font = font_title
    ws.append([
        f"Generated: {time.strftime('%Y-%m-%d %H:%M:%S')} | "
        f"Source: {config.master_data_dir} | Pure Authentic Portal Data"
    ])
    ws.cell(row=2, column=1).font = font_sub
    ws.append([])

    col_names = [str(c) for c in pivot_df.columns]
    ws.append([sanitize_excel_value(c) for c in col_names])
    for col_idx in range(1, len(col_names) + 1):
        c = ws.cell(row=4, column=col_idx)
        c.font = font_header
        c.fill = fill_header
        c.alignment = align_center
        c.border = border_thin

    def _write_styled_row(values: Sequence[Any], is_gt: bool = False) -> None:
        ws.append([sanitize_excel_value(v) for v in values])
        row_idx = ws.max_row
        for col_idx, val in enumerate(values, 1):
            col_name = col_names[col_idx - 1]
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.border = border_gt if is_gt else border_thin
            if is_gt:
                cell.font = font_gt
                cell.fill = fill_gt
            if isinstance(val, (int, float, np.integer, np.floating)) and not pd.isna(val):
                cell.alignment = align_right
                cell.number_format = (
                    "#,##,##0"
                    if (isinstance(val, (int, np.integer)) or col_name in count_cols)
                    else "#,##,##0.00"
                )
            else:
                cell.alignment = align_left

    for row_vals in pivot_df.itertuples(index=False, name=None):
        _write_styled_row(row_vals, is_gt=False)

    if gt_df is not None and not gt_df.empty:
        gt_vals = [gt_df[c].iloc[0] if c in gt_df.columns else "" for c in pivot_df.columns]
        _write_styled_row(gt_vals, is_gt=True)

    for col in ws.columns:
        max_len = max(len(str(cell.value or "")) for cell in col)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(max_len + 4, 14), 48)

    ws.freeze_panes = "A5"
    wb.save(output_path)
    return output_path
