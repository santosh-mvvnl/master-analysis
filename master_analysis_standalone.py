#!/usr/bin/env python3
r"""
UPPCL Master Billing Analysis — Portable Standalone CMD Script (Rule #13).

Self-contained executable script that runs independently from Windows CMD without
relying on any project-specific modules or working directory.

Examples:
    python master_analysis_standalone.py
    python master_analysis_standalone.py --discom KESCO --limit-files 2
    python master_analysis_standalone.py --input "D:\Master Data\102026" --rows DISCOM,SUPPLY_TYPE --col LOAD_UNIT --values "ACCT_ID:COUNT,BILLED_AMOUNT:SUM" --format auto
    python master_analysis_standalone.py --filter "BILL_CYC_CD=MRI,HV" --filter "OPR_FLG=Y" --format csv.gz
"""

from __future__ import annotations

import argparse
import csv
import ctypes
import difflib
import gzip
import hashlib
import json
import os
import re
import shutil
import sys
import time
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

# ----------------- DEPENDENCY CHECK (RULE #13.4) -----------------
_MISSING_DEPS: List[str] = []
try:
    import duckdb
except ImportError:
    _MISSING_DEPS.append("duckdb")
try:
    import numpy as np
    import pandas as pd
except ImportError:
    _MISSING_DEPS.append("pandas")
try:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    _MISSING_DEPS.append("openpyxl")

if _MISSING_DEPS:
    print(
        f"[ERROR] Missing required package(s): {', '.join(_MISSING_DEPS)}\n"
        f"Install with: pip install {' '.join(_MISSING_DEPS)}",
        file=sys.stderr,
    )
    sys.exit(1)

# ----------------- STANDALONE CONFIGURATION -----------------
DEFAULT_INPUT_DIR = os.getenv("MASTER_DATA_DIR", r"D:\Master Data\102026")
DEFAULT_MAPPING_FILE = os.getenv(
    "MAPPING_FILE_PATH",
    r"D:\Division Name Mapping\UPPCL Division Code Mapping.xlsx",
)
DEFAULT_GLOB = os.getenv("MASTER_FILE_GLOB", "*/*.csv.gz")
DEFAULT_OUTPUT_DIR = Path(__file__).resolve().parent / "output"
MISSING_LABEL = "-"

# High-performance export thresholds (Rule #13.9)
AUTO_EXCEL_MAX_ROWS = int(os.getenv("AUTO_EXCEL_MAX_ROWS", "100000"))
AUTO_EXCEL_MAX_CELLS = int(os.getenv("AUTO_EXCEL_MAX_CELLS", "5000000"))
STYLED_EXCEL_MAX_ROWS = int(os.getenv("STYLED_EXCEL_MAX_ROWS", "10000"))
EXCEL_HARD_MAX_ROWS = 1_048_575
STREAM_BATCH_SIZE = 10_000
STREAM_PROGRESS_EVERY = 50_000

MAPPING_SHEETS = [
    ("Major Divisions", "Div_Code", "Division Name", "Circle Name", "Zone Name", "DISCOM", "District"),
    ("All Div as per Billed Oct-25", "DIV_CODE", "DIV_NAME", "CIRCLE_NAME", "ZONE_NAME", "DISCOM", None),
]
DISCOM_PREFIX_MAP = {"DIV1": "PVVNL", "DIV2": "DVVNL", "DIV3": "MVVNL", "DIV4": "PuVVNL", "DIV5": "KESCO"}
LOAD_UNIT_TO_KW_FACTORS = {"KW": 1.0, "KVA": 0.9, "BHP": 0.746}
DERIVED_ADMIN_COLUMNS = ["DISCOM", "ZONE_NAME", "CIRCLE_NAME", "DIVISION_NAME"]
DERIVED_LOAD_COLUMNS = ["LOAD_KW"]
DERIVED_BUCKET_COLUMNS = ["ARREAR_BUCKET"]
ALL_DERIVED_COLUMNS = DERIVED_ADMIN_COLUMNS + DERIVED_LOAD_COLUMNS + DERIVED_BUCKET_COLUMNS
ARREAR_BUCKET_THRESHOLDS = tuple(
    sorted(float(x.strip()) for x in os.getenv("ARREAR_BUCKET_THRESHOLDS", "10000,50000,100000").split(",") if x.strip())
)
PARQUET_DIR_NAME = "Parquet"
PARQUET_MANIFEST_NAME = "manifest.json"
PARQUET_COMPRESSION = os.getenv("PARQUET_COMPRESSION", "ZSTD").upper()
SAVED_QUERIES_PATH = Path(__file__).resolve().parent / "cache" / "saved_queries.json"
ADMIN_JOIN_FIELDS = {"DISCOM", "ZONE_NAME", "CIRCLE_NAME", "DIVISION_NAME", "DISTRICT"}

NUMERIC_COLUMNS = {
    "LOAD", "LOAD_KW", "NO_OF_AC", "PAYOFF_BAL", "MULTIPLY_FACTOR", "LOOMS_GRTRTHN_60", "LOOMS_LESSTHN_60",
    "OPENING_READING_KWH", "OPENING_READING_KVAH", "CLOSING_READING_KWH", "CLOSING_READING_KVAH",
    "CLOSE_READING", "CONSUMPTION_KWH", "CONSUMPTION_KVAH", "CONSUMPTION_CURR_MNTH",
    "CONSUMPTION_PREV_MNTH", "CONSUMPTION_PREV_TO_PREV_MNTH", "LAST_OK_READING", "MET_FAULTY_CNT",
    "MDI", "ARREAR", "LPSC", "EC", "FC", "REBATES", "MIN_CHARGES", "FUEL_SURCHARGE",
    "DEMAND_AMT", "LTMETERING_CHARGES", "CAP_CHARGES", "REG_SURCHARGE", "REG_SURCHARGE_2",
    "ELECTRICITY_DUTY", "TARIFF_ADJUSTMENTS", "PROV_ADJUSTMENTS", "CURRENT_CYCLE_LPSC",
    "CURRENT_ASSESSMENT", "ENERGY_AMT", "NON_ENERGY_AMT", "BILLED_AMOUNT", "DUE_DATE_REBATE",
    "CROSS_SUBS", "PTW_SUBS", "TARIFF_SUBS", "POWERLOOM_SUBS", "WMCR_SUBS", "WMCR_UI",
    "PAY_AMT", "TOTAL_PAY_AMT", "TOTAL_OUTSTANDING", "INOP_AMT", "ADVANCE", "CA_EX_SUBS",
    "KW_CONSUMPTION", "KVAH_CONSUMPTION", "KWH_CONSUMPTION", "KVE_CONSUMPTION", "KWHE_CONSUMPTION",
    "KVHX_CONSUMPTION", "KWHX_CONSUMPTION", "POWER_FACTOR",
}

_ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
_FORBIDDEN_PRED_RE = re.compile(
    r"(;|--|/\*|\*/|\b(DROP|DELETE|INSERT|UPDATE|ALTER|CREATE|ATTACH|DETACH|COPY|PRAGMA|EXPORT|IMPORT|CALL|REPLACE|TRUNCATE|INSTALL)\b)",
    re.IGNORECASE,
)


# ----------------- INDIAN NUMBER FORMATTING (RULE #8) -----------------
def format_in(val: Any, decimals: int = 0, prefix: str = "") -> str:
    if val is None or pd.isna(val):
        return MISSING_LABEL
    try:
        num = float(val)
    except (TypeError, ValueError):
        return str(val)
    if np.isnan(num) or np.isinf(num):
        return MISSING_LABEL
    neg = num < 0
    num = abs(num)
    if decimals > 0:
        int_part, dec_part = f"{num:.{decimals}f}".split(".")
        dec_suffix = f".{dec_part}"
    else:
        int_part = str(int(round(num)))
        dec_suffix = ""
    if len(int_part) <= 3:
        grouped = int_part
    else:
        last3 = int_part[-3:]
        rem = int_part[:-3]
        groups: List[str] = []
        while len(rem) > 2:
            groups.insert(0, rem[-2:])
            rem = rem[:-2]
        if rem:
            groups.insert(0, rem)
        grouped = ",".join(groups) + "," + last3
    return f"{'-' if neg else ''}{prefix}{grouped}{dec_suffix}"


def sanitize_xml(val: Any) -> Any:
    return _ILLEGAL_XML_RE.sub("", val) if isinstance(val, str) else val


def quote_ident(name: str) -> str:
    return '"' + str(name).replace('"', '""') + '"'


def escape_sql_lit(val: Any) -> str:
    return "'" + str(val).replace("'", "''") + "'"


def inline_params(sql: str, params: Sequence[Any]) -> str:
    if not params:
        return sql
    it = iter(params)

    def _sub(_m: re.Match[str]) -> str:
        v = next(it)
        if v is None:
            return "NULL"
        if isinstance(v, bool):
            return "TRUE" if v else "FALSE"
        if isinstance(v, (int, float, np.integer, np.floating)):
            return str(v)
        return escape_sql_lit(v)

    return re.sub(r"\?", _sub, sql)


def make_alias(label: str, idx: int) -> str:
    alias = re.sub(r"[^a-zA-Z0-9_]", "_", label).strip("_")
    alias = re.sub(r"_+", "_", alias)
    return f"metric_{idx}_{alias}" if (not alias or alias[0].isdigit()) else alias


def make_label(field: str, agg: str) -> str:
    a = agg.upper()
    if "DISTINCT" in a:
        p = "Distinct Count of"
    elif "COUNT" in a:
        p = "Count of"
    elif "AVG" in a or "MEAN" in a:
        p = "Avg of"
    elif "MIN" in a:
        p = "Min of"
    elif "MAX" in a:
        p = "Max of"
    else:
        p = "Sum of"
    return f"{p} {field}"


def load_kw_expr() -> str:
    """Converted kW load matching UPPCL / MRI Analysis: CEIL(CEIL(LOAD) * factor)."""
    ln = 'TRY_CAST(TRIM(d."LOAD") AS DOUBLE)'
    un = 'UPPER(TRIM(d."LOAD_UNIT"))'
    whens = " ".join(
        f"WHEN {ln} > 0 AND {un} = {escape_sql_lit(u)} THEN CAST(CEIL(CEIL({ln}) * {float(fac)}) AS BIGINT)"
        for u, fac in LOAD_UNIT_TO_KW_FACTORS.items()
    )
    return f"CASE {whens} ELSE NULL END"


def arrear_bucket_expr() -> str:
    amt = 'TRY_CAST(TRIM(d."TOTAL_OUTSTANDING") AS DOUBLE)'
    m = escape_sql_lit(MISSING_LABEL)
    if not ARREAR_BUCKET_THRESHOLDS:
        return f"CASE WHEN {amt} IS NULL THEN {m} ELSE 'All' END"
    parts = [f"WHEN {amt} IS NULL THEN {m}", f"WHEN {amt} <= 0 THEN '0 or Credit'"]
    prev = 0.0
    for th in ARREAR_BUCKET_THRESHOLDS:
        p_lbl = format_in(int(prev), 0) if prev.is_integer() else format_in(prev, 2)
        t_lbl = format_in(int(th), 0) if th.is_integer() else format_in(th, 2)
        lbl = f"<= {t_lbl}" if prev == 0.0 else f"{p_lbl} - {t_lbl}"
        parts.append(f"WHEN {amt} <= {th:g} THEN {escape_sql_lit(lbl)}")
        prev = th
    f_lbl = format_in(int(prev), 0) if prev.is_integer() else format_in(prev, 2)
    parts.append(f"ELSE {escape_sql_lit(f'> {f_lbl}')}")
    return f"CASE {' '.join(parts)} END"


def read_expr_for_files(file_list: Sequence[str], union_by_name: bool = False) -> str:
    files_sql = "[" + ", ".join(escape_sql_lit(f.replace("\\", "/")) for f in file_list) + "]"
    u_opt = ", union_by_name=true" if union_by_name else ""
    if file_list and all(f.lower().endswith(".parquet") for f in file_list):
        return f"read_parquet({files_sql}{u_opt})"
    return f"read_csv_auto({files_sql}, all_varchar=true, quote='\"', escape='\"'{u_opt})"


def field_expr(col: str) -> str:
    u = col.upper()
    m = escape_sql_lit(MISSING_LABEL)
    if u == "LOAD_KW":
        return load_kw_expr()
    if u == "ARREAR_BUCKET":
        return arrear_bucket_expr()
    if u in {"ZONE_NAME", "CIRCLE_NAME", "DIVISION_NAME"}:
        return f"COALESCE(NULLIF(TRIM(m.{quote_ident(u)}), ''), {m})"
    if u == "DISTRICT":
        return f"COALESCE(NULLIF(TRIM(m.\"DISTRICT\"), ''), NULLIF(TRIM(d.\"DISTRICT\"), ''), {m})"
    if u == "DISCOM":
        whens = " ".join(
            f"WHEN UPPER(TRIM(d.\"DIV_CODE\")) LIKE {escape_sql_lit(pfx + '%')} THEN {escape_sql_lit(dc)}"
            for pfx, dc in DISCOM_PREFIX_MAP.items()
        )
        return f"COALESCE(NULLIF(m.\"DISCOM\", ''), CASE {whens} ELSE {m} END)"
    return f"COALESCE(NULLIF(TRIM(d.{quote_ident(col)}), ''), {m})"


def register_mapping(con: duckdb.DuckDBPyConnection, mapping_path: str) -> int:
    div_map: Dict[str, Dict[str, str]] = {}
    if mapping_path and os.path.exists(mapping_path):
        for sheet, c_code, c_div, c_cir, c_zone, c_disc, c_dist in MAPPING_SHEETS:
            try:
                df = pd.read_excel(mapping_path, sheet_name=sheet)
            except Exception as exc:
                print(f"[WARN] Could not read sheet '{sheet}': {exc}", file=sys.stderr)
                continue
            if c_code not in df.columns:
                continue

            def _clean(col_name: Optional[str]) -> List[str]:
                if not col_name or col_name not in df.columns:
                    return [MISSING_LABEL] * len(df)
                return (
                    df[col_name]
                    .astype(str)
                    .str.strip()
                    .replace({"": MISSING_LABEL, "nan": MISSING_LABEL, "None": MISSING_LABEL})
                    .tolist()
                )

            codes = (
                df[c_code]
                .astype(str)
                .str.strip()
                .str.upper()
                .replace({"NAN": "", "NONE": ""})
                .tolist()
            )
            for code, dn, cir, zn, dc, dt in zip(
                codes, _clean(c_div), _clean(c_cir), _clean(c_zone), _clean(c_disc), _clean(c_dist)
            ):
                if code and code not in div_map:
                    dc_norm = "PuVVNL" if dc.upper() in {"PUVNL", "PUVVNL"} else dc.upper()
                    div_map[code] = {
                        "DIVISION_NAME": dn,
                        "CIRCLE_NAME": cir,
                        "ZONE_NAME": zn,
                        "DISCOM": dc_norm,
                        "DISTRICT": dt,
                    }
    else:
        print(f"[WARN] Division mapping file not found: {mapping_path}", file=sys.stderr)

    cols = ["DIV_CODE", "DIVISION_NAME", "CIRCLE_NAME", "ZONE_NAME", "DISCOM", "DISTRICT"]
    rows = [{"DIV_CODE": k, **v} for k, v in div_map.items()]
    df_map = pd.DataFrame(rows) if rows else pd.DataFrame(columns=cols)
    con.register("_map_src", df_map)
    con.execute("CREATE OR REPLACE TABLE div_map AS SELECT DIV_CODE, DIVISION_NAME, CIRCLE_NAME, ZONE_NAME, DISCOM, DISTRICT FROM _map_src")
    con.unregister("_map_src")
    return len(df_map)


def scan_files(
    input_dir: str,
    discoms: Sequence[str],
    divisions: Sequence[str],
    limit_files: Optional[int],
) -> List[str]:
    root = Path(input_dir)
    if not root.exists():
        raise FileNotFoundError(f"Input directory not found: {input_dir}")
    discom_set = {d.strip().upper() for d in discoms if d.strip()}
    div_set = {d.strip().upper() for d in divisions if d.strip()}

    matched: List[str] = []
    candidate_patterns = [DEFAULT_GLOB]
    if DEFAULT_GLOB != "*.csv.gz":
        candidate_patterns.append("*.csv.gz")
    candidate_patterns.append("*.csv")
    for pat in candidate_patterns:
        for path in sorted(root.glob(pat)):
            if not path.is_file():
                continue
            parent_u = path.parent.name.upper()
            if discom_set and parent_u not in discom_set:
                continue
            if div_set:
                m = re.search(r"(DIV\d+)", path.name, re.IGNORECASE)
                dcode = m.group(1).upper() if m else ""
                if dcode not in div_set:
                    continue
            matched.append(str(path).replace("\\", "/"))
        if matched:
            break
    if limit_files and limit_files > 0:
        matched = matched[:limit_files]
    return matched


# ----------------- RULE #15: INTERACTIVE FOLDER / FILE SELECTION -----------------
def _try_tk_dialog(mode: str, title: str, initial_dir: str = "") -> Optional[str]:
    """Opens a native topmost tkinter picker; returns path, '' on cancel, or None if headless/unavailable."""
    try:
        import tkinter as tk
        from tkinter import filedialog

        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        if mode == "dir":
            chosen = filedialog.askdirectory(title=title, initialdir=initial_dir if (initial_dir and os.path.isdir(initial_dir)) else None)
        else:
            init = initial_dir if (initial_dir and os.path.isdir(initial_dir)) else (
                os.path.dirname(initial_dir) if (initial_dir and os.path.exists(initial_dir)) else None
            )
            chosen = filedialog.askopenfilename(
                title=title,
                initialdir=init,
                filetypes=[("Excel Workbooks", "*.xlsx *.xls *.xlsm"), ("All Files", "*.*")],
            )
        root.destroy()
        return (chosen or "").strip()
    except Exception:
        return None


def prompt_for_input_folder(
    discoms: Sequence[str],
    divisions: Sequence[str],
    limit_files: Optional[int],
    allow_gui: bool = True,
) -> Optional[Tuple[str, List[str]]]:
    """Interactively asks the user to select the master data folder (Rule #15)."""
    print(f"[INPUT REQUIRED] Select the master data folder (suggested: {DEFAULT_INPUT_DIR})")
    while True:
        chosen: Optional[str] = None
        if allow_gui and sys.stdin.isatty():
            chosen = _try_tk_dialog("dir", "Select Master Data Folder", DEFAULT_INPUT_DIR)
        if chosen is None:
            try:
                chosen = input("Enter master data folder path (blank to cancel): ").strip().strip('"').strip("'")
            except EOFError:
                return None
        if not chosen:
            print("[CANCELLED] No master data folder selected. Exiting without importing data.")
            return None
        p = Path(chosen)
        if not p.exists() or not p.is_dir():
            print(f"[INVALID] Folder does not exist or is not a directory: {chosen}")
            if not sys.stdin.isatty():
                return None
            continue
        files = scan_files(str(p), discoms, divisions, limit_files)
        if not files:
            print(f"[INVALID] No matching CSV/CSV.GZ files found in: {chosen}")
            if not sys.stdin.isatty():
                return None
            continue
        return str(p), files


def prompt_for_mapping_file(allow_gui: bool = True) -> Optional[str]:
    """
    Interactively asks the user for the division mapping workbook (Rule #15).
    Returns path string, '' to skip mapping explicitly, or None on cancel.
    """
    print(f"[INPUT REQUIRED] Select division mapping Excel workbook (suggested: {DEFAULT_MAPPING_FILE})")
    print("                 Cancel dialog or press Enter to skip mapping (raw columns only).")
    while True:
        chosen: Optional[str] = None
        if allow_gui and sys.stdin.isatty():
            chosen = _try_tk_dialog("file", "Select Division Mapping Workbook (Cancel to Skip)", DEFAULT_MAPPING_FILE)
        if chosen is None:
            try:
                chosen = input("Enter mapping workbook .xlsx path (blank to skip): ").strip().strip('"').strip("'")
            except EOFError:
                return ""
        if not chosen:
            print("[INFO] Division mapping skipped; using raw source columns only.")
            return ""
        p = Path(chosen)
        if not p.exists() or not p.is_file():
            print(f"[INVALID] Mapping file does not exist: {chosen}")
            if not sys.stdin.isatty():
                return None
            continue
        if p.suffix.lower() not in {".xlsx", ".xls", ".xlsm"}:
            print(f"[INVALID] Unsupported extension '{p.suffix}'. Expected .xlsx, .xls, or .xlsm.")
            if not sys.stdin.isatty():
                return None
            continue
        return str(p)


def parse_filters(raw_filters: Sequence[str]) -> List[Dict[str, Any]]:
    parsed: List[Dict[str, Any]] = []
    for item in raw_filters:
        if "=" not in item:
            raise ValueError(f"Invalid --filter '{item}'. Expected format: FIELD=VAL1,VAL2")
        field, vals_str = item.split("=", 1)
        vals = [v.strip() for v in vals_str.split(",") if v.strip()]
        parsed.append({"field": field.strip(), "op": "IN", "value": vals})
    return parsed


def parse_values(raw_values: str) -> List[Dict[str, str]]:
    specs: List[Dict[str, str]] = []
    used = set()
    for idx, token in enumerate(raw_values.split(",")):
        token = token.strip()
        if not token:
            continue
        if ":" in token:
            field, agg = token.split(":", 1)
        else:
            field, agg = token, "SUM"
        field, agg = field.strip(), agg.strip().upper()
        label = make_label(field, agg)
        alias = make_alias(label, idx)
        while alias.lower() in used:
            alias = f"{alias}_{idx}"
        used.add(alias.lower())
        specs.append({"field": field, "agg": agg, "label": label, "alias": alias})
    if not specs:
        raise ValueError("At least one metric must be specified in --values.")
    return specs


def build_where(
    filters: Sequence[Dict[str, Any]],
    custom_where: Optional[str],
    case_insensitive: bool = False,
) -> Tuple[str, List[Any]]:
    clauses: List[str] = []
    params: List[Any] = []
    for f in filters:
        expr = field_expr(f["field"])
        op = str(f.get("op", "IN")).upper()
        val = f.get("value")
        if op == "=":
            clauses.append(
                f"UPPER(TRIM(CAST({expr} AS VARCHAR))) = UPPER(TRIM(?))" if case_insensitive else f"{expr} = ?"
            )
            params.append(str(val))
        elif op == "!=":
            clauses.append(
                f"UPPER(TRIM(CAST({expr} AS VARCHAR))) != UPPER(TRIM(?))" if case_insensitive else f"{expr} != ?"
            )
            params.append(str(val))
        elif op in {"IN", "NOT IN"}:
            vals = list(val) if isinstance(val, (list, tuple, set)) else [val]
            if not vals:
                if op == "IN":
                    clauses.append("1 = 0")
                continue
            if case_insensitive:
                ph = ", ".join("UPPER(TRIM(?))" for _ in vals)
                clauses.append(f"UPPER(TRIM(CAST({expr} AS VARCHAR))) {op} ({ph})")
            else:
                ph = ", ".join("?" for _ in vals)
                clauses.append(f"{expr} {op} ({ph})")
            params.extend(str(x) for x in vals)
        elif op in {">=", "<=", ">", "<"}:
            clauses.append(f"TRY_CAST({expr} AS DOUBLE) {op} ?")
            params.append(float(val))
        elif op == "LIKE":
            clauses.append(f"{expr} ILIKE ?")
            params.append(f"%{val}%")
        elif op == "IS NULL":
            clauses.append(f"{expr} = ?")
            params.append(MISSING_LABEL)
        elif op == "IS NOT NULL":
            clauses.append(f"{expr} != ?")
            params.append(MISSING_LABEL)
    if custom_where and custom_where.strip():
        if _FORBIDDEN_PRED_RE.search(custom_where):
            raise ValueError("Disallowed SQL keyword or terminator in --where predicate.")
        clauses.append(f"({custom_where.strip()})")
    return (f"\nWHERE {' AND '.join(clauses)}" if clauses else ""), params


# ----------------- SELF-CONTAINED NL -> SPEC PARSER (RULE #13.8 SYNC) -----------------
_NL_SYNONYMS = {
    "discoms": "DISCOM", "discom": "DISCOM", "zones": "ZONE_NAME", "zone": "ZONE_NAME",
    "circles": "CIRCLE_NAME", "circle": "CIRCLE_NAME", "divisions": "DIVISION_NAME",
    "division code": "DIV_CODE", "division": "DIVISION_NAME", "district": "DISTRICT",
    "supply type": "SUPPLY_TYPE", "tariff": "SUPPLY_TYPE", "category": "SUPPLY_TYPE",
    "load unit": "LOAD_UNIT", "converted load": "LOAD_KW", "load in kw": "LOAD_KW",
    "load kw": "LOAD_KW", "kw load": "LOAD_KW", "load": "LOAD", "connection status": "CON_STATUS",
    "status": "CON_STATUS", "operational flag": "OPR_FLG", "opr flg": "OPR_FLG",
    "billing cycle": "BILL_CYC_CD", "bill cycle": "BILL_CYC_CD", "cycle": "BILL_CYC_CD",
    "meter status": "METER_STATUS", "inf bill": "INF_BILL",
    "consumers": "ACCT_ID", "consumer": "ACCT_ID", "accounts": "ACCT_ID", "records": "ACCT_ID",
    "total billed amount": "BILLED_AMOUNT", "billed amount": "BILLED_AMOUNT", "billed": "BILLED_AMOUNT",
    "current assessment": "CURRENT_ASSESSMENT", "assessment": "CURRENT_ASSESSMENT",
    "paid amount": "TOTAL_PAY_AMT", "total paid": "TOTAL_PAY_AMT", "paid": "TOTAL_PAY_AMT",
    "total outstanding": "TOTAL_OUTSTANDING", "outstanding": "TOTAL_OUTSTANDING", "dues": "TOTAL_OUTSTANDING",
    "arrears": "ARREAR", "arrear": "ARREAR", "consumption": "CONSUMPTION_KWH",
}


def parse_nl_cli(prompt: str, available_fields: Sequence[str]) -> Tuple[List[str], Optional[str], List[Dict[str, str]], List[Dict[str, Any]], Optional[int]]:
    """Self-contained deterministic NL parser mirroring `nl_query_builder.py`."""
    avail_u = {c.upper(): c for c in available_fields}
    pairs: Dict[str, str] = {}
    for c in available_fields:
        pairs[c.lower()] = c
        pairs[c.lower().replace("_", " ")] = c
    for k, v in _NL_SYNONYMS.items():
        if v.upper() in avail_u:
            pairs[k] = avail_u[v.upper()]
    lookup = sorted(pairs.items(), key=lambda x: (-len(x[0]), x[0]))

    def _match(text: str) -> Optional[str]:
        t = text.strip(" ,.;:()\"'").lower()
        for k, c in lookup:
            if t == k:
                return c
        for k, c in lookup:
            if re.search(rf"\b{re.escape(k)}\b", t):
                return c
        return None

    def _find_all(text: str) -> List[str]:
        low = text.lower()
        occ: List[Tuple[int, int]] = []
        hits: List[Tuple[int, str]] = []
        for k, c in lookup:
            for m in re.finditer(rf"(?<![a-z0-9_]){re.escape(k)}(?![a-z0-9_])", low):
                if any(not (m.end() <= s or m.start() >= e) for s, e in occ):
                    continue
                occ.append(m.span())
                hits.append((m.start(), c))
        out: List[str] = []
        for _p, c in sorted(hits):
            if c not in out:
                out.append(c)
        return out

    w = prompt.strip()
    limit_n: Optional[int] = None
    m_lim = re.search(r"\b(?:top|first|limit)\s+(\d+)\b", w, re.IGNORECASE)
    if m_lim:
        limit_n = max(1, int(m_lim.group(1)))
        w = (w[: m_lim.start()] + " " + w[m_lim.end() :]).strip()

    crit: List[str] = []
    sents = [s.strip() for s in re.split(r"(?<=[A-Za-z0-9'\"])\.\s+", w) if s.strip()]
    if len(sents) > 1:
        kept_s: List[str] = []
        cond_re = re.compile(r"\b(must\s+be|should\s+be|must\s+not\s+be|should\s+not\s+be|either\s+.+\s+or|contains|like|>=|<=|!=|<>|=)\b", re.IGNORECASE)
        for i_s, s_txt in enumerate(sents):
            if i_s > 0 and cond_re.search(s_txt) and not re.search(r"\b(?:wise|group\s+by|summary)\b", s_txt, re.IGNORECASE):
                crit.append(s_txt.rstrip(".").strip())
            else:
                kept_s.append(s_txt)
        w = ". ".join(kept_s).strip()

    m_wh = re.search(r"\b(?:where|having)\b\s+(.+)$", w, re.IGNORECASE)
    if m_wh:
        crit.insert(0, m_wh.group(1).strip())
        w = w[: m_wh.start()].strip()

    col_f: Optional[str] = None
    m_col = re.search(r"\b(?:vs\.?|versus|across)\s+([a-zA-Z0-9_\s]+)$", w, re.IGNORECASE)
    if m_col:
        col_f = _match(m_col.group(1))
        w = w[: m_col.start()].strip()

    m_wise = re.search(r"\b(?:generate|show|give|get|display|create)\s+([A-Za-z0-9_]+(?:\s*(?:,|and)\s*[A-Za-z0-9_]+)?)[-\s]+wise\b", w, re.IGNORECASE)
    if not m_wise:
        m_wise = re.search(r"([A-Za-z0-9_]+(?:\s*(?:,|and)\s*[A-Za-z0-9_]+)?)[-\s]+wise\b", w, re.IGNORECASE)
    if m_wise:
        rz = m_wise.group(1).strip()
        rows = _find_all(rz)
        mz = w[m_wise.end() :].strip(" ,:-.")
    else:
        rows, mz = [], w

    vals: List[Dict[str, str]] = []
    for idx, ch in enumerate(re.split(r"\s*(?:,|\band\b|&|\+)\s*", mz, flags=re.IGNORECASE)):
        part = ch.strip(" ,.;:")
        if not part:
            continue
        m_a = re.search(r"\b(distinct\s+count|count|total|sum|average|avg|min|max)\b(?:\s+of)?\s*(.*)$", part, re.IGNORECASE)
        if m_a:
            tok = m_a.group(1).upper()
            agg = "COUNT DISTINCT" if "DISTINCT" in tok else ("COUNT" if "COUNT" in tok else ("AVG" if ("AVG" in tok or "AVERAGE" in tok) else tok.replace("TOTAL", "SUM")))
            fc = _match(m_a.group(2)) or ("ACCT_ID" if "COUNT" in agg and "ACCT_ID" in avail_u else None)
            if fc:
                if agg in {"SUM", "AVG"} and fc not in NUMERIC_COLUMNS:
                    agg = "COUNT"
                lbl = make_label(fc, agg)
                vals.append({"field": fc, "agg": agg, "label": lbl, "alias": make_alias(lbl, idx)})

    if not rows:
        rows = [next((c for c in ("DISCOM", "DIV_CODE") if c in avail_u), available_fields[0])]
    if col_f in rows:
        rows = [r for r in rows if r != col_f]
    if not vals:
        f0 = "ACCT_ID" if "ACCT_ID" in avail_u else available_fields[0]
        lbl = make_label(f0, "COUNT")
        vals = [{"field": f0, "agg": "COUNT", "label": lbl, "alias": make_alias(lbl, 0)}]

    avail_u_keys = list(avail_u.keys())

    def _resolve_filter_col(phrase: str) -> Optional[str]:
        hit = _match(phrase)
        if hit:
            return hit
        cand = re.sub(r"[\s\-]+", "_", phrase.strip(" ,.;:()\"'")).upper()
        if len(cand) >= 4:
            close = difflib.get_close_matches(cand, avail_u_keys, n=1, cutoff=0.8)
            if close:
                canon = avail_u[close[0]]
                print(f"[WARN] Auto-matched column '{phrase.strip()}' -> '{canon}' (please verify).")
                return canon
        return None

    flts: List[Dict[str, Any]] = []
    for ct in crit:
        for cond in re.split(r"\s+and\s+", ct, flags=re.IGNORECASE):
            c = cond.strip(" .,;")
            m_num = re.match(r"^(.+?)\s*(>=|<=|!=|>|<)\s*(-?[\d.,]+)$", c)
            if m_num:
                fc = _resolve_filter_col(m_num.group(1))
                if fc:
                    flts.append({"field": fc, "op": m_num.group(2), "value": float(m_num.group(3).replace(",", ""))})
                    continue
            m_like = re.match(r"^(.+?)\s+(?:contains|like|matching)\s+(.+)$", c, re.IGNORECASE)
            if m_like:
                fc = _resolve_filter_col(m_like.group(1))
                val = re.sub(r"\s+(?:substring|string|text|value|word)$", "", m_like.group(2).strip(), flags=re.IGNORECASE).strip().strip("'\"")
                if fc and val:
                    flts.append({"field": fc, "op": "LIKE", "value": val})
                    continue
            c_norm = re.sub(r"\s+only$", "", c, flags=re.IGNORECASE).strip()
            m_eq = re.match(
                r"^(.+?)(?:\s*(!=|<>|=)\s*|\s+(not\s+in|in|must\s+not\s+be|should\s+not\s+be|must\s+be|should\s+be|is)\s+)(.+)$",
                c_norm,
                re.IGNORECASE,
            )
            if m_eq:
                fc = _resolve_filter_col(m_eq.group(1))
                op_r = re.sub(r"\s+", " ", (m_eq.group(2) or m_eq.group(3) or "").upper())
                rhs = re.sub(r"^(?:either|any\s+of|one\s+of)\s+", "", m_eq.group(4).strip(), flags=re.IGNORECASE)
                vs = [x.strip(" '\"") for x in re.split(r"\s*(?:,|\bor\b)\s*", rhs, flags=re.IGNORECASE) if x.strip(" '\"")]
                if fc and fc.upper() == "BILL_CYC_CD":
                    vs = [v.upper() for v in vs]
                if fc and vs:
                    op = ("NOT IN" if len(vs) > 1 else "!=") if ("NOT" in op_r or op_r in {"!=", "<>"}) else ("IN" if len(vs) > 1 else "=")
                    flts.append({"field": fc, "op": op, "value": vs if "IN" in op else vs[0]})
    return rows, col_f, vals, flts, limit_n


def parse_structured_nl_cli(
    rows_text: str,
    cols_text: str,
    values_text: str,
    filters_text: str,
    available_fields: Sequence[str],
) -> Tuple[List[str], Optional[str], List[Dict[str, str]], List[Dict[str, Any]], Optional[int]]:
    """Parses explicit 4-field natural language inputs (Rows, Columns, Values, Filters)."""
    r_raw = str(rows_text or "").strip() or "DISCOM, SUPPLY_TYPE"
    c_raw = str(cols_text or "").strip()
    v_raw = str(values_text or "").strip() or "count of consumers, total billed amount"
    f_raw = re.sub(r"^(?:where|having|filtered\s+by|filter\s+by)\s+", "", str(filters_text or "").strip(), flags=re.IGNORECASE).strip()

    parts = [f"{r_raw} wise {v_raw}"]
    if c_raw:
        parts.append(f"vs {c_raw}")
    if f_raw:
        parts.append(f"where {f_raw}")
    return parse_nl_cli(" ".join(parts), available_fields)


def print_cmd_summary_table(
    summary_df: pd.DataFrame,
    val_specs: Sequence[Dict[str, str]],
    row_fields: Sequence[str],
    max_rows: int = 50,
) -> None:
    """Prints the summary table right in CMD with Indian number grouping and a GRAND TOTAL row."""
    print("\n[SUMMARY TABLE]")
    if summary_df.empty:
        print("  (No matching records)")
        return
    cols = [str(c) for c in summary_df.columns]
    count_cols = {s["label"] for s in val_specs if "COUNT" in s["agg"].upper()}

    def _fmt(val: Any, col_name: str) -> str:
        if val is None or (isinstance(val, float) and pd.isna(val)):
            return "-"
        if isinstance(val, (int, np.integer)):
            return format_in(int(val), 0)
        if isinstance(val, (float, np.floating)):
            return format_in(float(val), 0 if col_name in count_cols else 2)
        return str(val)

    disp_df = summary_df.head(max_rows)
    str_rows: List[List[str]] = [
        [_fmt(row_vals[i], cols[i]) for i in range(len(cols))]
        for row_vals in disp_df.itertuples(index=False, name=None)
    ]
    gt_row: List[str] = []
    for i, c_name in enumerate(cols):
        if c_name in row_fields:
            gt_row.append("GRAND TOTAL" if i == 0 else "")
        elif pd.api.types.is_numeric_dtype(summary_df[c_name]) and not c_name.startswith("Collection Efficiency") and not c_name.startswith("Avg "):
            gt_row.append(_fmt(summary_df[c_name].sum(), c_name))
        else:
            gt_row.append("")

    widths = [len(c) for c in cols]
    for r in str_rows + [gt_row]:
        for i, cell in enumerate(r):
            if len(cell) > widths[i]:
                widths[i] = len(cell)

    def _line(cells: Sequence[str], is_header: bool = False) -> str:
        out = []
        for i, cell in enumerate(cells):
            if not is_header and cols[i] not in row_fields and pd.api.types.is_numeric_dtype(summary_df[cols[i]]):
                out.append(cell.rjust(widths[i]))
            else:
                out.append(cell.ljust(widths[i]))
        return " | ".join(out)

    sep = "-+-".join("-" * w for w in widths)
    print(_line(cols, is_header=True))
    print(sep)
    for r in str_rows:
        print(_line(r))
    if len(summary_df) > max_rows:
        print(f"... ({format_in(len(summary_df) - max_rows)} more row(s) omitted; see summary CSV/Excel)")
    print(sep)
    print(_line(gt_row))


def parse_list_request_nl(
    request_text: str,
    summary_df: pd.DataFrame,
    row_fields: Sequence[str],
    avail_cols: Sequence[str],
) -> Tuple[str, List[Dict[str, Any]], str]:
    """
    Parses the post-summary natural-language list download request.
    Returns `(mode, extra_filters, filename_stem)` where mode is one of:
      'skip' | 'all' | 'split' | 'slice' | 'invalid'
    """
    raw = str(request_text or "").strip()
    low = raw.lower()
    if not raw or low in {"none", "no", "n", "skip", "exit", "quit", "done"}:
        return "skip", [], ""
    if low in {"all", "grand total", "everything", "full", "all consumers", "full list", "yes", "y"}:
        return "all", [], "GRAND_TOTAL"
    if low in {"each", "each group", "per group", "separate", "split", "all groups", "group wise", "groupwise"}:
        return "split", [], "GROUPS"

    # 1. Try matching bare row-group values shown in the CMD summary table (e.g. "KESCO", "DVVNL, MVVNL")
    tokens = [t.strip(" '\"") for t in re.split(r"\s*(?:,|\band\b|\bor\b)\s*", raw, flags=re.IGNORECASE) if t.strip(" '\"")]
    if tokens and not any(op in raw.lower() for op in (">=", "<=", "!=", "=", "<", ">", " is ", " in ", " where ")):
        matched_by_col: Dict[str, List[str]] = {}
        matched_all = True
        for tok in tokens:
            hit_col: Optional[str] = None
            hit_val: Optional[str] = None
            for rf in row_fields:
                if rf in summary_df.columns:
                    lut = {str(v).strip().upper(): str(v).strip() for v in summary_df[rf].dropna().unique()}
                    if tok.upper() in lut:
                        hit_col = rf
                        hit_val = lut[tok.upper()]
                        break
            if hit_col and hit_val is not None:
                matched_by_col.setdefault(hit_col, [])
                if hit_val not in matched_by_col[hit_col]:
                    matched_by_col[hit_col].append(hit_val)
            else:
                matched_all = False
                break
        if matched_all and matched_by_col:
            extra_flts: List[Dict[str, Any]] = []
            stem_parts: List[str] = []
            for col_name, vals in matched_by_col.items():
                if len(vals) == 1:
                    extra_flts.append({"field": col_name, "op": "=", "value": vals[0]})
                    stem_parts.append(vals[0])
                else:
                    extra_flts.append({"field": col_name, "op": "IN", "value": vals})
                    stem_parts.append("_".join(vals))
            return "slice", extra_flts, "_".join(stem_parts)

    # 2. Otherwise parse natural-language filter conditions (e.g. "DISCOM is KESCO and load kw >= 10")
    cleaned = re.sub(r"^(?:where|for|only|download|list\s+of|consumers\s+where)\s+", "", raw, flags=re.IGNORECASE).strip()
    _r, _c, _v, parsed_flts, _lim = parse_nl_cli(f"DISCOM wise count where {cleaned}", avail_cols)
    if parsed_flts:
        stem = "_".join(
            f"{f['field']}_{'-'.join(str(x) for x in f['value']) if isinstance(f['value'], list) else f['value']}"
            for f in parsed_flts
        )
        return "slice", parsed_flts, stem
    return "invalid", [], ""


def choose_export_format(row_count: int, col_count: int, requested: str) -> Tuple[str, Optional[str]]:
    req = requested.strip().lower()
    if req in {"csv", "csv.gz"}:
        return req, None
    if req == "xlsx":
        if row_count > EXCEL_HARD_MAX_ROWS:
            return "csv", f"Rows ({format_in(row_count)}) exceed Excel limit ({format_in(EXCEL_HARD_MAX_ROWS)}); switching to .csv."
        return "xlsx", None
    cells = row_count * max(1, col_count)
    if row_count > AUTO_EXCEL_MAX_ROWS or cells > AUTO_EXCEL_MAX_CELLS:
        return (
            "csv",
            f"Auto-switched detailed list to .csv ({format_in(row_count)} rows x {col_count} cols = "
            f"{format_in(cells)} cells > threshold {format_in(AUTO_EXCEL_MAX_ROWS)} rows / "
            f"{format_in(AUTO_EXCEL_MAX_CELLS)} cells). Use --format xlsx to force Excel.",
        )
    return "xlsx", None


def export_summary_xlsx(
    df: pd.DataFrame,
    out_path: Path,
    val_specs: Sequence[Dict[str, str]],
    row_fields: Sequence[str],
    is_2d: bool,
    detail_link_target: Optional[Path] = None,
    row_links: Optional[Dict[int, Path]] = None,
) -> float:
    t0 = time.perf_counter()
    count_cols = {s["label"] for s in val_specs if "COUNT" in s["agg"].upper()}
    if len(df) > STYLED_EXCEL_MAX_ROWS:
        wb = openpyxl.Workbook(write_only=True)
        ws = wb.create_sheet("Pivot Summary")
        ws.append([sanitize_xml(str(c)) for c in df.columns])
        for row in df.itertuples(index=False, name=None):
            ws.append([sanitize_xml(v) for v in row])
        wb.save(out_path)
        return time.perf_counter() - t0

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Pivot Summary"
    hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    hdr_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    gt_font = Font(name="Calibri", size=11, bold=True, color="0369A1")
    gt_fill = PatternFill(start_color="E0F2FE", end_color="E0F2FE", fill_type="solid")
    thin = Border(*(Side(style="thin", color="CBD5E1"),) * 4)
    double_gt = Border(
        top=Side(style="double", color="0284C7"),
        bottom=Side(style="double", color="0284C7"),
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
    )

    cols = [str(c) for c in df.columns]
    ws.append(["UPPCL Master Billing Dynamic Pivot Summary (Standalone)"])
    ws.cell(row=1, column=1).font = Font(name="Calibri", size=14, bold=True, color="0F172A")
    ws.append([f"Generated: {time.strftime('%Y-%m-%d %H:%M:%S')} | Pure Authentic Portal Data"])
    ws.append([])
    ws.append(cols)
    for i in range(1, len(cols) + 1):
        c = ws.cell(row=4, column=i)
        c.font, c.fill, c.border = hdr_font, hdr_fill, thin
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for row_idx, row in enumerate(df.itertuples(index=False, name=None)):
        ws.append([sanitize_xml(v) for v in row])
        r_idx = ws.max_row
        for ci, val in enumerate(row, 1):
            cell = ws.cell(row=r_idx, column=ci)
            cell.border = thin
            if isinstance(val, (int, float, np.integer, np.floating)) and not pd.isna(val):
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = "#,##,##0" if (isinstance(val, (int, np.integer)) or cols[ci - 1] in count_cols) else "#,##,##0.00"
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")
        if row_links and row_idx in row_links:
            rl_cell = ws.cell(row=r_idx, column=1)
            rl_cell.hyperlink = row_links[row_idx].resolve().as_uri()
            rl_cell.font = Font(name="Calibri", size=11, bold=True, color="1D4ED8", underline="single")

    # Grand total row
    gt_vals: List[Any] = []
    for i, c_name in enumerate(cols):
        if c_name in row_fields:
            gt_vals.append("GRAND TOTAL" if i == 0 else "")
        elif pd.api.types.is_numeric_dtype(df[c_name]) and not c_name.startswith("Collection Efficiency") and not c_name.startswith("Avg "):
            gt_vals.append(df[c_name].sum())
        else:
            gt_vals.append("")
    ws.append(gt_vals)
    gt_row = ws.max_row
    for ci, val in enumerate(gt_vals, 1):
        cell = ws.cell(row=gt_row, column=ci)
        cell.font, cell.fill, cell.border = gt_font, gt_fill, double_gt
        if isinstance(val, (int, float, np.integer, np.floating)) and not pd.isna(val):
            cell.alignment = Alignment(horizontal="right", vertical="center")
            cell.number_format = "#,##,##0" if (isinstance(val, (int, np.integer)) or cols[ci - 1] in count_cols) else "#,##,##0.00"

    for col in ws.columns:
        max_len = max(len(str(c.value or "")) for c in col)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(max_len + 4, 14), 48)
    if detail_link_target is not None:
        link_cell = ws.cell(row=gt_row, column=1)
        link_cell.hyperlink = detail_link_target.resolve().as_uri()
        link_cell.font = Font(name="Calibri", size=11, bold=True, color="1D4ED8", underline="single")
        note_cell = ws.cell(row=2, column=1)
        note_cell.value = f"{note_cell.value} | Click GRAND TOTAL to open Detail List: {detail_link_target.name}"
    ws.freeze_panes = "A5"
    wb.save(out_path)
    return time.perf_counter() - t0


def export_detail_csv(
    con: duckdb.DuckDBPyConnection,
    sql: str,
    params: Sequence[Any],
    out_path: Path,
    compress_gzip: bool,
) -> Tuple[int, float]:
    t0 = time.perf_counter()
    inlined = inline_params(sql, params)
    p_str = str(out_path).replace("\\", "/")
    comp = ", COMPRESSION GZIP" if compress_gzip else ""
    try:
        con.execute(f"COPY ({inlined}) TO {escape_sql_lit(p_str)} (FORMAT CSV, HEADER true{comp})")
        try:
            cnt = con.execute(
                f"SELECT COUNT(*) FROM read_csv_auto({escape_sql_lit(p_str)}, header=true, all_varchar=true, quote='\"', escape='\"')"
            ).fetchone()
        except Exception:
            cnt = con.execute(f"SELECT COUNT(*) FROM ({sql})", list(params)).fetchone()
        return (int(cnt[0]) if cnt else 0), time.perf_counter() - t0
    except Exception as exc:
        print(f"[WARN] Native DuckDB COPY fallback ({exc})", file=sys.stderr)
        cur = con.execute(sql, list(params))
        hdrs = [d[0] for d in cur.description] if cur.description else []
        opener = (lambda p: gzip.open(p, "wt", encoding="utf-8", newline="")) if compress_gzip else (
            lambda p: open(p, "w", encoding="utf-8", newline="")
        )
        n = 0
        with opener(out_path) as fh:
            w = csv.writer(fh)
            if hdrs:
                w.writerow(hdrs)
            while True:
                batch = cur.fetchmany(STREAM_BATCH_SIZE)
                if not batch:
                    break
                w.writerows(batch)
                n += len(batch)
        return n, time.perf_counter() - t0


def export_detail_xlsx_stream(
    con: duckdb.DuckDBPyConnection,
    sql: str,
    params: Sequence[Any],
    out_path: Path,
) -> Tuple[int, float]:
    t0 = time.perf_counter()
    wb = openpyxl.Workbook(write_only=True)
    ws = wb.create_sheet("Detailed List")
    cur = con.execute(sql, list(params))
    hdrs = [d[0] for d in cur.description] if cur.description else []
    h_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    h_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    h_cells = []
    for h in hdrs:
        cell = openpyxl.cell.WriteOnlyCell(ws, value=sanitize_xml(str(h)))
        cell.font, cell.fill = h_font, h_fill
        h_cells.append(cell)
    if h_cells:
        ws.append(h_cells)

    n = 0
    nxt = STREAM_PROGRESS_EVERY
    while True:
        batch = cur.fetchmany(STREAM_BATCH_SIZE)
        if not batch:
            break
        for row in batch:
            ws.append([sanitize_xml(v) for v in row])
        n += len(batch)
        if n >= nxt:
            print(f"  ... streamed {format_in(n)} rows")
            nxt += STREAM_PROGRESS_EVERY
    wb.save(out_path)
    return n, time.perf_counter() - t0


def detect_ram_bytes() -> Tuple[int, int]:
    """Detects `(total_bytes, available_bytes)` dynamically on Windows/Linux/macOS."""
    try:
        import psutil  # type: ignore

        vm = psutil.virtual_memory()
        return int(vm.total), int(vm.available)
    except Exception:
        pass
    if sys.platform == "win32":
        try:
            class _MS(ctypes.Structure):
                _fields_ = [
                    ("dwLength", ctypes.c_ulong),
                    ("dwMemoryLoad", ctypes.c_ulong),
                    ("ullTotalPhys", ctypes.c_ulonglong),
                    ("ullAvailPhys", ctypes.c_ulonglong),
                    ("ullTotalPageFile", ctypes.c_ulonglong),
                    ("ullAvailPageFile", ctypes.c_ulonglong),
                    ("ullTotalVirtual", ctypes.c_ulonglong),
                    ("ullAvailVirtual", ctypes.c_ulonglong),
                    ("ullAvailExtendedVirtual", ctypes.c_ulonglong),
                ]

            st_mem = _MS()
            st_mem.dwLength = ctypes.sizeof(_MS)
            if ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(st_mem)):
                return int(st_mem.ullTotalPhys), int(st_mem.ullAvailPhys)
        except Exception:
            pass
    if os.path.exists("/proc/meminfo"):
        try:
            info: Dict[str, int] = {}
            with open("/proc/meminfo", "r", encoding="utf-8") as fh:
                for line in fh:
                    parts = line.split()
                    if len(parts) >= 2 and parts[1].isdigit():
                        info[parts[0].rstrip(":")] = int(parts[1]) * 1024
            tot = info.get("MemTotal", 0)
            avl = info.get("MemAvailable", info.get("MemFree", 0))
            if tot > 0:
                return tot, max(0, avl or tot // 2)
        except Exception:
            pass
    fb = 4 * 1024**3
    return fb, fb // 2


def compute_dynamic_limits(
    temp_dir: str,
    threads_override: Optional[int] = None,
    mem_override: Optional[str] = None,
    max_temp_override: Optional[str] = None,
) -> Dict[str, Any]:
    """Computes host-appropriate DuckDB memory, threads, and disk-spill limits dynamically."""
    cpus = max(1, os.cpu_count() or 2)
    total_b, avail_b = detect_ram_bytes()
    safe_b = max(512 * 1024**2, int(min(avail_b * 0.65, total_b * 0.50)))
    safe_gib = safe_b / (1024**3)
    mem_str = mem_override or os.getenv("DUCKDB_MEMORY_LIMIT") or (
        f"{safe_gib:.1f}GiB" if safe_gib >= 1.0 else f"{max(512, safe_b // (1024**2))}MiB"
    )
    cpu_cap = max(1, cpus // 2) if cpus > 1 else 1
    mem_cap = max(1, int(safe_gib / 0.75))
    env_thr = os.getenv("DUCKDB_THREADS")
    if threads_override and threads_override > 0:
        threads = int(threads_override)
    elif env_thr and env_thr.strip().isdigit() and int(env_thr.strip()) > 0:
        threads = int(env_thr.strip())
    else:
        threads = max(1, min(cpus, cpu_cap, mem_cap))

    p = Path(temp_dir).resolve()
    while not p.exists() and p != p.parent:
        p = p.parent
    try:
        free_disk_gib = shutil.disk_usage(p).free / (1024**3)
    except OSError:
        free_disk_gib = 2.0
    max_temp = max_temp_override or os.getenv("DUCKDB_MAX_TEMP_SIZE") or f"{max(1, int(free_disk_gib * 0.50))}GiB"
    return {
        "cpus": cpus,
        "total_ram_gib": round(total_b / (1024**3), 2),
        "avail_ram_gib": round(avail_b / (1024**3), 2),
        "free_disk_gib": round(free_disk_gib, 1),
        "threads": threads,
        "memory_limit": mem_str,
        "max_temp_size": max_temp,
        "temp_dir": temp_dir,
    }


def _is_nonempty_data_file(fp: str) -> bool:
    try:
        sz = os.path.getsize(fp)
        if sz == 0:
            return False
        if fp.lower().endswith(".parquet"):
            return True
        if fp.lower().endswith(".gz") and sz <= 1024:
            with gzip.open(fp, "rb") as fh:
                return len(fh.read(1)) > 0
        return True
    except OSError:
        return True


def _target_pq_path(src_file: str, src_root: Path, pq_dir: Path) -> Path:
    sf = Path(src_file).resolve()
    try:
        rel = sf.relative_to(src_root.resolve())
    except ValueError:
        rel = Path(sf.name)
    nm = rel.name
    for suf in (".csv.gz", ".csv", ".gz", ".xlsx", ".xls", ".xlsm"):
        if nm.lower().endswith(suf):
            nm = nm[: -len(suf)]
            break
    return pq_dir / rel.parent / f"{nm}.parquet"


def inspect_parquet_cache_cli(
    src_dir: str,
    src_files: Sequence[str],
    con: Optional[duckdb.DuckDBPyConnection] = None,
    deep_validate: bool = False,
) -> Dict[str, Any]:
    src_root = Path(src_dir).resolve()
    pq_dir = src_root / PARQUET_DIR_NAME
    man_path = pq_dir / PARQUET_MANIFEST_NAME
    manifest_valid = False
    entries: Dict[str, Dict[str, Any]] = {}
    if man_path.is_file():
        try:
            data = json.loads(man_path.read_text(encoding="utf-8"))
            if isinstance(data, dict) and isinstance(data.get("entries"), dict):
                entries = data["entries"]
                manifest_valid = True
        except Exception:
            manifest_valid = False

    valid, new_f, mod_f, miss_f, corr_f, empty_f = [], [], [], [], [], []
    src_to_pq: Dict[str, str] = {}
    src_bytes = pq_bytes = 0
    for sf in src_files:
        k = os.path.normcase(os.path.abspath(sf))
        try:
            st_i = os.stat(sf)
            sz, mt = int(st_i.st_size), round(float(st_i.st_mtime), 6)
        except OSError:
            miss_f.append(sf)
            continue
        src_bytes += sz
        if not _is_nonempty_data_file(sf):
            empty_f.append(sf)
            continue
        ent = entries.get(k)
        if not ent:
            new_f.append(sf)
            continue
        if ent.get("status") == "empty_skipped":
            empty_f.append(sf)
            continue
        if int(ent.get("source_size", -1)) != sz or abs(float(ent.get("source_mtime", -1.0)) - mt) > 1e-3:
            mod_f.append(sf)
            continue
        pq_p = Path(str(ent.get("parquet_path") or _target_pq_path(sf, src_root, pq_dir)))
        if not pq_p.is_file() or pq_p.stat().st_size == 0:
            miss_f.append(sf)
            continue
        if deep_validate and con is not None:
            try:
                cnt = int(con.execute(f"SELECT COUNT(*) FROM read_parquet({escape_sql_lit(str(pq_p).replace(os.sep, '/'))})").fetchone()[0])
                if ent.get("record_count") is not None and int(ent["record_count"]) != cnt:
                    corr_f.append(sf)
                    continue
            except Exception:
                corr_f.append(sf)
                continue
        valid.append(sf)
        src_to_pq[sf] = str(pq_p)
        pq_bytes += int(pq_p.stat().st_size)

    try:
        free_b = shutil.disk_usage(pq_dir if pq_dir.exists() else src_root).free
    except OSError:
        free_b = 0

    ready = pq_dir.is_dir() and manifest_valid and not (new_f or mod_f or miss_f or corr_f) and len(valid) == (len(src_files) - len(empty_f))
    return {
        "parquet_dir": str(pq_dir),
        "manifest_path": str(man_path),
        "exists": pq_dir.is_dir(),
        "manifest_valid": manifest_valid,
        "valid": valid,
        "new": new_f,
        "modified": mod_f,
        "missing": miss_f,
        "corrupted": corr_f,
        "empty": empty_f,
        "src_to_pq": src_to_pq,
        "entries": entries,
        "src_bytes": src_bytes,
        "pq_bytes": pq_bytes,
        "free_bytes": free_b,
        "ready": ready,
    }


def build_parquet_cache_cli(
    con: duckdb.DuckDBPyConnection,
    src_dir: str,
    src_files: Sequence[str],
    compression: str = PARQUET_COMPRESSION,
) -> Dict[str, Any]:
    t0 = time.perf_counter()
    src_root = Path(src_dir).resolve()
    pq_dir = src_root / PARQUET_DIR_NAME
    pq_dir.mkdir(parents=True, exist_ok=True)
    rep = inspect_parquet_cache_cli(src_dir, src_files, con=con, deep_validate=False)
    entries = dict(rep["entries"])
    comp = compression if compression in {"ZSTD", "SNAPPY", "GZIP", "UNCOMPRESSED"} else "ZSTD"
    for ef in rep["empty"]:
        try:
            st_i = os.stat(ef)
            entries[os.path.normcase(os.path.abspath(ef))] = {
                "source_path": ef, "source_name": os.path.basename(ef),
                "source_size": int(st_i.st_size), "source_mtime": round(float(st_i.st_mtime), 6),
                "parquet_path": "", "parquet_size": 0, "record_count": 0,
                "status": "empty_skipped", "generated_at": time.strftime("%Y-%m-%dT%H:%M:%S"),
            }
        except OSError:
            pass
    todo = rep["new"] + rep["modified"] + rep["missing"] + rep["corrupted"]
    converted = rows_total = 0
    for idx, sf in enumerate(todo, 1):
        out_pq = _target_pq_path(sf, src_root, pq_dir)
        out_pq.parent.mkdir(parents=True, exist_ok=True)
        tmp_pq = out_pq.with_suffix(".parquet.tmp")
        if tmp_pq.exists():
            tmp_pq.unlink()
        st_i = os.stat(sf)
        src_lit = escape_sql_lit(sf.replace("\\", "/"))
        tmp_lit = escape_sql_lit(str(tmp_pq).replace("\\", "/"))
        con.execute(
            f"COPY (SELECT * FROM read_csv_auto([{src_lit}], all_varchar=true, quote='\"', escape='\"')) "
            f"TO {tmp_lit} (FORMAT PARQUET, COMPRESSION {comp})"
        )
        n_rows = int(con.execute(f"SELECT COUNT(*) FROM read_parquet({tmp_lit})").fetchone()[0])
        os.replace(tmp_pq, out_pq)
        entries[os.path.normcase(os.path.abspath(sf))] = {
            "source_path": sf, "source_name": os.path.basename(sf),
            "source_size": int(st_i.st_size), "source_mtime": round(float(st_i.st_mtime), 6),
            "parquet_path": str(out_pq), "parquet_size": int(out_pq.stat().st_size),
            "record_count": n_rows, "status": "valid", "compression": comp,
            "generated_at": time.strftime("%Y-%m-%dT%H:%M:%S"),
        }
        converted += 1
        rows_total += n_rows
        print(f"  [CACHE {idx}/{len(todo)}] {os.path.basename(sf)} -> {out_pq.name} ({format_in(n_rows)} rows)")

    man_path = pq_dir / PARQUET_MANIFEST_NAME
    tmp_man = man_path.with_suffix(".json.tmp")
    tmp_man.write_text(json.dumps({
        "version": 1, "source_dir": str(src_root), "parquet_dir": str(pq_dir),
        "compression": comp, "updated_at": time.strftime("%Y-%m-%dT%H:%M:%S"), "entries": entries,
    }, indent=2), encoding="utf-8")
    os.replace(tmp_man, man_path)
    post = inspect_parquet_cache_cli(src_dir, src_files, con=con, deep_validate=False)
    print(
        f"[CACHE DONE] Converted: {converted} | Reused: {len(rep['valid'])} | Empty skipped: {len(rep['empty'])} | "
        f"Rows: {format_in(rows_total)} | Cache size: {format_in(post['pq_bytes'] / (1024**2), 2)} MB | {time.perf_counter() - t0:.2f}s"
    )
    return post


def append_audit_sheet_cli(xlsx_path: Path, audit_meta: Dict[str, Any]) -> None:
    if not xlsx_path.is_file():
        return
    wb = openpyxl.load_workbook(xlsx_path)
    if "Export Audit" in wb.sheetnames:
        del wb["Export Audit"]
    ws = wb.create_sheet("Export Audit")
    ws.append(["Audit Field", "Value"])
    for k, v in audit_meta.items():
        ws.append([str(k), json.dumps(v, default=str) if isinstance(v, (dict, list)) else str(v)])
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 76
    wb.save(xlsx_path)


def plan_batches_cli(file_list: Sequence[str], target_mb: float) -> List[List[str]]:
    """Splits files into RAM-scaled batches matching Rule #14.12."""
    cap = max(32.0, float(target_mb or 200.0))
    batches: List[List[str]] = []
    cur: List[str] = []
    cur_mb = 0.0
    for f in file_list:
        try:
            sz_mb = os.path.getsize(f) / (1024 * 1024)
        except OSError:
            sz_mb = 16.0
        if cur and (cur_mb + sz_mb) > cap:
            batches.append(cur)
            cur = [f]
            cur_mb = sz_mb
        else:
            cur.append(f)
            cur_mb += sz_mb
    if cur:
        batches.append(cur)
    return batches or [list(file_list)]


def apply_derived_kpis_cli(df: pd.DataFrame, val_specs: Sequence[Dict[str, str]]) -> pd.DataFrame:
    if df.empty:
        return df
    out = df.copy()
    cnt_lbl = next((s["label"] for s in val_specs if "COUNT" in s["agg"].upper() and "DISTINCT" not in s["agg"].upper() and s["label"] in out.columns), None)
    if cnt_lbl:
        tot = float(pd.to_numeric(out[cnt_lbl], errors="coerce").fillna(0).sum())
        if tot > 0:
            out["% Share of Consumers"] = (pd.to_numeric(out[cnt_lbl], errors="coerce").fillna(0) / tot * 100.0).round(2)
    b_lbl = next((s["label"] for s in val_specs if s["field"].upper() == "BILLED_AMOUNT" and "SUM" in s["agg"].upper() and s["label"] in out.columns), None)
    p_lbl = next((s["label"] for s in val_specs if s["field"].upper() in {"TOTAL_PAY_AMT", "PAY_AMT"} and "SUM" in s["agg"].upper() and s["label"] in out.columns), None)
    if b_lbl and p_lbl:
        out["Collection Efficiency (%)"] = (
            pd.to_numeric(out[p_lbl], errors="coerce") / pd.to_numeric(out[b_lbl], errors="coerce").replace(0, pd.NA) * 100.0
        ).astype("Float64").round(2)
    return out


def main() -> int:
    parser = argparse.ArgumentParser(description="UPPCL Master Billing Dynamic Pivot (Standalone CLI)")
    parser.add_argument("--input", default="", help="Path to master data directory (prompts interactively if omitted)")
    parser.add_argument("--mapping", default="", help="Path to division mapping .xlsx (prompts interactively if omitted)")
    parser.add_argument("--no-mapping", action="store_true", help="Skip division mapping workbook (raw columns only)")
    parser.add_argument("--no-gui", action="store_true", help="Force CMD text-input prompts instead of OS picker dialogs")
    pq_grp = parser.add_mutually_exclusive_group()
    pq_grp.add_argument("--no-cache", action="store_true", help="Rule #15 Option 1: Continue without Parquet (original source files)")
    pq_grp.add_argument("--build-cache", action="store_true", help="Rule #15 Option 2: Build/refresh Parquet cache in <input>/Parquet/")
    pq_grp.add_argument("--use-cache", action="store_true", help="Rule #15 Option 3: Validate and use existing Parquet cache")
    parser.add_argument("--output", default=str(DEFAULT_OUTPUT_DIR), help="Output directory (default: ./output)")
    parser.add_argument("--discom", default="", help="Comma-separated DISCOMs (e.g. KESCO,MVVNL)")
    parser.add_argument("--division", default="", help="Comma-separated DIV_CODE values")
    parser.add_argument("--limit-files", type=int, default=0, help="Limit number of files scanned (0 = all)")
    parser.add_argument("--rows", default="DISCOM,SUPPLY_TYPE", help="Comma-separated row fields")
    parser.add_argument("--col", default="", help="Optional column cross-tab field")
    parser.add_argument("--values", default="ACCT_ID:COUNT,BILLED_AMOUNT:SUM", help="Metrics as FIELD:AGG,...")
    parser.add_argument("--filter", action="append", default=[], help="Repeatable filter FIELD=VAL1,VAL2")
    parser.add_argument("--where", default="", help="Optional read-only SQL WHERE predicate")
    parser.add_argument("--case-insensitive", action="store_true", help="Case-insensitive text filter matching (UPPER/TRIM)")
    parser.add_argument("--ask", default="", help="Natural language criteria & result request (auto-generates SQL)")
    parser.add_argument("--sql", default="", help="Direct read-only DuckDB SQL query against `master_data` view")
    parser.add_argument("--sql-file", default="", help="Path to file containing read-only DuckDB SQL query")
    parser.add_argument("--preset", default="", help="Load a saved query preset name from cache/saved_queries.json")
    parser.add_argument("--save-preset", default="", help="Save current NL/pivot query under this preset name")
    parser.add_argument("--audit", action="store_true", help="Run Data Quality & Completeness Audit and export CSV")
    parser.add_argument("--compare-input", default="", help="Optional previous-period folder for Month-over-Month comparison")
    parser.add_argument("--workflow", default="", help="Option A 5-stage billing workflow task (e.g. 'Prepare November 2026 Billing Performance Report for all DISCOMs')")
    parser.add_argument("--resume", default="", help="Resume a saved 5-stage workflow checkpoint by task_id")
    parser.add_argument("--approve-send", action="store_true", help="Explicitly approve sending the drafted email in --workflow / --resume mode")
    parser.add_argument("--approved-by", default="", help="Approver name/designation recorded when --approve-send is set")
    parser.add_argument("--no-nl", action="store_true", help="Skip interactive natural language prompt")
    parser.add_argument("--split-csv", action="store_true", help="Also export separate consumer-wise CSV per summary group")
    parser.add_argument("--format", default="csv", choices=["auto", "xlsx", "csv", "csv.gz"], help="Detail list export format (default: consumer-wise csv)")
    parser.add_argument("--skip-list", action="store_true", help="Export summary file only")
    parser.add_argument("--threads", type=int, default=0, help="Override DuckDB threads (0 = dynamic)")
    parser.add_argument("--memory-limit", default="", help="Override DuckDB memory limit (empty = dynamic)")
    parser.add_argument("--temp-dir", default="", help="Override DuckDB disk-spill temp directory")
    parser.add_argument("--max-temp-size", default="", help="Override DuckDB max temp spill size (empty = dynamic)")
    args = parser.parse_args()

    out_dir = Path(args.output)
    out_dir.mkdir(parents=True, exist_ok=True)
    stamp = time.strftime("%Y%m%d_%H%M%S")

    discoms = [x for x in args.discom.split(",") if x.strip()]
    divisions = [x for x in args.division.split(",") if x.strip()]
    row_fields = [x.strip() for x in args.rows.split(",") if x.strip()]
    col_field = args.col.strip() or None
    val_specs = parse_values(args.values)
    filters = parse_filters(args.filter)

    allow_gui = not args.no_gui

    # Rule #15: Never silently auto-import a hard-coded folder path
    if args.input.strip():
        selected_input = args.input.strip().strip('"').strip("'")
        if not os.path.isdir(selected_input):
            print(f"[ERROR] Specified --input folder does not exist: {selected_input}", file=sys.stderr)
            return 1
        files = scan_files(selected_input, discoms, divisions, args.limit_files or None)
        if not files:
            print(f"[ERROR] No matching CSV/CSV.GZ files found in: {selected_input}", file=sys.stderr)
            return 1
    else:
        picked_res = prompt_for_input_folder(discoms, divisions, args.limit_files or None, allow_gui=allow_gui)
        if picked_res is None:
            return 0
        selected_input, files = picked_res

    # Rule #15: Ask for mapping workbook unless explicitly passed or skipped
    if args.no_mapping:
        selected_mapping = ""
    elif args.mapping.strip():
        selected_mapping = args.mapping.strip().strip('"').strip("'")
        if not os.path.isfile(selected_mapping):
            print(f"[ERROR] Specified --mapping file does not exist: {selected_mapping}", file=sys.stderr)
            return 1
    else:
        picked_map = prompt_for_mapping_file(allow_gui=allow_gui)
        if picked_map is None:
            return 0
        selected_mapping = picked_map

    total_mb = sum(os.path.getsize(f) for f in files) / (1024 * 1024)
    spill_dir = args.temp_dir.strip() or os.getenv("DUCKDB_TEMP_DIR") or str(out_dir / ".duckdb_tmp")
    Path(spill_dir).mkdir(parents=True, exist_ok=True)
    limits = compute_dynamic_limits(
        spill_dir,
        threads_override=args.threads or None,
        mem_override=args.memory_limit.strip() or None,
        max_temp_override=args.max_temp_size.strip() or None,
    )
    print(
        f"[AUDIT] Selected folder: {selected_input}\n"
        f"[AUDIT] Selected mapping: {selected_mapping or 'Skipped (raw columns only)'}\n"
        f"[AUDIT] Files in scope: {format_in(len(files))} ({format_in(total_mb, 2)} MB) | Output dir: {out_dir}\n"
        f"[INFO] Host: {limits['cpus']} cores, {limits['avail_ram_gib']:.1f}/{limits['total_ram_gib']:.1f} GiB RAM free, "
        f"{limits['free_disk_gib']:.1f} GiB disk free -> DuckDB: threads={limits['threads']}, "
        f"memory_limit={limits['memory_limit']}, max_temp={limits['max_temp_size']}"
    )

    con = duckdb.connect(database=":memory:")
    con.execute(f"SET threads TO {int(limits['threads'])};")
    con.execute(f"SET memory_limit = {escape_sql_lit(limits['memory_limit'])};")
    con.execute(f"SET temp_directory = {escape_sql_lit(str(spill_dir).replace(os.sep, '/'))};")
    con.execute(f"SET max_temp_directory_size = {escape_sql_lit(limits['max_temp_size'])};")
    con.execute("SET enable_external_file_cache = false;")
    con.execute("SET preserve_insertion_order = false;")

    # Rule #15.2: Mandatory 3-option Parquet Processing Mode selection immediately after source validation
    pq_rep = inspect_parquet_cache_cli(selected_input, files, con=con, deep_validate=False)
    parquet_mode = ""
    if args.no_cache:
        parquet_mode = "no_cache"
    elif args.build_cache:
        parquet_mode = "build_cache"
    elif args.use_cache:
        parquet_mode = "use_cache"
    else:
        print(
            "\n[PARQUET PROCESSING MODE] (Rule #15)\n"
            f"  Source: {selected_input} ({format_in(len(files))} files, {format_in(pq_rep['src_bytes'] / (1024**2), 2)} MB)\n"
            f"  Parquet folder: {pq_rep['parquet_dir']} "
            f"(exists={'Yes' if pq_rep['exists'] else 'No'}, valid={len(pq_rep['valid'])}, "
            f"new={len(pq_rep['new'])}, modified={len(pq_rep['modified'])}, missing={len(pq_rep['missing'])})\n"
            "  1. Continue Without Parquet (Use Original Source Data) [Default]\n"
            "  2. Build / Refresh Parquet Files\n"
            "  3. Use Existing Parquet Files\n"
            "  C. Cancel"
        )
        while True:
            try:
                ch = input("Select processing mode [1/2/3/C] (Enter = 1): ").strip().lower()
            except EOFError:
                print("[CANCELLED] No Parquet processing mode selected.")
                con.close()
                return 0
            if ch in {"", "1"}:
                parquet_mode = "no_cache"
                break
            if ch == "2":
                parquet_mode = "build_cache"
                break
            if ch == "3":
                parquet_mode = "use_cache"
                break
            if ch in {"c", "cancel", "q", "quit"}:
                print("[CANCELLED] Parquet processing mode selection cancelled by user.")
                con.close()
                return 0
            print("  Please enter 1, 2, 3, or C.")

    if parquet_mode == "build_cache":
        pq_rep = build_parquet_cache_cli(con, selected_input, files)
        files = [pq_rep["src_to_pq"][f] for f in files if f in pq_rep["src_to_pq"]]
    elif parquet_mode == "use_cache":
        pq_rep = inspect_parquet_cache_cli(selected_input, files, con=con, deep_validate=True)
        if not pq_rep["ready"]:
            print(
                f"[WARN] Existing Parquet cache is incomplete/outdated/invalid "
                f"(new={len(pq_rep['new'])}, modified={len(pq_rep['modified'])}, "
                f"missing={len(pq_rep['missing'])}, corrupted={len(pq_rep['corrupted'])})."
            )
            try:
                ans = input("Refresh affected Parquet files now? [y/N]: ").strip().lower()
            except EOFError:
                ans = "n"
            if ans in {"y", "yes"}:
                pq_rep = build_parquet_cache_cli(con, selected_input, files)
            else:
                print("[CANCELLED] Declined Parquet cache repair; exiting without falling back to original CSVs.")
                con.close()
                return 0
        files = [pq_rep["src_to_pq"][f] for f in files if f in pq_rep["src_to_pq"]]
    print(f"[AUDIT] Processing mode: {parquet_mode} | Active files: {format_in(len(files))} | Free disk: {format_in(pq_rep['free_bytes'] / (1024**3), 1)} GiB")

    # Option A: 5-Stage Monthly Billing Performance Workflow (--workflow / --resume)
    if args.workflow.strip() or args.resume.strip():
        con.close()
        try:
            from models.task_models import TaskRequest
            from pipeline.workflow_runner import resume_billing_workflow, run_billing_workflow

            if args.resume.strip():
                _cp, final_res = resume_billing_workflow(
                    args.resume.strip(),
                    output_dir=str(out_dir),
                    overrides={
                        "source_dir": selected_input,
                        "prev_source_dir": args.compare_input.strip(),
                        "mapping_path": selected_mapping,
                        "use_mapping": bool(selected_mapping),
                        "parquet_mode": parquet_mode,
                        "approve_send_email": bool(args.approve_send),
                        "approved_by": args.approved_by.strip(),
                        "case_insensitive": bool(args.case_insensitive),
                    },
                )
            else:
                req = TaskRequest(
                    prompt=args.workflow.strip(),
                    source_dir=selected_input,
                    prev_source_dir=args.compare_input.strip(),
                    mapping_path=selected_mapping,
                    use_mapping=bool(selected_mapping),
                    parquet_mode=parquet_mode,
                    output_dir=str(out_dir),
                    discoms=discoms,
                    approve_send_email=bool(args.approve_send),
                    approved_by=args.approved_by.strip(),
                    case_insensitive=bool(args.case_insensitive),
                )
                _cp, final_res = run_billing_workflow(req)
            print(f"[WORKFLOW] {final_res.summary_message}")
            print(f"[WORKFLOW] Log: {final_res.log_file_path}")
            print(f"[WORKFLOW] Checkpoint: {final_res.checkpoint_path}")
            for chk_k, chk_v in final_res.verification_checks.items():
                print(f"  - {chk_k}: {'OK' if chk_v else 'FAIL'}")
            return 0 if final_res.overall_status.value in {"Completed", "Requires Approval"} else 1
        except ImportError:
            print(
                "[ERROR] Full 5-stage --workflow/--resume mode requires the repository's `pipeline/` and `models/` packages. "
                "When running standalone solo without those folders, use standard --ask / --audit / --compare-input flags.",
                file=sys.stderr,
            )
            return 1

    mapped = register_mapping(con, selected_mapping) if selected_mapping else 0
    if not selected_mapping:
        con.execute(
            "CREATE OR REPLACE TABLE div_map "
            "(DIV_CODE VARCHAR, DIVISION_NAME VARCHAR, CIRCLE_NAME VARCHAR, ZONE_NAME VARCHAR, DISCOM VARCHAR, DISTRICT VARCHAR)"
        )
    print(f"[INFO] Division mappings loaded: {format_in(mapped)}")

    nonempty_files = [f for f in files if _is_nonempty_data_file(f)]
    skipped_empty = len(files) - len(nonempty_files)
    if skipped_empty:
        print(f"[INFO] Skipped {format_in(skipped_empty)} empty 0-row file(s) from scan.")
    if not nonempty_files:
        print("[ERROR] No non-empty master data files remain in scope.")
        return 1
    files = nonempty_files

    data_read_expr = read_expr_for_files(files)
    ask_prompt = args.ask.strip()
    explicit_pivot_flags = {"--ask", "--rows", "--col", "--values", "--filter", "--where", "--sql", "--sql-file", "--preset"}
    has_explicit_pivot = any(a.split("=", 1)[0] in explicit_pivot_flags for a in sys.argv[1:])
    interactive_nl = False
    ask_limit: Optional[int] = None
    desc_cols = [str(r[0]) for r in con.execute(f"DESCRIBE SELECT * FROM {data_read_expr} LIMIT 0").fetchall()]
    avail_cols = list(dict.fromkeys(ALL_DERIVED_COLUMNS + desc_cols))

    # Optional --audit (Data Quality & Completeness Audit)
    if args.audit:
        t_au = time.perf_counter()
        tot_r = int(con.execute(f"SELECT COUNT(*) FROM {data_read_expr}").fetchone()[0])
        dist_a = int(con.execute(f'SELECT COUNT(DISTINCT NULLIF(TRIM(CAST("ACCT_ID" AS VARCHAR)), \'\')) FROM {data_read_expr}').fetchone()[0]) if "ACCT_ID" in desc_cols else 0
        dup_a = max(0, tot_r - dist_a) if "ACCT_ID" in desc_cols else 0
        unmap_cnt = 0
        if selected_mapping and "DIV_CODE" in desc_cols:
            unmap_cnt = int(con.execute(
                f'SELECT COUNT(DISTINCT UPPER(TRIM(CAST(d."DIV_CODE" AS VARCHAR)))) FROM {data_read_expr} d '
                f'LEFT JOIN div_map m ON UPPER(TRIM(CAST(d."DIV_CODE" AS VARCHAR))) = m."DIV_CODE" '
                f'WHERE m."DIV_CODE" IS NULL AND NULLIF(TRIM(CAST(d."DIV_CODE" AS VARCHAR)), \'\') IS NOT NULL'
            ).fetchone()[0])
        audit_csv = out_dir / f"data_quality_audit_{stamp}.csv"
        pd.DataFrame([{
            "Source": selected_input, "Mode": parquet_mode, "Total Files": len(files) + skipped_empty,
            "Skipped Empty": skipped_empty, "Total Rows": tot_r, "Distinct ACCT_ID": dist_a,
            "Duplicate ACCT_ID": dup_a, "Unmapped DIV_CODE": unmap_cnt, "Elapsed Sec": round(time.perf_counter() - t_au, 2),
        }]).to_csv(audit_csv, index=False)
        print(f"[AUDIT REPORT] Rows={format_in(tot_r)} | Empty={skipped_empty} | Dup ACCT_ID={format_in(dup_a)} | Unmapped DIV={unmap_cnt} -> {audit_csv}")

    # Optional --compare-input (Month-over-Month comparison)
    if args.compare_input.strip():
        prev_dir = args.compare_input.strip().strip('"').strip("'")
        if not os.path.isdir(prev_dir):
            print(f"[ERROR] --compare-input folder does not exist: {prev_dir}", file=sys.stderr)
            return 1
        prev_files = [f for f in scan_files(prev_dir, discoms, divisions, args.limit_files or None) if _is_nonempty_data_file(f)]
        if prev_files:
            prev_expr = read_expr_for_files(prev_files)
            def _mom_agg(expr_src: str, sfx: str) -> pd.DataFrame:
                p_cols = {str(r[0]).upper() for r in con.execute(f"DESCRIBE SELECT * FROM {expr_src} LIMIT 0").fetchall()}
                def _ns(col: str, al: str) -> str:
                    return f'COALESCE(SUM(TRY_CAST(d.{quote_ident(col)} AS DOUBLE)), 0) AS "{al}"' if col in p_cols else f'CAST(0 AS DOUBLE) AS "{al}"'
                return con.execute(
                    f'SELECT {field_expr("DISCOM")} AS "DISCOM", COUNT(*) AS "Consumers_{sfx}", '
                    f'{_ns("BILLED_AMOUNT", f"Billed_{sfx}")}, '
                    f'{_ns("TOTAL_PAY_AMT", f"Paid_{sfx}")}, '
                    f'{_ns("TOTAL_OUTSTANDING", f"Outstanding_{sfx}")} '
                    f'FROM {expr_src} d LEFT JOIN div_map m ON UPPER(TRIM(d."DIV_CODE")) = m."DIV_CODE" GROUP BY 1 ORDER BY 1'
                ).df()
            mom_df = pd.merge(_mom_agg(data_read_expr, "Curr"), _mom_agg(prev_expr, "Prev"), on="DISCOM", how="outer").fillna(0)
            mom_df["Consumers_Diff"] = mom_df["Consumers_Curr"] - mom_df["Consumers_Prev"]
            mom_csv = out_dir / f"mom_comparison_{stamp}.csv"
            mom_df.to_csv(mom_csv, index=False)
            print(f"[MoM] Exported comparison ({len(mom_df)} DISCOMs) -> {mom_csv}")

    # Optional direct --sql / --sql-file mode
    direct_sql = args.sql.strip()
    if args.sql_file.strip():
        sql_fp = Path(args.sql_file.strip().strip('"'))
        if not sql_fp.is_file():
            print(f"[ERROR] SQL file not found: {sql_fp}", file=sys.stderr)
            return 1
        direct_sql = sql_fp.read_text(encoding="utf-8").strip()
    if direct_sql:
        if direct_sql.endswith(";"):
            direct_sql = direct_sql[:-1].strip()
        if _FORBIDDEN_PRED_RE.search(direct_sql) or not re.match(r"^(?:SELECT|WITH)\b", direct_sql, re.IGNORECASE):
            print("[ERROR] Only safe read-only SELECT/WITH SQL queries are allowed.", file=sys.stderr)
            return 1
        has_lk = {"LOAD", "LOAD_UNIT"}.issubset({c.upper() for c in desc_cols})
        has_ab = "TOTAL_OUTSTANDING" in {c.upper() for c in desc_cols}
        d_lines = (f"    {load_kw_expr()} AS \"LOAD_KW\",\n" if has_lk else "") + (f"    {arrear_bucket_expr()} AS \"ARREAR_BUCKET\",\n" if has_ab else "")
        con.execute(
            f"CREATE OR REPLACE VIEW master_data AS\nSELECT\n"
            f"    {field_expr('DISCOM')} AS \"DISCOM\",\n"
            f"    {field_expr('ZONE_NAME')} AS \"ZONE_NAME\",\n"
            f"    {field_expr('CIRCLE_NAME')} AS \"CIRCLE_NAME\",\n"
            f"    {field_expr('DIVISION_NAME')} AS \"DIVISION_NAME\",\n"
            f"{d_lines}    d.*\nFROM {data_read_expr} d\n"
            f"LEFT JOIN div_map m ON UPPER(TRIM(d.\"DIV_CODE\")) = m.\"DIV_CODE\""
        )
        t_sq = time.perf_counter()
        sq_df = con.execute(direct_sql).df()
        sq_csv = out_dir / f"custom_sql_result_{stamp}.csv"
        sq_df.to_csv(sq_csv, index=False)
        print(f"[SQL RESULT] {format_in(len(sq_df))} row(s) in {time.perf_counter() - t_sq:.2f}s -> {sq_csv}")
        print(sq_df.head(25).to_string(index=False))
        con.close()
        return 0

    # Optional --preset loader
    if args.preset.strip() and SAVED_QUERIES_PATH.is_file():
        store = json.loads(SAVED_QUERIES_PATH.read_text(encoding="utf-8"))
        pr = store.get("presets", {}).get(args.preset.strip())
        if not pr:
            print(f"[ERROR] Preset '{args.preset.strip()}' not found in {SAVED_QUERIES_PATH}", file=sys.stderr)
            return 1
        row_fields, col_field, val_specs, nl_filters, ask_limit = parse_structured_nl_cli(
            pr.get("rows", ""), pr.get("cols", ""), pr.get("values", ""), pr.get("filters", ""), avail_cols
        )
        filters = list(filters) + nl_filters
        ask_prompt = f"Preset={args.preset.strip()}"
        print(f"[PRESET] Loaded '{args.preset.strip()}': Rows={row_fields} | Col={col_field} | Values={[v['label'] for v in val_specs]} | Filters={filters}")
    elif not ask_prompt and not args.no_nl and not has_explicit_pivot:
        interactive_nl = True
        print(
            "\n[SQL ANALYTICS AGENT] Chat in plain English to build & refine your DuckDB SQL query.\n"
            "  Examples: 'DISCOM wise count of consumers where load kw >= 5 and OPR_FLG is Y'\n"
            "  Follow-ups: 'add total outstanding', 'filter only KESCO', 'group by division', 'top 15', 'use LOAD_KW'\n"
            "  Commands: 'run' to execute Draft SQL | 'reset' to start over | 'cancel' to exit"
        )
        cur_rows: List[str] = []
        cur_col: Optional[str] = None
        cur_vals: List[Dict[str, str]] = []
        cur_flts: List[Dict[str, Any]] = []
        cur_lim: Optional[int] = None
        has_draft = False

        def _draft_sql_preview() -> str:
            dims = list(cur_rows) + ([cur_col] if cur_col else [])
            s_parts = [quote_ident(d) for d in dims]
            for sp in cur_vals:
                fn, ag, al = sp["field"], sp["agg"].upper(), quote_ident(sp["alias"])
                if "DISTINCT" in ag:
                    s_parts.append(f"COUNT(DISTINCT NULLIF(TRIM(CAST({quote_ident(fn)} AS VARCHAR)), '')) AS {al}")
                elif "COUNT" in ag:
                    s_parts.append(f"COUNT(*) AS {al}")
                elif "AVG" in ag or "MEAN" in ag:
                    s_parts.append(f"AVG(TRY_CAST({quote_ident(fn)} AS DOUBLE)) AS {al}")
                elif "MIN" in ag:
                    s_parts.append(f"MIN(TRY_CAST({quote_ident(fn)} AS DOUBLE)) AS {al}")
                elif "MAX" in ag:
                    s_parts.append(f"MAX(TRY_CAST({quote_ident(fn)} AS DOUBLE)) AS {al}")
                else:
                    s_parts.append(f"SUM(TRY_CAST({quote_ident(fn)} AS DOUBLE)) AS {al}")
            w_parts: List[str] = []
            for f in cur_flts:
                qf, fop, fval = quote_ident(f["field"]), str(f["op"]).upper(), f["value"]
                if fop in {">=", "<=", ">", "<"}:
                    w_parts.append(f"TRY_CAST({qf} AS DOUBLE) {fop} {float(fval):g}")
                elif fop == "LIKE":
                    w_parts.append(f"{qf} ILIKE {escape_sql_lit('%' + str(fval) + '%')}")
                elif fop in {"IN", "NOT IN"}:
                    items = ", ".join(escape_sql_lit(x) for x in (fval if isinstance(fval, list) else [fval]))
                    w_parts.append(f"{qf} {fop} ({items})")
                else:
                    w_parts.append(f"{qf} {fop} {escape_sql_lit(fval)}")
            w_sql = ("\nWHERE " + "\n  AND ".join(w_parts)) if w_parts else ""
            g_sql = f"\nGROUP BY {', '.join(quote_ident(d) for d in dims)}" if dims else ""
            l_sql = f"\nLIMIT {int(cur_lim)}" if cur_lim else ""
            return f"SELECT\n    " + ",\n    ".join(s_parts) + f"\nFROM master_data{w_sql}{g_sql}\nORDER BY 1{l_sql}"

        while True:
            try:
                user_turn = input("\nYou > ").strip()
            except EOFError:
                break
            low_t = user_turn.lower()
            if low_t in {"cancel", "exit", "quit", "q"}:
                print("[CANCELLED] Exited SQL Analytics Agent.")
                con.close()
                return 0
            if low_t in {"reset", "start over", "clear"}:
                cur_rows, cur_col, cur_vals, cur_flts, cur_lim, has_draft = [], None, [], [], None, False
                print("Agent > Started a fresh session. Tell me what summary you want.")
                continue
            if low_t in {"run", "execute", "go", "submit", "proceed"} or (not user_turn and has_draft):
                if not has_draft:
                    print("Agent > No draft SQL yet. Please describe your query first.")
                    continue
                print("Agent > Running final DuckDB SQL now...")
                break
            if not user_turn:
                print("Agent > Please describe your query (or type 'cancel' to exit).")
                continue

            # Conversational follow-up refinements on existing draft
            refined = False
            if has_draft:
                if "use load_kw" in low_t or "use load kw" in low_t:
                    for f in cur_flts:
                        if f["field"].upper() == "LOAD":
                            f["field"] = "LOAD_KW"
                            refined = True
                    if refined:
                        print("Agent > Switched LOAD filter to MRI-standard LOAD_KW.")
                elif "uppercase" in low_t or "fix case" in low_t:
                    for f in cur_flts:
                        if f["field"].upper() in {"OPR_FLG", "INF_BILL", "HEALTHY_CONSUMER"} and isinstance(f.get("value"), str):
                            f["value"] = f["value"].upper()
                            refined = True
                    if refined:
                        print("Agent > Uppercased flag filter value(s).")
                elif low_t.startswith("clear all filter"):
                    cur_flts, refined = [], True
                    print("Agent > Cleared all filters.")
                elif re.match(r"^(?:top|limit)\s+(\d+)$", low_t):
                    cur_lim = max(1, int(re.match(r"^(?:top|limit)\s+(\d+)$", low_t).group(1)))
                    refined = True
                    print(f"Agent > Set limit to Top {cur_lim} rows.")
                elif re.match(r"^(?:add|include|also show)\s+", low_t):
                    m_body = re.sub(r"^(?:add|include|also show)\s+", "", user_turn, flags=re.IGNORECASE)
                    _rr, _cc, add_v, _ff, _ll = parse_nl_cli(f"DISCOM wise {m_body}", avail_cols)
                    for av in add_v:
                        if not any(v["field"] == av["field"] and v["agg"] == av["agg"] for v in cur_vals):
                            av["alias"] = make_alias(av["label"], len(cur_vals))
                            cur_vals.append(av)
                            refined = True
                    if refined:
                        print("Agent > Added metric(s): " + ", ".join(v["label"] for v in cur_vals))
                elif re.match(r"^(?:filter|only|where)\s+", low_t):
                    f_body = re.sub(r"^(?:filter|only|where)\s+", "", user_turn, flags=re.IGNORECASE)
                    _rr, _cc, _vv, add_f, _ll = parse_nl_cli(f"DISCOM wise count where {f_body}", avail_cols)
                    if add_f:
                        for nf in add_f:
                            cur_flts = [f for f in cur_flts if not (f["field"].upper() == nf["field"].upper() and f["op"] == nf["op"])]
                            cur_flts.append(nf)
                        refined = True
                        print("Agent > Updated filter(s).")
                elif re.match(r"^(?:group by|instead by|rows)\s+", low_t):
                    body_g = re.sub(r"^(?:group by|instead by|rows)\s+", "", user_turn, flags=re.IGNORECASE)
                    gr_rows, _cc, _vv, _ff, _ll = parse_nl_cli(f"{body_g} wise count", avail_cols)
                    if gr_rows:
                        cur_rows, refined = gr_rows, True
                        print(f"Agent > Updated row grouping to {', '.join(cur_rows)}.")

            if not refined:
                cur_rows, cur_col, cur_vals, cur_flts, cur_lim = parse_nl_cli(user_turn, avail_cols)
                has_draft = True
                print("Agent > Prepared a draft DuckDB SQL query.")

            print("\n[DRAFT SQL]\n" + _draft_sql_preview())
            if any(f["field"].upper() == "LOAD" for f in cur_flts) and "LOAD_KW" in avail_cols:
                print("Agent > Tip: Say 'use LOAD_KW' to switch from raw LOAD to MRI-standard converted kW load.")
            print("Agent > Reply with changes, or type 'run' to execute this SQL.")

        if not has_draft:
            cur_rows, cur_col, cur_vals, cur_flts, cur_lim = parse_structured_nl_cli("", "", "", "", avail_cols)
        row_fields, col_field, val_specs, nl_filters, ask_limit = cur_rows, cur_col, cur_vals, cur_flts, cur_lim
        filters = list(filters) + nl_filters
        ask_prompt = "conversational-agent"
        print(f"[AGENT FINAL] Rows={row_fields} | Col={col_field} | Values={[v['label'] for v in val_specs]} | Filters={filters}")
        if args.save_preset.strip():
            SAVED_QUERIES_PATH.parent.mkdir(parents=True, exist_ok=True)
            st_data = json.loads(SAVED_QUERIES_PATH.read_text(encoding="utf-8")) if SAVED_QUERIES_PATH.is_file() else {"presets": {}, "history": []}
            st_data.setdefault("presets", {})[args.save_preset.strip()] = {
                "rows": ", ".join(row_fields), "cols": col_field or "", "values": ", ".join(v["label"] for v in val_specs),
                "filters": " and ".join(f"{f['field']} {f['op']} {f['value']}" for f in filters),
                "saved_at": time.strftime("%Y-%m-%d %H:%M:%S"),
            }
            SAVED_QUERIES_PATH.write_text(json.dumps(st_data, indent=2), encoding="utf-8")
            print(f"[PRESET] Saved '{args.save_preset.strip()}' -> {SAVED_QUERIES_PATH}")
    elif ask_prompt:
        row_fields, col_field, val_specs, nl_filters, ask_limit = parse_nl_cli(ask_prompt, avail_cols)
        filters = list(filters) + nl_filters
        print(f"[NL] Prompt: {ask_prompt}")
        print(f"[NL] Rows={row_fields} | Col={col_field} | Values={[v['label'] for v in val_specs]} | Filters={filters}")

    used_fields = {f.upper() for f in row_fields + ([col_field] if col_field else [])}
    used_fields.update(f["field"].upper() for f in filters)
    needs_join = bool(used_fields & ADMIN_JOIN_FIELDS)
    from_sql = f"FROM {data_read_expr} d"
    if needs_join:
        from_sql += '\nLEFT JOIN div_map m ON UPPER(TRIM(d."DIV_CODE")) = m."DIV_CODE"'
    where_sql, params = build_where(filters, args.where or None, case_insensitive=args.case_insensitive)

    select_parts = [f"{field_expr(r)} AS {quote_ident(r)}" for r in row_fields]
    group_parts = [field_expr(r) for r in row_fields]
    if col_field:
        select_parts.append(f"{field_expr(col_field)} AS {quote_ident(col_field)}")
        group_parts.append(field_expr(col_field))
    for spec in val_specs:
        f_name, agg, alias = spec["field"], spec["agg"], quote_ident(spec["alias"])
        target = field_expr(f_name) if f_name.upper() in ALL_DERIVED_COLUMNS else f"d.{quote_ident(f_name)}"
        if "DISTINCT" in agg:
            expr = f"COUNT(DISTINCT NULLIF(TRIM(CAST({target} AS VARCHAR)), ''))"
        elif "COUNT" in agg:
            expr = "COUNT(*)"
        elif "AVG" in agg or "MEAN" in agg:
            expr = f"AVG(TRY_CAST({target} AS DOUBLE))" if f_name in NUMERIC_COLUMNS else "COUNT(*)"
        elif "MIN" in agg:
            expr = f"MIN(TRY_CAST({target} AS DOUBLE))" if f_name in NUMERIC_COLUMNS else f"MIN({target})"
        elif "MAX" in agg:
            expr = f"MAX(TRY_CAST({target} AS DOUBLE))" if f_name in NUMERIC_COLUMNS else f"MAX({target})"
        else:
            expr = f"SUM(TRY_CAST({target} AS DOUBLE))" if f_name in NUMERIC_COLUMNS else "COUNT(*)"
        select_parts.append(f"{expr} AS {alias}")

    order_sql = "ORDER BY " + ", ".join(str(i + 1) for i in range(len(group_parts)))
    pivot_sql = (
        f"SELECT {', '.join(select_parts)}\n{from_sql}{where_sql}\n"
        f"GROUP BY {', '.join(group_parts)}\n{order_sql}"
    )
    if ask_prompt:
        print(f"[SQL]\n{inline_params(pivot_sql, params)}")

    t_q = time.perf_counter()
    can_batch = all("DISTINCT" not in s["agg"].upper() for s in val_specs)
    batch_target_mb = max(64.0, limits["avail_ram_gib"] * 1024.0 * 0.04)
    batches = plan_batches_cli(files, batch_target_mb) if can_batch else [list(files)]
    if can_batch and len(batches) > 1:
        dim_fields = list(row_fields) + ([col_field] if col_field else [])
        b_selects = [f"{field_expr(f)} AS {quote_ident(f)}" for f in dim_fields] + ['COUNT(*) AS "__batch_row_count__"']
        f_selects = [quote_ident(f) for f in dim_fields]
        for idx, s in enumerate(val_specs):
            fn, ag, al = s["field"], s["agg"].upper(), quote_ident(s["alias"])
            tgt = field_expr(fn) if fn.upper() in ALL_DERIVED_COLUMNS else f"d.{quote_ident(fn)}"
            if "AVG" in ag or "MEAN" in ag:
                if fn in NUMERIC_COLUMNS:
                    b_selects.append(f'SUM(TRY_CAST({tgt} AS DOUBLE)) AS "__avg_s_{idx}__"')
                    b_selects.append(f'COUNT(TRY_CAST({tgt} AS DOUBLE)) AS "__avg_c_{idx}__"')
                    f_selects.append(f'SUM("__avg_s_{idx}__") / NULLIF(SUM("__avg_c_{idx}__"), 0) AS {al}')
                else:
                    b_selects.append(f"COUNT(*) AS {al}")
                    f_selects.append(f"SUM({al}) AS {al}")
            elif "COUNT" in ag:
                b_selects.append(f"COUNT(*) AS {al}")
                f_selects.append(f"SUM({al}) AS {al}")
            elif "MIN" in ag:
                b_selects.append(f"MIN(TRY_CAST({tgt} AS DOUBLE)) AS {al}" if fn in NUMERIC_COLUMNS else f"MIN({tgt}) AS {al}")
                f_selects.append(f"MIN({al}) AS {al}")
            elif "MAX" in ag:
                b_selects.append(f"MAX(TRY_CAST({tgt} AS DOUBLE)) AS {al}" if fn in NUMERIC_COLUMNS else f"MAX({tgt}) AS {al}")
                f_selects.append(f"MAX({al}) AS {al}")
            else:
                b_selects.append(f"SUM(TRY_CAST({tgt} AS DOUBLE)) AS {al}" if fn in NUMERIC_COLUMNS else f"COUNT(*) AS {al}")
                f_selects.append(f"SUM({al}) AS {al}")
        gb_b = ", ".join(field_expr(f) for f in dim_fields)
        partials: List[pd.DataFrame] = []
        for b_idx, batch in enumerate(batches, 1):
            b_from = f"FROM {read_expr_for_files(batch)} d" + ('\nLEFT JOIN div_map m ON UPPER(TRIM(d."DIV_CODE")) = m."DIV_CODE"' if needs_join else "")
            b_sql = f"SELECT {', '.join(b_selects)}\n{b_from}{where_sql}\nGROUP BY {gb_b}"
            partials.append(con.execute(b_sql, params).df())
        combined = pd.concat(partials, ignore_index=True) if partials else pd.DataFrame()
        if combined.empty:
            raw_df = combined
            expected_rows = 0
        else:
            con.register("_cli_partials", combined)
            expected_rows = int(con.execute('SELECT COALESCE(SUM("__batch_row_count__"), 0) FROM _cli_partials').fetchone()[0])
            gb_f = ", ".join(quote_ident(f) for f in dim_fields)
            raw_df = con.execute(f"SELECT {', '.join(f_selects)} FROM _cli_partials GROUP BY {gb_f} ORDER BY 1").df()
            con.unregister("_cli_partials")
        print(f"[INFO] RAM-scaled batched execution completed across {len(batches)} batch(es).")
    else:
        raw_df = con.execute(pivot_sql, params).df()
        expected_rows = int(con.execute(f"SELECT COUNT(*) {from_sql}{where_sql}", params).fetchone()[0])
    if ask_limit and not raw_df.empty and val_specs[0]["alias"] in raw_df.columns:
        raw_df = raw_df.sort_values(by=val_specs[0]["alias"], ascending=False).head(ask_limit)
    q_elapsed = time.perf_counter() - t_q
    print(f"[INFO] Pivot query complete in {q_elapsed:.2f}s | Source rows: {format_in(expected_rows)} | Groups: {format_in(len(raw_df))}")

    # Reshape summary early so both Summary CSV and per-group CSV lists stay 100% consistent
    if col_field and not raw_df.empty:
        v0 = val_specs[0]
        pt = pd.pivot_table(raw_df, index=row_fields, columns=col_field, values=v0["alias"], aggfunc="sum", fill_value=0)
        pt.columns = [str(c) for c in pt.columns]
        pt["Grand Total"] = pt.sum(axis=1)
        summary_df = pt.reset_index()
    else:
        summary_df = apply_derived_kpis_cli(raw_df.rename(columns={s["alias"]: s["label"] for s in val_specs}), val_specs)

    # Always show formatted Summary Table right in CMD (Indian number grouping, Rule #8)
    print_cmd_summary_table(summary_df, val_specs, row_fields)

    # Parity check against COUNT metric immediately after showing summary
    for spec in val_specs:
        if spec["agg"] == "COUNT" and spec["alias"] in raw_df.columns and not ask_limit:
            sum_cnt = int(round(float(raw_df[spec["alias"]].sum())))
            status = "[PARITY OK]" if sum_cnt == expected_rows else "[PARITY MISMATCH]"
            print(f"{status} Summary {spec['label']}={format_in(sum_cnt)} vs SQL COUNT(*)={format_in(expected_rows)}")

    # Always export Summary CSV alongside Excel Summary
    summary_csv_path = out_dir / f"master_pivot_summary_{stamp}.csv"
    t_sc = time.perf_counter()
    summary_df.to_csv(summary_csv_path, index=False, encoding="utf-8")
    print(f"[SUMMARY CSV] Exported {format_in(len(summary_df))} group(s) -> {summary_csv_path} ({time.perf_counter() - t_sc:.2f}s)")

    # Helper closures for consumer-wise detail exports
    detail_from = f"FROM {data_read_expr} d\nLEFT JOIN div_map m ON UPPER(TRIM(d.\"DIV_CODE\")) = m.\"DIV_CODE\""
    _desc_upper = {c.upper() for c in desc_cols}
    _detail_derived_cols = [
        c for c in ALL_DERIVED_COLUMNS
        if (c != "LOAD_KW" or {"LOAD", "LOAD_UNIT"}.issubset(_desc_upper))
        and (c != "ARREAR_BUCKET" or "TOTAL_OUTSTANDING" in _desc_upper)
    ]
    derived_sel = ", ".join(f"{field_expr(c)} AS {quote_ident(c)}" for c in _detail_derived_cols)

    def _export_split_groups(row_links_map: Dict[int, Path]) -> None:
        if summary_df.empty or not row_fields:
            return
        groups_dir = out_dir / f"groups_{stamp}"
        groups_dir.mkdir(parents=True, exist_ok=True)
        cnt_col = next((s["label"] for s in val_specs if s["agg"] == "COUNT" and s["label"] in summary_df.columns), None)
        print(f"[SPLIT CSV] Exporting {format_in(len(summary_df))} group CSV file(s) -> {groups_dir}")
        for row_idx, row_dict in enumerate(summary_df.to_dict(orient="records")):
            grp_filters = list(filters) + [{"field": rf, "op": "=", "value": str(row_dict[rf])} for rf in row_fields]
            grp_where, grp_params = build_where(grp_filters, args.where or None, case_insensitive=args.case_insensitive)
            grp_sql = f"SELECT {derived_sel}, d.*\n{detail_from}{grp_where}"
            raw_stem = "_".join(str(row_dict[rf]) for rf in row_fields)
            safe_stem = re.sub(r"[^a-zA-Z0-9._-]+", "_", raw_stem).strip("._-")[:90] or f"group_{row_idx + 1}"
            tmp_grp = groups_dir / f"{safe_stem}.csv"
            g_rows, g_elapsed = export_detail_csv(con, grp_sql, grp_params, tmp_grp, compress_gzip=False)
            final_grp = groups_dir / f"{safe_stem}_{g_rows}_consumers.csv"
            if final_grp.exists():
                final_grp.unlink()
            tmp_grp.rename(final_grp)
            row_links_map[row_idx] = final_grp
            if cnt_col is not None:
                exp_g = int(round(float(row_dict[cnt_col])))
                g_status = "[PARITY OK]" if g_rows == exp_g else "[PARITY MISMATCH]"
                print(f"  {g_status} {final_grp.name} ({format_in(g_rows)} rows, {g_elapsed:.2f}s)")
            else:
                print(f"  [LIST] {final_grp.name} ({format_in(g_rows)} rows, {g_elapsed:.2f}s)")

    list_path: Optional[Path] = None
    row_links: Dict[int, Path] = {}

    if interactive_nl and not args.skip_list:
        print(
            "\n[LIST DOWNLOAD] After reviewing the summary above, specify in natural language which consumer-wise CSV list to download:\n"
            "  Examples: 'KESCO' | 'DVVNL, MVVNL' | 'DISCOM is MVVNL and load kw >= 10' | 'all' | 'each group' | Enter/'none' to skip"
        )
        while True:
            try:
                list_req = input("Download consumer-wise CSV list for: ").strip()
            except EOFError:
                break
            mode, extra_flts, req_stem = parse_list_request_nl(list_req, summary_df, row_fields, avail_cols)
            if mode == "skip":
                if not list_path and not row_links:
                    print("[LIST] Skipped consumer-wise list export per user selection.")
                break
            if mode == "invalid":
                print(f"  [WARN] Could not understand '{list_req}'. Try a group name from the table, a filter like 'OPR_FLG is Y', 'all', 'each group', or Enter to skip.")
                continue
            if mode == "all":
                detail_sql = f"SELECT {derived_sel}, d.*\n{detail_from}{where_sql}"
                sample_cols = con.execute(f"DESCRIBE {detail_sql} LIMIT 0", params).fetchall()
                col_count = len(sample_cols)
                resolved_fmt, notice = choose_export_format(expected_rows, col_count, args.format)
                if notice:
                    print(f"[NOTICE] {notice}")
                list_path = out_dir / f"master_detail_list_{stamp}.{resolved_fmt}"
                if resolved_fmt == "csv":
                    actual_rows, l_elapsed = export_detail_csv(con, detail_sql, params, list_path, compress_gzip=False)
                elif resolved_fmt == "csv.gz":
                    actual_rows, l_elapsed = export_detail_csv(con, detail_sql, params, list_path, compress_gzip=True)
                else:
                    actual_rows, l_elapsed = export_detail_xlsx_stream(con, detail_sql, params, list_path)
                status = "[PARITY OK]" if actual_rows == expected_rows else "[PARITY MISMATCH]"
                print(f"[LIST] Exported {format_in(actual_rows)} row(s) x {col_count} cols -> {list_path} ({l_elapsed:.2f}s) | {status}")
            elif mode == "split":
                _export_split_groups(row_links)
            elif mode == "slice":
                sl_filters = list(filters) + extra_flts
                sl_where, sl_params = build_where(sl_filters, args.where or None, case_insensitive=args.case_insensitive)
                sl_sql = f"SELECT {derived_sel}, d.*\n{detail_from}{sl_where}"
                safe_stem = re.sub(r"[^a-zA-Z0-9._-]+", "_", req_stem).strip("._-")[:90] or "slice"
                tmp_sl = out_dir / f"{safe_stem}_{stamp}.csv"
                sl_rows, sl_elapsed = export_detail_csv(con, sl_sql, sl_params, tmp_sl, compress_gzip=False)
                final_sl = out_dir / f"{safe_stem}_{sl_rows}_consumers.csv"
                if final_sl.exists():
                    final_sl.unlink()
                tmp_sl.rename(final_sl)
                if list_path is None:
                    list_path = final_sl
                # Check parity against matching summary row when a single exact group matches
                cnt_col = next((s["label"] for s in val_specs if s["agg"] == "COUNT" and s["label"] in summary_df.columns), None)
                exp_sl: Optional[int] = None
                if cnt_col is not None and len(extra_flts) == 1 and extra_flts[0]["op"] == "=" and extra_flts[0]["field"] in summary_df.columns:
                    sub = summary_df[summary_df[extra_flts[0]["field"]].astype(str) == str(extra_flts[0]["value"])]
                    if not sub.empty:
                        exp_sl = int(round(float(sub[cnt_col].sum())))
                        for r_idx in sub.index:
                            row_links[int(r_idx)] = final_sl
                if exp_sl is not None:
                    sl_status = "[PARITY OK]" if sl_rows == exp_sl else "[PARITY MISMATCH]"
                    print(f"[LIST] {sl_status} Exported {format_in(sl_rows)} row(s) -> {final_sl} ({sl_elapsed:.2f}s)")
                else:
                    print(f"[LIST] Exported {format_in(sl_rows)} row(s) -> {final_sl} ({sl_elapsed:.2f}s)")
    elif not args.skip_list:
        detail_sql = f"SELECT {derived_sel}, d.*\n{detail_from}{where_sql}"
        sample_cols = con.execute(f"DESCRIBE {detail_sql} LIMIT 0", params).fetchall()
        col_count = len(sample_cols)
        resolved_fmt, notice = choose_export_format(expected_rows, col_count, args.format)
        if notice:
            print(f"[NOTICE] {notice}")

        list_path = out_dir / f"master_detail_list_{stamp}.{resolved_fmt}"
        if resolved_fmt == "csv":
            actual_rows, l_elapsed = export_detail_csv(con, detail_sql, params, list_path, compress_gzip=False)
        elif resolved_fmt == "csv.gz":
            actual_rows, l_elapsed = export_detail_csv(con, detail_sql, params, list_path, compress_gzip=True)
        else:
            actual_rows, l_elapsed = export_detail_xlsx_stream(con, detail_sql, params, list_path)

        status = "[PARITY OK]" if actual_rows == expected_rows else "[PARITY MISMATCH]"
        print(
            f"[LIST] Exported {format_in(actual_rows)} row(s) x {col_count} cols -> {list_path} "
            f"({l_elapsed:.2f}s) | {status}"
        )
        if args.split_csv:
            _export_split_groups(row_links)
    else:
        print("[LIST] Skipped consumer-wise list export per user selection.")

    summary_path = out_dir / f"master_pivot_summary_{stamp}.xlsx"
    s_elapsed = export_summary_xlsx(
        summary_df,
        summary_path,
        val_specs,
        row_fields,
        is_2d=bool(col_field),
        detail_link_target=list_path,
        row_links=row_links or None,
    )
    print(f"[SUMMARY] Exported {format_in(len(summary_df))} group(s) -> {summary_path} ({s_elapsed:.2f}s)")

    audit_meta = {
        "source_dir": selected_input,
        "mapping_path": selected_mapping or "Skipped",
        "parquet_mode": parquet_mode,
        "parquet_dir": pq_rep["parquet_dir"] if parquet_mode != "no_cache" else "N/A (Option 1)",
        "active_files": len(files),
        "skipped_empty_files": skipped_empty,
        "expected_rows": expected_rows,
        "rows": row_fields,
        "column_field": col_field or "None",
        "values": [v["label"] for v in val_specs],
        "filters": filters,
        "case_insensitive": bool(args.case_insensitive),
        "summary_csv": str(summary_csv_path),
        "detail_list": str(list_path) if list_path else "Skipped",
        "query_elapsed_sec": round(q_elapsed, 2),
    }
    try:
        append_audit_sheet_cli(summary_path, audit_meta)
        (Path(str(summary_path) + ".meta.json")).write_text(json.dumps(audit_meta, indent=2, default=str), encoding="utf-8")
    except Exception as exc:
        print(f"[WARN] Could not write export audit metadata: {exc}", file=sys.stderr)

    con.close()
    print("[DONE] Standalone execution completed successfully.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
