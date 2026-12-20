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
ALL_DERIVED_COLUMNS = DERIVED_ADMIN_COLUMNS + DERIVED_LOAD_COLUMNS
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


def field_expr(col: str) -> str:
    u = col.upper()
    m = escape_sql_lit(MISSING_LABEL)
    if u == "LOAD_KW":
        return load_kw_expr()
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


def build_where(filters: Sequence[Dict[str, Any]], custom_where: Optional[str]) -> Tuple[str, List[Any]]:
    clauses: List[str] = []
    params: List[Any] = []
    for f in filters:
        expr = field_expr(f["field"])
        op = str(f.get("op", "IN")).upper()
        val = f.get("value")
        if op == "=":
            clauses.append(f"{expr} = ?")
            params.append(str(val))
        elif op == "!=":
            clauses.append(f"{expr} != ?")
            params.append(str(val))
        elif op in {"IN", "NOT IN"}:
            vals = list(val) if isinstance(val, (list, tuple, set)) else [val]
            if not vals:
                if op == "IN":
                    clauses.append("1 = 0")
                continue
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
    m_wh = re.search(r"\b(?:where|having)\b\s+(.+)$", w, re.IGNORECASE)
    if m_wh:
        crit.append(m_wh.group(1).strip())
        w = w[: m_wh.start()].strip()

    col_f: Optional[str] = None
    m_col = re.search(r"\b(?:vs\.?|versus|across)\s+([a-zA-Z0-9_\s]+)$", w, re.IGNORECASE)
    if m_col:
        col_f = _match(m_col.group(1))
        w = w[: m_col.start()].strip()

    m_wise = re.search(r"^(.+?)[-\s]+wise\b", w, re.IGNORECASE)
    if m_wise:
        rz = re.sub(r"^(?:show|give|get|generate|list)\s+", "", m_wise.group(1), flags=re.IGNORECASE)
        rows = _find_all(rz)
        mz = w[m_wise.end() :].strip(" ,:-")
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
            m_eq = re.match(r"^(.+?)(?:\s*(!=|<>|=)\s*|\s+(not\s+in|in|is)\s+)(.+)$", c, re.IGNORECASE)
            if m_eq:
                fc = _resolve_filter_col(m_eq.group(1))
                op_r = re.sub(r"\s+", " ", (m_eq.group(2) or m_eq.group(3) or "").upper())
                vs = [x.strip(" '\"") for x in re.split(r"\s*(?:,|\bor\b)\s*", m_eq.group(4), flags=re.IGNORECASE) if x.strip(" '\"")]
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
        elif pd.api.types.is_numeric_dtype(summary_df[c_name]):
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
        elif pd.api.types.is_numeric_dtype(df[c_name]):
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


def main() -> int:
    parser = argparse.ArgumentParser(description="UPPCL Master Billing Dynamic Pivot (Standalone CLI)")
    parser.add_argument("--input", default="", help="Path to master data directory (prompts interactively if omitted)")
    parser.add_argument("--mapping", default="", help="Path to division mapping .xlsx (prompts interactively if omitted)")
    parser.add_argument("--no-mapping", action="store_true", help="Skip division mapping workbook (raw columns only)")
    parser.add_argument("--no-gui", action="store_true", help="Force CMD text-input prompts instead of OS picker dialogs")
    parser.add_argument("--output", default=str(DEFAULT_OUTPUT_DIR), help="Output directory (default: ./output)")
    parser.add_argument("--discom", default="", help="Comma-separated DISCOMs (e.g. KESCO,MVVNL)")
    parser.add_argument("--division", default="", help="Comma-separated DIV_CODE values")
    parser.add_argument("--limit-files", type=int, default=0, help="Limit number of files scanned (0 = all)")
    parser.add_argument("--rows", default="DISCOM,SUPPLY_TYPE", help="Comma-separated row fields")
    parser.add_argument("--col", default="", help="Optional column cross-tab field")
    parser.add_argument("--values", default="ACCT_ID:COUNT,BILLED_AMOUNT:SUM", help="Metrics as FIELD:AGG,...")
    parser.add_argument("--filter", action="append", default=[], help="Repeatable filter FIELD=VAL1,VAL2")
    parser.add_argument("--where", default="", help="Optional read-only SQL WHERE predicate")
    parser.add_argument("--ask", default="", help="Natural language criteria & result request (auto-generates SQL)")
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

    mapped = register_mapping(con, selected_mapping) if selected_mapping else 0
    if not selected_mapping:
        con.execute(
            "CREATE OR REPLACE TABLE div_map "
            "(DIV_CODE VARCHAR, DIVISION_NAME VARCHAR, CIRCLE_NAME VARCHAR, ZONE_NAME VARCHAR, DISCOM VARCHAR, DISTRICT VARCHAR)"
        )
    print(f"[INFO] Division mappings loaded: {format_in(mapped)}")

    def _is_nonempty_csv(fp: str) -> bool:
        try:
            sz = os.path.getsize(fp)
            if sz == 0:
                return False
            if fp.lower().endswith(".gz") and sz <= 1024:
                with gzip.open(fp, "rb") as fh:
                    return len(fh.read(1)) > 0
            return True
        except OSError:
            return True

    nonempty_files = [f for f in files if _is_nonempty_csv(f)]
    skipped_empty = len(files) - len(nonempty_files)
    if skipped_empty:
        print(f"[INFO] Skipped {format_in(skipped_empty)} empty 0-row file(s) from scan.")
    if not nonempty_files:
        print("[ERROR] No non-empty master data files remain in scope.")
        return 1
    files = nonempty_files

    files_sql = "[" + ", ".join(escape_sql_lit(f) for f in files) + "]"
    ask_prompt = args.ask.strip()
    explicit_pivot_flags = {"--ask", "--rows", "--col", "--values", "--filter", "--where"}
    has_explicit_pivot = any(a.split("=", 1)[0] in explicit_pivot_flags for a in sys.argv[1:])
    interactive_nl = False
    ask_limit: Optional[int] = None
    desc_cols = [str(r[0]) for r in con.execute(f"DESCRIBE SELECT * FROM read_csv_auto({files_sql}, all_varchar=true, quote='\"', escape='\"') LIMIT 0").fetchall()]
    avail_cols = list(dict.fromkeys(ALL_DERIVED_COLUMNS + desc_cols))

    if not ask_prompt and not args.no_nl and not has_explicit_pivot:
        interactive_nl = True
        print("\n[NATURAL LANGUAGE PIVOT INPUT] Enter your request in plain English for each section:")
        try:
            nl_rows_in = input("  1. Rows (e.g. DISCOM, SUPPLY_TYPE) [Enter = DISCOM, SUPPLY_TYPE]: ").strip()
            nl_cols_in = input("  2. Columns (optional cross-tab, e.g. CON_STATUS) [Enter = none]: ").strip()
            nl_vals_in = input("  3. Values (e.g. count of consumers, total billed amount) [Enter = count of consumers, total billed amount]: ").strip()
            nl_flts_in = input("  4. Filters (e.g. load kw >= 5 and OPR_FLG is Y and billing cycle is MRI or HV) [Enter = none]: ").strip()
        except EOFError:
            nl_rows_in, nl_cols_in, nl_vals_in, nl_flts_in = "", "", "", ""
        row_fields, col_field, val_specs, nl_filters, ask_limit = parse_structured_nl_cli(
            nl_rows_in, nl_cols_in, nl_vals_in, nl_flts_in, avail_cols
        )
        filters = list(filters) + nl_filters
        ask_prompt = f"Rows={nl_rows_in or 'DISCOM, SUPPLY_TYPE'} | Columns={nl_cols_in or 'none'} | Values={nl_vals_in or 'count of consumers, total billed amount'} | Filters={nl_flts_in or 'none'}"
        print(f"[NL] Rows={row_fields} | Col={col_field} | Values={[v['label'] for v in val_specs]} | Filters={filters}")
    elif ask_prompt:
        row_fields, col_field, val_specs, nl_filters, ask_limit = parse_nl_cli(ask_prompt, avail_cols)
        filters = list(filters) + nl_filters
        print(f"[NL] Prompt: {ask_prompt}")
        print(f"[NL] Rows={row_fields} | Col={col_field} | Values={[v['label'] for v in val_specs]} | Filters={filters}")

    used_fields = {f.upper() for f in row_fields + ([col_field] if col_field else [])}
    used_fields.update(f["field"].upper() for f in filters)
    needs_join = bool(used_fields & ADMIN_JOIN_FIELDS)
    from_sql = f"FROM read_csv_auto({files_sql}, all_varchar=true, quote='\"', escape='\"') d"
    if needs_join:
        from_sql += '\nLEFT JOIN div_map m ON UPPER(TRIM(d."DIV_CODE")) = m."DIV_CODE"'
    where_sql, params = build_where(filters, args.where or None)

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
    raw_df = con.execute(pivot_sql, params).df()
    if ask_limit and not raw_df.empty and val_specs[0]["alias"] in raw_df.columns:
        raw_df = raw_df.sort_values(by=val_specs[0]["alias"], ascending=False).head(ask_limit)
    q_elapsed = time.perf_counter() - t_q
    expected_rows = int(con.execute(f"SELECT COUNT(*) {from_sql}{where_sql}", params).fetchone()[0])
    print(f"[INFO] Pivot query complete in {q_elapsed:.2f}s | Source rows: {format_in(expected_rows)} | Groups: {format_in(len(raw_df))}")

    # Reshape summary early so both Summary CSV and per-group CSV lists stay 100% consistent
    if col_field and not raw_df.empty:
        v0 = val_specs[0]
        pt = pd.pivot_table(raw_df, index=row_fields, columns=col_field, values=v0["alias"], aggfunc="sum", fill_value=0)
        pt.columns = [str(c) for c in pt.columns]
        pt["Grand Total"] = pt.sum(axis=1)
        summary_df = pt.reset_index()
    else:
        summary_df = raw_df.rename(columns={s["alias"]: s["label"] for s in val_specs})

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
    detail_from = f"FROM read_csv_auto({files_sql}, all_varchar=true, quote='\"', escape='\"') d\nLEFT JOIN div_map m ON UPPER(TRIM(d.\"DIV_CODE\")) = m.\"DIV_CODE\""
    derived_sel = ", ".join(f"{field_expr(c)} AS {quote_ident(c)}" for c in ALL_DERIVED_COLUMNS)

    def _export_split_groups(row_links_map: Dict[int, Path]) -> None:
        if summary_df.empty or not row_fields:
            return
        groups_dir = out_dir / f"groups_{stamp}"
        groups_dir.mkdir(parents=True, exist_ok=True)
        cnt_col = next((s["label"] for s in val_specs if s["agg"] == "COUNT" and s["label"] in summary_df.columns), None)
        print(f"[SPLIT CSV] Exporting {format_in(len(summary_df))} group CSV file(s) -> {groups_dir}")
        for row_idx, row_dict in enumerate(summary_df.to_dict(orient="records")):
            grp_filters = list(filters) + [{"field": rf, "op": "=", "value": str(row_dict[rf])} for rf in row_fields]
            grp_where, grp_params = build_where(grp_filters, args.where or None)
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
                sl_where, sl_params = build_where(sl_filters, args.where or None)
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

    con.close()
    print("[DONE] Standalone execution completed successfully.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
