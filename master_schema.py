r"""
Master Data Schema Discovery, Taxonomy & Division Hierarchy Loader (Rules #4, #9).

Dynamically discovers actual source columns from the configured master data files
using DuckDB (zero hard-coded column-position assumptions) while providing logical
taxonomy grouping, numeric classification, and config-driven division mapping.
"""

from __future__ import annotations

import logging
import os
from typing import Dict, List, Optional, Sequence, Tuple

import duckdb
import pandas as pd

from config import CONFIG, AppConfig

logger = logging.getLogger(__name__)

# Known fallback list only used when no source files are reachable at import time.
_REFERENCE_MASTER_COLUMNS: List[str] = [
    "ACCT_ID", "DIV_CODE", "SDO_CODE", "TOWN", "KNO", "SCNO", "MOBILE_NO", "LANDLINE_NO",
    "BOOK_NO", "NAME", "FATHER_NAME", "ADDRESS", "SUPPLY_TYPE", "LOAD", "LOAD_UNIT",
    "DOC", "CON_STATUS", "PROJECT_AREA", "CONNECTION_TYPE", "NO_OF_AC", "OPR_FLG",
    "BILL_AFTER_DATE", "INSTALLATION_DATE", "SERVICE_CYCLE_CODE", "BILL_CYC_CD",
    "HEALTHY_CONSUMER", "GOVT_CODE", "VILLAGE_CODE", "VILLAGE_NAME", "HABITAT_CODE",
    "HABITAT_NAME", "DISTRICT", "PAYOFF_BAL", "NETWID", "CT_RATIO", "PT_RATIO",
    "MULTIPLY_FACTOR", "LAT", "LON", "LOOMS_GRTRTHN_60", "LOOMS_LESSTHN_60",
    "SUPPLY_VOLTAGE", "SERIAL_NBR", "METER_BADGE_NO", "MTR_MAKE", "METER_VOLTAGE",
    "MTR_TYPE_CD", "METER_STATUS", "MANUL_BILL_EXCEP", "MTR_CONFIG_TY_CD",
    "MR_SOURCE_CD", "MTR_EXCEP_CD", "MTR_NO_RECORDED", "MTR_MAKE_RECORDED",
    "METER_READ_REMARK", "MTR_RDR_AGENCY", "MR_SOURCE_CD_MTR", "MR_READ",
    "OPENING_READING_KWH", "OPENING_READING_KVAH", "OPENING_READING_DATE",
    "CLOSING_READING_KWH", "CLOSING_READING_KVAH", "CLOSING_READING_DATE",
    "CLOSE_READING", "CONSUMPTION_KWH", "CONSUMPTION_KVAH", "CONSUMPTION_CURR_MNTH",
    "CONSUMPTION_PREV_MNTH", "CONSUMPTION_PREV_TO_PREV_MNTH", "LAST_OK_READING",
    "LAST_OK_STATUS", "MET_FAULTY_CNT", "SBM_BILL_DATE", "SBM_MACHINE_ID",
    "LAST_BILL_DATE", "MDI", "BILL_BASIS", "BILL_TYP", "INF_BILL",
    "TEMP_DISCON_DATE", "ARREAR", "LPSC", "EC", "FC", "REBATES", "MIN_CHARGES",
    "FUEL_SURCHARGE", "DEMAND_AMT", "LTMETERING_CHARGES", "CAP_CHARGES",
    "REG_SURCHARGE", "REG_SURCHARGE_2", "ELECTRICITY_DUTY", "TARIFF_ADJUSTMENTS",
    "PROV_ADJUSTMENTS", "CURRENT_CYCLE_LPSC", "CURRENT_ASSESSMENT", "ENERGY_AMT",
    "NON_ENERGY_AMT", "BILLED_AMOUNT", "DUE_DATE_REBATE", "CROSS_SUBS", "PTW_SUBS",
    "TARIFF_SUBS", "POWERLOOM_SUBS", "WMCR_SUBS", "WMCR_UI", "PAY_AMT", "PAY_DATE",
    "TOTAL_PAY_AMT", "PAYMENT_MODE", "TOTAL_OUTSTANDING", "INOP_AMT", "SUBSTATION",
    "FEEDER", "DT", "POLE_NO", "SS_NAME", "SS_GIS_CODE", "FEEDER_NAME",
    "FEEDER_GIS_CODE", "DT_NAME", "DT_GIS_ID", "AMISPCD_CODE", "CMPRESYS_CODE",
    "DT_GIS_CODE", "KW_CONSUMPTION", "KW_OP_RDG", "KW_CL_READING",
    "KVAH_CONSUMPTION", "KVAH_OP_RDG", "KVAH_CL_READING", "KVE_CONSUMPTION",
    "KVE_OP_RDG", "KVE_CL_READING", "KWH_CONSUMPTION", "KWH_OP_RDG",
    "KWH_CL_READING", "KWHE_CONSUMPTION", "KWHE_OP_RDG", "KWHE_CL_READING",
    "KVHX_CONSUMPTION", "KVHX_OP_RDG", "KVHX_CL_READING", "KWHX_CONSUMPTION",
    "KWHX_OP_RDG", "KWHX_CL_READING", "SAUBHAGYA_FLAG", "CA_EX_SUBS",
    "BILL_CRE_DTTM", "POWER_FACTOR", "PTW_SCHEME_REGD", "SM_MTR_INSTALL_DT", "ADVANCE",
]

DISCOMS: List[str] = ["DVVNL", "KESCO", "MVVNL", "PuVVNL", "PVVNL"]

# Hierarchy fields derived from authoritative division mapping
DERIVED_ADMIN_COLUMNS: List[str] = ["DISCOM", "ZONE_NAME", "CIRCLE_NAME", "DIVISION_NAME"]
# Derived electrical load conversion columns matching UPPCL / MRI Analysis rules
DERIVED_LOAD_COLUMNS: List[str] = ["LOAD_KW"]
# Derived outstanding/arrear aging bucket column (config-driven thresholds)
DERIVED_BUCKET_COLUMNS: List[str] = ["ARREAR_BUCKET"]
ALL_DERIVED_COLUMNS: List[str] = DERIVED_ADMIN_COLUMNS + DERIVED_LOAD_COLUMNS + DERIVED_BUCKET_COLUMNS
ADMIN_COLUMNS: List[str] = ["DISCOM", "ZONE_NAME", "CIRCLE_NAME", "DIV_CODE", "DIVISION_NAME", "DISTRICT"]

# Explicit set of numeric columns safe to cast to DOUBLE for SUM/AVG/MIN/MAX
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
    "KW_OP_RDG", "KW_CL_READING", "KVAH_OP_RDG", "KVAH_CL_READING",
    "KVE_OP_RDG", "KVE_CL_READING", "KWH_OP_RDG", "KWH_CL_READING",
    "KWHE_OP_RDG", "KWHE_CL_READING", "KVHX_OP_RDG", "KVHX_CL_READING",
    "KWHX_OP_RDG", "KWHX_CL_READING",
}

COLUMN_TAXONOMY: Dict[str, List[str]] = {
    "Administrative & Hierarchy": [
        "DISCOM", "ZONE_NAME", "CIRCLE_NAME", "DIV_CODE", "DIVISION_NAME", "SDO_CODE",
        "TOWN", "DISTRICT", "PROJECT_AREA", "VILLAGE_CODE", "VILLAGE_NAME",
        "HABITAT_CODE", "HABITAT_NAME", "GOVT_CODE", "BOOK_NO",
    ],
    "Consumer Identity & Demographics": [
        "ACCT_ID", "KNO", "SCNO", "NAME", "FATHER_NAME", "ADDRESS",
        "MOBILE_NO", "LANDLINE_NO", "NETWID",
    ],
    "Connection, Load & Tariff Profile": [
        "SUPPLY_TYPE", "LOAD", "LOAD_UNIT", "LOAD_KW", "CON_STATUS", "OPR_FLG",
        "CONNECTION_TYPE", "NO_OF_AC", "HEALTHY_CONSUMER", "SAUBHAGYA_FLAG",
        "PTW_SCHEME_REGD", "SUPPLY_VOLTAGE", "DOC", "TEMP_DISCON_DATE",
    ],
    "Billing Cycles, Dates & Flags": [
        "BILL_CYC_CD", "SERVICE_CYCLE_CODE", "BILL_AFTER_DATE", "INSTALLATION_DATE",
        "LAST_BILL_DATE", "SBM_BILL_DATE", "SBM_MACHINE_ID", "BILL_BASIS",
        "BILL_TYP", "INF_BILL", "BILL_CRE_DTTM", "SM_MTR_INSTALL_DT",
    ],
    "Meter Details & Quality": [
        "SERIAL_NBR", "METER_BADGE_NO", "MTR_MAKE", "METER_VOLTAGE", "MTR_TYPE_CD",
        "METER_STATUS", "MANUL_BILL_EXCEP", "MTR_CONFIG_TY_CD", "MR_SOURCE_CD",
        "MTR_EXCEP_CD", "MTR_NO_RECORDED", "MTR_MAKE_RECORDED", "METER_READ_REMARK",
        "MTR_RDR_AGENCY", "MR_SOURCE_CD_MTR", "MR_READ", "POWER_FACTOR",
        "MET_FAULTY_CNT", "CT_RATIO", "PT_RATIO", "MULTIPLY_FACTOR",
    ],
    "Meter Readings & Consumption": [
        "OPENING_READING_KWH", "OPENING_READING_KVAH", "OPENING_READING_DATE",
        "CLOSING_READING_KWH", "CLOSING_READING_KVAH", "CLOSING_READING_DATE",
        "CLOSE_READING", "CONSUMPTION_KWH", "CONSUMPTION_KVAH", "CONSUMPTION_CURR_MNTH",
        "CONSUMPTION_PREV_MNTH", "CONSUMPTION_PREV_TO_PREV_MNTH", "LAST_OK_READING",
        "LAST_OK_STATUS", "MDI", "KW_CONSUMPTION", "KVAH_CONSUMPTION", "KWH_CONSUMPTION",
        "KW_OP_RDG", "KW_CL_READING", "KVAH_OP_RDG", "KVAH_CL_READING",
        "KVE_CONSUMPTION", "KVE_OP_RDG", "KVE_CL_READING",
        "KWHE_CONSUMPTION", "KWHE_OP_RDG", "KWHE_CL_READING",
        "KVHX_CONSUMPTION", "KVHX_OP_RDG", "KVHX_CL_READING",
        "KWHX_CONSUMPTION", "KWHX_OP_RDG", "KWHX_CL_READING",
    ],
    "Billing Assessment & Arrears": [
        "BILLED_AMOUNT", "CURRENT_ASSESSMENT", "ARREAR", "TOTAL_OUTSTANDING", "ARREAR_BUCKET", "LPSC",
        "EC", "FC", "ENERGY_AMT", "NON_ENERGY_AMT", "DEMAND_AMT", "MIN_CHARGES",
        "FUEL_SURCHARGE", "LTMETERING_CHARGES", "CAP_CHARGES", "REG_SURCHARGE",
        "REG_SURCHARGE_2", "ELECTRICITY_DUTY", "TARIFF_ADJUSTMENTS", "PROV_ADJUSTMENTS",
        "CURRENT_CYCLE_LPSC", "CA_EX_SUBS", "INOP_AMT", "PAYOFF_BAL",
    ],
    "Realization, Payments & Subsidies": [
        "PAY_AMT", "PAY_DATE", "TOTAL_PAY_AMT", "PAYMENT_MODE", "ADVANCE",
        "REBATES", "DUE_DATE_REBATE", "CROSS_SUBS", "PTW_SUBS", "TARIFF_SUBS",
        "POWERLOOM_SUBS", "WMCR_SUBS", "WMCR_UI",
    ],
    "Grid, Feeder & Substation Infrastructure": [
        "SUBSTATION", "SS_NAME", "SS_GIS_CODE", "FEEDER", "FEEDER_NAME",
        "FEEDER_GIS_CODE", "DT", "DT_NAME", "DT_GIS_ID", "DT_GIS_CODE",
        "POLE_NO", "AMISPCD_CODE", "CMPRESYS_CODE", "LAT", "LON",
        "LOOMS_GRTRTHN_60", "LOOMS_LESSTHN_60",
    ],
}

AGGREGATION_FUNCTIONS: List[str] = [
    "SUM",
    "COUNT (Records)",
    "COUNT DISTINCT (Unique Values)",
    "AVERAGE (Mean)",
    "MIN",
    "MAX",
]

AGG_PREFIX_MAP: Dict[str, str] = {
    "SUM": "Sum of",
    "COUNT (Records)": "Count of",
    "COUNT DISTINCT (Unique Values)": "Distinct Count of",
    "AVERAGE (Mean)": "Avg of",
    "MIN": "Min of",
    "MAX": "Max of",
}

PIVOT_PRESETS: Dict[str, Dict[str, object]] = {
    "1. DISCOM & Division Hierarchy Summary": {
        "description": "Statewide breakdown by DISCOM, Zone, Circle, and Division with Consumer Count, Load, Billed, Paid, and Outstanding.",
        "rows": ["DISCOM", "ZONE_NAME", "CIRCLE_NAME", "DIVISION_NAME"],
        "column": None,
        "values": [
            {"field": "ACCT_ID", "agg": "COUNT (Records)"},
            {"field": "LOAD", "agg": "SUM"},
            {"field": "BILLED_AMOUNT", "agg": "SUM"},
            {"field": "TOTAL_PAY_AMT", "agg": "SUM"},
            {"field": "TOTAL_OUTSTANDING", "agg": "SUM"},
        ],
    },
    "2. Tariff (Supply Type) vs Load Unit Matrix": {
        "description": "Cross-tabulation of Tariff Supply Types against Load Units (KW, KVA, BHP).",
        "rows": ["SUPPLY_TYPE"],
        "column": "LOAD_UNIT",
        "values": [
            {"field": "ACCT_ID", "agg": "COUNT (Records)"},
            {"field": "BILLED_AMOUNT", "agg": "SUM"},
        ],
    },
    "3. Metering Quality & Billing Cycle Audit": {
        "description": "Cross-tabulation of Billing Cycles against Meter Status.",
        "rows": ["BILL_CYC_CD"],
        "column": "METER_STATUS",
        "values": [
            {"field": "ACCT_ID", "agg": "COUNT (Records)"},
            {"field": "CONSUMPTION_KWH", "agg": "SUM"},
        ],
    },
    "4. Connection Status vs Operational Flag": {
        "description": "Audit of Consumer Connections by Operational Status (OPR_FLG) and Connection Status.",
        "rows": ["CON_STATUS"],
        "column": "OPR_FLG",
        "values": [
            {"field": "ACCT_ID", "agg": "COUNT (Records)"},
            {"field": "TOTAL_OUTSTANDING", "agg": "SUM"},
        ],
    },
    "5. DISCOM & Supply Type by Billing Cycle": {
        "description": "Summarizes Consumer Count, Current Assessment, and Paid Realization across billing cycles.",
        "rows": ["DISCOM", "SUPPLY_TYPE"],
        "column": "BILL_CYC_CD",
        "values": [
            {"field": "ACCT_ID", "agg": "COUNT (Records)"},
            {"field": "CURRENT_ASSESSMENT", "agg": "SUM"},
            {"field": "TOTAL_PAY_AMT", "agg": "SUM"},
        ],
    },
}

MASTER_COLUMNS_155: List[str] = list(_REFERENCE_MASTER_COLUMNS)
ALL_SELECTABLE_FIELDS: List[str] = (
    list(DERIVED_ADMIN_COLUMNS)
    + [c for c in MASTER_COLUMNS_155 if c not in DERIVED_ADMIN_COLUMNS]
)


def make_value_label(field: str, agg: str) -> str:
    """Returns standardized Excel-style display label for a value metric."""
    prefix = AGG_PREFIX_MAP.get(agg)
    if not prefix:
        agg_u = agg.upper()
        if "DISTINCT" in agg_u or "UNIQUE" in agg_u:
            prefix = "Distinct Count of"
        elif "COUNT" in agg_u:
            prefix = "Count of"
        elif "AVG" in agg_u or "MEAN" in agg_u:
            prefix = "Avg of"
        elif "MIN" in agg_u:
            prefix = "Min of"
        elif "MAX" in agg_u:
            prefix = "Max of"
        elif "SUM" in agg_u:
            prefix = "Sum of"
        else:
            prefix = "Val of"
    return f"{prefix} {field}"


def discover_master_columns(
    file_path: str,
    con: Optional[duckdb.DuckDBPyConnection] = None,
) -> Tuple[List[str], bool]:
    """
    Discovers authentic column names directly from a source CSV/CSV.GZ file via DuckDB.
    Returns (columns, discovered_from_source). Falls back to reference list only if
    the file cannot be inspected (and logs a warning).
    """
    if not file_path or not os.path.exists(file_path):
        logger.warning("Source file missing for schema discovery: %s", file_path)
        return list(_REFERENCE_MASTER_COLUMNS), False

    owns_con = con is None
    if owns_con:
        con = duckdb.connect(database=":memory:")
    try:
        fp_norm = file_path.replace("\\", "/")
        if fp_norm.lower().endswith(".parquet"):
            desc = con.execute("DESCRIBE SELECT * FROM read_parquet(?) LIMIT 0", [fp_norm]).fetchall()
        else:
            desc = con.execute(
                "DESCRIBE SELECT * FROM read_csv_auto(?, all_varchar=true, quote='\"', escape='\"') LIMIT 0",
                [fp_norm],
            ).fetchall()
        cols = [str(row[0]).strip() for row in desc if row and row[0]]
        if cols:
            return cols, True
    except Exception as exc:
        logger.warning("Schema discovery failed for %s: %s", file_path, exc)
    finally:
        if owns_con:
            con.close()

    return list(_REFERENCE_MASTER_COLUMNS), False


def build_selectable_fields(source_columns: Sequence[str]) -> List[str]:
    """Builds ordered selectable field list: derived hierarchy + derived load + all unique source columns."""
    seen = set()
    ordered: List[str] = []
    for col in list(ALL_DERIVED_COLUMNS) + list(source_columns):
        if col and col not in seen:
            seen.add(col)
            ordered.append(col)
    return ordered


def build_taxonomy(selectable_fields: Sequence[str]) -> Dict[str, List[str]]:
    """Filters taxonomy to active selectable columns and appends newly discovered columns."""
    field_set = set(selectable_fields)
    categorized = set()
    active_tax: Dict[str, List[str]] = {}
    for group_name, cols in COLUMN_TAXONOMY.items():
        present = [c for c in cols if c in field_set]
        if present:
            active_tax[group_name] = present
            categorized.update(present)
    uncategorized = [c for c in selectable_fields if c not in categorized]
    if uncategorized:
        active_tax["Additional Discovered Columns"] = uncategorized
    return active_tax


def normalize_discom(value: object, missing_label: str = CONFIG.missing_value_label) -> str:
    """Normalizes DISCOM naming variants (e.g. PUVNL -> PuVVNL) without inventing data."""
    if value is None or pd.isna(value):
        return missing_label
    s = str(value).strip()
    if not s:
        return missing_label
    if s.upper() in {"PUVNL", "PUVVNL"}:
        return "PuVVNL"
    return s.upper()


def _clean_text(series: pd.Series, missing_label: str) -> pd.Series:
    return (
        series.astype(str)
        .str.strip()
        .replace({"": missing_label, "nan": missing_label, "None": missing_label, "NaN": missing_label})
    )


def load_division_mapping(
    mapping_path: Optional[str] = None,
    config: AppConfig = CONFIG,
) -> Dict[str, Dict[str, str]]:
    """
    Loads authoritative division hierarchy mapping from configured Excel sheets.
    Vectorized (no iterrows), uses `config.missing_value_label` ('-') for absent fields.
    """
    path = mapping_path or config.mapping_file_path
    missing = config.missing_value_label
    div_map: Dict[str, Dict[str, str]] = {}

    if not path or not os.path.exists(path):
        logger.warning("Division mapping file not found: %s", path)
        return div_map

    for sheet_cfg in config.mapping_sheets:
        sheet_name = str(sheet_cfg["sheet_name"])
        code_col = str(sheet_cfg["code_col"])
        division_col = str(sheet_cfg["division_col"])
        circle_col = str(sheet_cfg["circle_col"])
        zone_col = str(sheet_cfg["zone_col"])
        discom_col = str(sheet_cfg["discom_col"])
        district_col = sheet_cfg.get("district_col")

        try:
            df = pd.read_excel(path, sheet_name=sheet_name)
        except Exception as exc:
            logger.warning("Could not load mapping sheet '%s' from %s: %s", sheet_name, path, exc)
            continue

        if code_col not in df.columns:
            logger.warning("Column '%s' missing in mapping sheet '%s'", code_col, sheet_name)
            continue

        codes = _clean_text(df[code_col], "").str.upper()
        div_names = _clean_text(df[division_col], missing) if division_col in df.columns else pd.Series(missing, index=df.index)
        circles = _clean_text(df[circle_col], missing) if circle_col in df.columns else pd.Series(missing, index=df.index)
        zones = _clean_text(df[zone_col], missing) if zone_col in df.columns else pd.Series(missing, index=df.index)
        discoms = (
            df[discom_col].map(lambda v: normalize_discom(v, missing))
            if discom_col in df.columns
            else pd.Series(missing, index=df.index)
        )
        districts = (
            _clean_text(df[str(district_col)], missing)
            if district_col and str(district_col) in df.columns
            else pd.Series(missing, index=df.index)
        )

        valid_mask = codes != ""
        for code, d_name, circle, zone, discom, dist in zip(
            codes[valid_mask].tolist(),
            div_names[valid_mask].tolist(),
            circles[valid_mask].tolist(),
            zones[valid_mask].tolist(),
            discoms[valid_mask].tolist(),
            districts[valid_mask].tolist(),
        ):
            if code not in div_map:
                div_map[code] = {
                    "DIVISION_NAME": d_name,
                    "CIRCLE_NAME": circle,
                    "ZONE_NAME": zone,
                    "DISCOM": discom,
                    "DISTRICT": dist,
                }

    return div_map
