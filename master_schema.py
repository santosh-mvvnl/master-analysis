r"""
Master Data Schema & Taxonomy Definition
Dataset: D:\Master Data\102026 (615 Files, 155 Columns, Uttar Pradesh DISCOMs)
"""

import os
import sys
import pandas as pd

# The 155 authentic columns from UPPCL Master Billing Register
MASTER_COLUMNS_155 = [
    'ACCT_ID', 'DIV_CODE', 'SDO_CODE', 'TOWN', 'KNO', 'SCNO', 'MOBILE_NO', 'LANDLINE_NO',
    'BOOK_NO', 'NAME', 'FATHER_NAME', 'ADDRESS', 'SUPPLY_TYPE', 'LOAD', 'LOAD_UNIT',
    'DOC', 'CON_STATUS', 'PROJECT_AREA', 'CONNECTION_TYPE', 'NO_OF_AC', 'OPR_FLG',
    'BILL_AFTER_DATE', 'INSTALLATION_DATE', 'SERVICE_CYCLE_CODE', 'BILL_CYC_CD',
    'HEALTHY_CONSUMER', 'GOVT_CODE', 'VILLAGE_CODE', 'VILLAGE_NAME', 'HABITAT_CODE',
    'HABITAT_NAME', 'DISTRICT', 'PAYOFF_BAL', 'NETWID', 'CT_RATIO', 'PT_RATIO',
    'MULTIPLY_FACTOR', 'LAT', 'LON', 'LOOMS_GRTRTHN_60', 'LOOMS_LESSTHN_60',
    'SUPPLY_VOLTAGE', 'SERIAL_NBR', 'METER_BADGE_NO', 'MTR_MAKE', 'METER_VOLTAGE',
    'MTR_TYPE_CD', 'METER_STATUS', 'MANUL_BILL_EXCEP', 'MTR_CONFIG_TY_CD',
    'MR_SOURCE_CD', 'MTR_EXCEP_CD', 'MTR_NO_RECORDED', 'MTR_MAKE_RECORDED',
    'METER_READ_REMARK', 'MTR_RDR_AGENCY', 'MR_SOURCE_CD_MTR', 'MR_READ',
    'OPENING_READING_KWH', 'OPENING_READING_KVAH', 'OPENING_READING_DATE',
    'CLOSING_READING_KWH', 'CLOSING_READING_KVAH', 'CLOSING_READING_DATE',
    'CLOSE_READING', 'CONSUMPTION_KWH', 'CONSUMPTION_KVAH', 'CONSUMPTION_CURR_MNTH',
    'CONSUMPTION_PREV_MNTH', 'CONSUMPTION_PREV_TO_PREV_MNTH', 'LAST_OK_READING',
    'LAST_OK_STATUS', 'MET_FAULTY_CNT', 'SBM_BILL_DATE', 'SBM_MACHINE_ID',
    'LAST_BILL_DATE', 'MDI', 'BILL_BASIS', 'BILL_TYP', 'INF_BILL',
    'TEMP_DISCON_DATE', 'ARREAR', 'LPSC', 'EC', 'FC', 'REBATES', 'MIN_CHARGES',
    'FUEL_SURCHARGE', 'DEMAND_AMT', 'LTMETERING_CHARGES', 'CAP_CHARGES',
    'REG_SURCHARGE', 'REG_SURCHARGE_2', 'ELECTRICITY_DUTY', 'TARIFF_ADJUSTMENTS',
    'PROV_ADJUSTMENTS', 'CURRENT_CYCLE_LPSC', 'CURRENT_ASSESSMENT', 'ENERGY_AMT',
    'NON_ENERGY_AMT', 'BILLED_AMOUNT', 'DUE_DATE_REBATE', 'CROSS_SUBS', 'PTW_SUBS',
    'TARIFF_SUBS', 'POWERLOOM_SUBS', 'WMCR_SUBS', 'WMCR_UI', 'PAY_AMT', 'PAY_DATE',
    'TOTAL_PAY_AMT', 'PAYMENT_MODE', 'TOTAL_OUTSTANDING', 'INOP_AMT', 'SUBSTATION',
    'FEEDER', 'DT', 'POLE_NO', 'SS_NAME', 'SS_GIS_CODE', 'FEEDER_NAME',
    'FEEDER_GIS_CODE', 'DT_NAME', 'DT_GIS_ID', 'AMISPCD_CODE', 'CMPRESYS_CODE',
    'DT_GIS_CODE', 'KW_CONSUMPTION', 'KW_OP_RDG', 'KW_CL_READING',
    'KVAH_CONSUMPTION', 'KVAH_OP_RDG', 'KVAH_CL_READING', 'KVE_CONSUMPTION',
    'KVE_OP_RDG', 'KVE_CL_READING', 'KWH_CONSUMPTION', 'KWH_OP_RDG',
    'KWH_CL_READING', 'KWHE_CONSUMPTION', 'KWHE_OP_RDG', 'KWHE_CL_READING',
    'KVHX_CONSUMPTION', 'KVHX_OP_RDG', 'KVHX_CL_READING', 'KWHX_CONSUMPTION',
    'KWHX_OP_RDG', 'KWHX_CL_READING', 'SAUBHAGYA_FLAG', 'CA_EX_SUBS',
    'BILL_CRE_DTTM', 'POWER_FACTOR', 'PTW_SCHEME_REGD', 'SM_MTR_INSTALL_DT', 'ADVANCE'
]

# DISCOMs present in UPPCL Master Data
DISCOMS = ['DVVNL', 'KESCO', 'MVVNL', 'PuVVNL', 'PVVNL']

# Administrative Hierarchy Columns derived from Division Mapping
ADMIN_COLUMNS = ['DISCOM', 'ZONE_NAME', 'CIRCLE_NAME', 'DIV_CODE', 'DIVISION_NAME', 'DISTRICT']

# All available dimensions for user selection (Administrative + 155 Master columns)
ALL_SELECTABLE_FIELDS = ['DISCOM', 'ZONE_NAME', 'CIRCLE_NAME', 'DIVISION_NAME'] + [c for c in MASTER_COLUMNS_155 if c != 'DISTRICT'] + ['DISTRICT']

# Categorized taxonomy for grouping in UI Field Chooser
COLUMN_TAXONOMY = {
    "🏛️ Administrative & Hierarchy": [
        'DISCOM', 'ZONE_NAME', 'CIRCLE_NAME', 'DIV_CODE', 'DIVISION_NAME', 'SDO_CODE',
        'TOWN', 'DISTRICT', 'PROJECT_AREA', 'VILLAGE_CODE', 'VILLAGE_NAME',
        'HABITAT_CODE', 'HABITAT_NAME', 'GOVT_CODE', 'BOOK_NO'
    ],
    "👤 Consumer Identity & Demographics": [
        'ACCT_ID', 'KNO', 'SCNO', 'NAME', 'FATHER_NAME', 'ADDRESS',
        'MOBILE_NO', 'LANDLINE_NO', 'NETWID'
    ],
    "⚡ Connection, Load & Tariff Profile": [
        'SUPPLY_TYPE', 'LOAD', 'LOAD_UNIT', 'CON_STATUS', 'OPR_FLG',
        'CONNECTION_TYPE', 'NO_OF_AC', 'HEALTHY_CONSUMER', 'SAUBHAGYA_FLAG',
        'PTW_SCHEME_REGD', 'SUPPLY_VOLTAGE', 'DOC', 'TEMP_DISCON_DATE'
    ],
    "📅 Billing Cycles, Dates & Flags": [
        'BILL_CYC_CD', 'SERVICE_CYCLE_CODE', 'BILL_AFTER_DATE', 'INSTALLATION_DATE',
        'LAST_BILL_DATE', 'SBM_BILL_DATE', 'SBM_MACHINE_ID', 'BILL_BASIS',
        'BILL_TYP', 'INF_BILL', 'BILL_CRE_DTTM', 'SM_MTR_INSTALL_DT'
    ],
    "📟 Meter Details & Quality": [
        'SERIAL_NBR', 'METER_BADGE_NO', 'MTR_MAKE', 'METER_VOLTAGE', 'MTR_TYPE_CD',
        'METER_STATUS', 'MANUL_BILL_EXCEP', 'MTR_CONFIG_TY_CD', 'MR_SOURCE_CD',
        'MTR_EXCEP_CD', 'MTR_NO_RECORDED', 'MTR_MAKE_RECORDED', 'METER_READ_REMARK',
        'MTR_RDR_AGENCY', 'MR_SOURCE_CD_MTR', 'MR_READ', 'POWER_FACTOR',
        'MET_FAULTY_CNT', 'CT_RATIO', 'PT_RATIO', 'MULTIPLY_FACTOR'
    ],
    "📊 Meter Readings & Consumption": [
        'OPENING_READING_KWH', 'OPENING_READING_KVAH', 'OPENING_READING_DATE',
        'CLOSING_READING_KWH', 'CLOSING_READING_KVAH', 'CLOSING_READING_DATE',
        'CLOSE_READING', 'CONSUMPTION_KWH', 'CONSUMPTION_KVAH', 'CONSUMPTION_CURR_MNTH',
        'CONSUMPTION_PREV_MNTH', 'CONSUMPTION_PREV_TO_PREV_MNTH', 'LAST_OK_READING',
        'LAST_OK_STATUS', 'MDI', 'KW_CONSUMPTION', 'KVAH_CONSUMPTION', 'KWH_CONSUMPTION',
        'KW_OP_RDG', 'KW_CL_READING', 'KVAH_OP_RDG', 'KVAH_CL_READING',
        'KVE_CONSUMPTION', 'KWHE_CONSUMPTION', 'KVHX_CONSUMPTION', 'KWHX_CONSUMPTION'
    ],
    "💰 Billing Assessment & Arrears": [
        'BILLED_AMOUNT', 'CURRENT_ASSESSMENT', 'ARREAR', 'TOTAL_OUTSTANDING', 'LPSC',
        'EC', 'FC', 'ENERGY_AMT', 'NON_ENERGY_AMT', 'DEMAND_AMT', 'MIN_CHARGES',
        'FUEL_SURCHARGE', 'LTMETERING_CHARGES', 'CAP_CHARGES', 'REG_SURCHARGE',
        'REG_SURCHARGE_2', 'ELECTRICITY_DUTY', 'TARIFF_ADJUSTMENTS', 'PROV_ADJUSTMENTS',
        'CURRENT_CYCLE_LPSC', 'CA_EX_SUBS', 'INOP_AMT', 'PAYOFF_BAL'
    ],
    "💳 Realization, Payments & Subsidies": [
        'PAY_AMT', 'PAY_DATE', 'TOTAL_PAY_AMT', 'PAYMENT_MODE', 'ADVANCE',
        'REBATES', 'DUE_DATE_REBATE', 'CROSS_SUBS', 'PTW_SUBS', 'TARIFF_SUBS',
        'POWERLOOM_SUBS', 'WMCR_SUBS', 'WMCR_UI'
    ],
    "🔌 Grid, Feeder & Substation Infrastructure": [
        'SUBSTATION', 'SS_NAME', 'SS_GIS_CODE', 'FEEDER', 'FEEDER_NAME',
        'FEEDER_GIS_CODE', 'DT', 'DT_NAME', 'DT_GIS_ID', 'DT_GIS_CODE',
        'POLE_NO', 'AMISPCD_CODE', 'CMPRESYS_CODE', 'LAT', 'LON',
        'LOOMS_GRTRTHN_60', 'LOOMS_LESSTHN_60'
    ]
}

# Explicit set of aggregable numeric columns that can be cast to DOUBLE for SUM/AVG/MIN/MAX
NUMERIC_COLUMNS = {
    'LOAD', 'NO_OF_AC', 'PAYOFF_BAL', 'MULTIPLY_FACTOR', 'LOOMS_GRTRTHN_60', 'LOOMS_LESSTHN_60',
    'OPENING_READING_KWH', 'OPENING_READING_KVAH', 'CLOSING_READING_KWH', 'CLOSING_READING_KVAH',
    'CLOSE_READING', 'CONSUMPTION_KWH', 'CONSUMPTION_KVAH', 'CONSUMPTION_CURR_MNTH',
    'CONSUMPTION_PREV_MNTH', 'CONSUMPTION_PREV_TO_PREV_MNTH', 'LAST_OK_READING', 'MET_FAULTY_CNT',
    'MDI', 'ARREAR', 'LPSC', 'EC', 'FC', 'REBATES', 'MIN_CHARGES', 'FUEL_SURCHARGE',
    'DEMAND_AMT', 'LTMETERING_CHARGES', 'CAP_CHARGES', 'REG_SURCHARGE', 'REG_SURCHARGE_2',
    'ELECTRICITY_DUTY', 'TARIFF_ADJUSTMENTS', 'PROV_ADJUSTMENTS', 'CURRENT_CYCLE_LPSC',
    'CURRENT_ASSESSMENT', 'ENERGY_AMT', 'NON_ENERGY_AMT', 'BILLED_AMOUNT', 'DUE_DATE_REBATE',
    'CROSS_SUBS', 'PTW_SUBS', 'TARIFF_SUBS', 'POWERLOOM_SUBS', 'WMCR_SUBS', 'WMCR_UI',
    'PAY_AMT', 'TOTAL_PAY_AMT', 'TOTAL_OUTSTANDING', 'INOP_AMT', 'ADVANCE', 'CA_EX_SUBS',
    'KW_CONSUMPTION', 'KVAH_CONSUMPTION', 'KWH_CONSUMPTION', 'KVE_CONSUMPTION', 'KWHE_CONSUMPTION',
    'KVHX_CONSUMPTION', 'KWHX_CONSUMPTION', 'POWER_FACTOR'
}

# Standard aggregation functions available in Excel Pivot Tables
AGGREGATION_FUNCTIONS = [
    'SUM',
    'COUNT (Records)',
    'COUNT DISTINCT (Unique Values)',
    'AVERAGE (Mean)',
    'MIN',
    'MAX'
]

# Quick-start Pivot Presets for Instant Analysis
PIVOT_PRESETS = {
    "🏛️ 1. DISCOM & Division Hierarchy Summary": {
        "description": "Statewide breakdown by DISCOM, Zone, Circle, and Division with Consumer Count, Billed Amount, Paid Realization, and Outstanding Dues.",
        "rows": ['DISCOM', 'ZONE_NAME', 'CIRCLE_NAME', 'DIVISION_NAME'],
        "column": None,
        "values": [
            {'field': 'ACCT_ID', 'agg': 'COUNT (Records)', 'label': 'Total Consumers'},
            {'field': 'LOAD', 'agg': 'SUM', 'label': 'Total Load (kW)'},
            {'field': 'BILLED_AMOUNT', 'agg': 'SUM', 'label': 'Billed Amount (₹)'},
            {'field': 'TOTAL_PAY_AMT', 'agg': 'SUM', 'label': 'Realized Paid (₹)'},
            {'field': 'TOTAL_OUTSTANDING', 'agg': 'SUM', 'label': 'Total Outstanding (₹)'}
        ]
    },
    "⚡ 2. Tariff (Supply Type) vs Load Unit Matrix": {
        "description": "Cross-tabulation of Tariff Supply Types against Load Units (KW, KVA, BHP) showing Consumer counts and Billed Amounts.",
        "rows": ['SUPPLY_TYPE'],
        "column": 'LOAD_UNIT',
        "values": [
            {'field': 'ACCT_ID', 'agg': 'COUNT (Records)', 'label': 'Consumer Count'},
            {'field': 'BILLED_AMOUNT', 'agg': 'SUM', 'label': 'Billed Amount (₹)'}
        ]
    },
    "📟 3. Metering Quality & Billing Cycle Audit": {
        "description": "Cross-tabulation of Billing Cycles (MRI, HV, MD01, SBM) against Meter Status (Normal, Defective, IDF, ADF).",
        "rows": ['BILL_CYC_CD'],
        "column": 'METER_STATUS',
        "values": [
            {'field': 'ACCT_ID', 'agg': 'COUNT (Records)', 'label': 'Meter Count'},
            {'field': 'CONSUMPTION_KWH', 'agg': 'SUM', 'label': 'Total Consumption (kWh)'}
        ]
    },
    "🔌 4. Connection Status vs Operational Flag": {
        "description": "Audit of Consumer Connections by Operational Status (OPR_FLG) and Connection Status (In Service, Temporary Disconnection, Permanent Disconnection).",
        "rows": ['CON_STATUS'],
        "column": 'OPR_FLG',
        "values": [
            {'field': 'ACCT_ID', 'agg': 'COUNT (Records)', 'label': 'Account Count'},
            {'field': 'TOTAL_OUTSTANDING', 'agg': 'SUM', 'label': 'Outstanding Arrears (₹)'}
        ]
    },
    "🏭 5. High-Load (>=5 kW) MRI & HV Realization": {
        "description": "Focuses on high-load MRI & HV consumers, summarizing Paid Realization and Current Assessment.",
        "rows": ['DISCOM', 'SUPPLY_TYPE'],
        "column": 'BILL_CYC_CD',
        "values": [
            {'field': 'ACCT_ID', 'agg': 'COUNT (Records)', 'label': 'Consumer Count'},
            {'field': 'CURRENT_ASSESSMENT', 'agg': 'SUM', 'label': 'Current Assmt (₹)'},
            {'field': 'TOTAL_PAY_AMT', 'agg': 'SUM', 'label': 'Paid Realization (₹)'}
        ]
    }
}

def load_division_mapping(mapping_path: str = r"D:\Division Name Mapping\UPPCL Division Code Mapping.xlsx"):
    """
    Loads authoritative division hierarchy mapping:
    Div_Code -> {Division Name, Circle Name, Zone Name, DISCOM, District}
    """
    div_map = {}
    if not os.path.exists(mapping_path):
        return div_map
    
    try:
        # 1. Sheet 'Major Divisions'
        df1 = pd.read_excel(mapping_path, sheet_name="Major Divisions")
        for _, row in df1.iterrows():
            code = str(row.get("Div_Code", "")).strip().upper()
            if code:
                div_map[code] = {
                    "DIVISION_NAME": str(row.get("Division Name", "")).strip(),
                    "CIRCLE_NAME": str(row.get("Circle Name", "")).strip(),
                    "ZONE_NAME": str(row.get("Zone Name", "")).strip(),
                    "DISCOM": str(row.get("DISCOM", "")).strip().upper(),
                    "DISTRICT": str(row.get("District", "")).strip()
                }
    except Exception as e:
        print(f"[Warning] Error loading Major Divisions: {e}", file=sys.stderr)

    try:
        # 2. Sheet 'All Div as per Billed Oct-25'
        df2 = pd.read_excel(mapping_path, sheet_name="All Div as per Billed Oct-25")
        for _, row in df2.iterrows():
            code = str(row.get("DIV_CODE", "")).strip().upper()
            if code and code not in div_map:
                div_map[code] = {
                    "DIVISION_NAME": str(row.get("DIV_NAME", "")).strip() or code,
                    "CIRCLE_NAME": str(row.get("CIRCLE_NAME", "")).strip(),
                    "ZONE_NAME": str(row.get("ZONE_NAME", "")).strip(),
                    "DISCOM": str(row.get("DISCOM", "")).strip().upper(),
                    "DISTRICT": "Others"
                }
    except Exception as e:
        print(f"[Warning] Error loading All Div as per Billed Oct-25: {e}", file=sys.stderr)

    return div_map
