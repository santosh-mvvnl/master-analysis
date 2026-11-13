r"""
DuckDB High-Performance Vectorized Pivot Engine
Dataset: D:\Master Data\102026 (615 Files, 155 Columns, ~46M Records)
Features:
  - Vectorized Multi-threaded SQL querying directly on compressed CSV files
  - Dynamic Row hierarchy, Column cross-tabulation, and customizable Metric aggregations
  - Seamless join with authoritative division hierarchy mapping
  - Excel AutoFilter semantics and custom predicate generator
  - Indian Number Formatting (Rule #8)
  - Styled Microsoft Excel (.xlsx) and CSV export
"""

import os
import re
import glob
import time
import duckdb
import pandas as pd
import numpy as np
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from master_schema import (
    MASTER_COLUMNS_155,
    NUMERIC_COLUMNS,
    ADMIN_COLUMNS,
    load_division_mapping,
    DISCOMS
)

MASTER_DATA_DIR = r"D:\Master Data\102026"
MAPPING_FILE_PATH = r"D:\Division Name Mapping\UPPCL Division Code Mapping.xlsx"

# ----------------- INDIAN NUMBER FORMATTING UTILITY (RULE #8) -----------------
def format_in(val, decimals=0, prefix=""):
    """
    Formats integers and floats using the Indian numbering system:
    1,000, 10,000, 1,00,000, 10,00,000, 1,00,00,000.
    Preserves precision and gracefully handles nulls, negatives, and currency.
    """
    if val is None or pd.isna(val):
        return "-"
    try:
        num = float(val)
    except (ValueError, TypeError):
        return str(val)
    
    is_neg = num < 0
    num = abs(num)
    
    if decimals > 0:
        dec_fmt = f"{num:.{decimals}f}"
        integer_part, decimal_part = dec_fmt.split(".")
        dec_suffix = "." + decimal_part
    else:
        integer_part = str(int(round(num)))
        dec_suffix = ""
        
    if len(integer_part) <= 3:
        res = integer_part
    else:
        last3 = integer_part[-3:]
        remaining = integer_part[:-3]
        groups = []
        while len(remaining) > 2:
            groups.insert(0, remaining[-2:])
            remaining = remaining[:-2]
        if remaining:
            groups.insert(0, remaining)
        res = ",".join(groups) + "," + last3
        
    sign = "-" if is_neg else ""
    return f"{sign}{prefix}{res}{dec_suffix}"

def format_currency_dual(val):
    """Formats large financial figures with Crore suffix and full comma representation."""
    if val is None or pd.isna(val):
        return "-"
    try:
        num = float(val)
    except (ValueError, TypeError):
        return str(val)
    cr = num / 1e7
    return f"₹ {format_in(cr, 2)} Cr"

# ----------------- FILE DISCOVERY & CATALOG -----------------
def scan_master_files(base_dir=MASTER_DATA_DIR):
    """
    Scans base_dir and returns a catalog DataFrame of all 615 files:
    [filepath, discom, div_code, filename, size_mb]
    """
    pattern = os.path.join(base_dir, "*", "*.csv.gz")
    all_files = glob.glob(pattern)
    records = []
    
    for f in all_files:
        fname = os.path.basename(f)
        parent = os.path.basename(os.path.dirname(f)).upper()
        # Extract DIV code from filename e.g. DVVNL_DIV211211_OCT_2026.csv.gz
        m = re.search(r'(DIV\d+)', fname, re.IGNORECASE)
        div_code = m.group(1).upper() if m else ""
        size_mb = os.path.getsize(f) / (1024 * 1024)
        records.append({
            "filepath": f.replace("\\", "/"),
            "discom": parent,
            "div_code": div_code,
            "filename": fname,
            "size_mb": round(size_mb, 2)
        })
        
    df = pd.DataFrame(records)
    return df

# ----------------- DUCKDB CONNECTION & MAPPING REGISTRATION -----------------
def get_duckdb_connection(threads=16, memory_limit="12GB"):
    """Creates a configured in-memory DuckDB connection with max parallel threads."""
    con = duckdb.connect(database=":memory:")
    con.execute(f"SET threads TO {threads};")
    con.execute(f"SET memory_limit = '{memory_limit}';")
    con.execute("SET preserve_insertion_order = false;")
    return con

def register_division_mapping(con, mapping_path=MAPPING_FILE_PATH):
    """Registers authoritative division mapping as a DuckDB table 'div_map'."""
    div_map = load_division_mapping(mapping_path)
    records = []
    for div_code, data in div_map.items():
        records.append({
            "DIV_CODE": div_code,
            "DIVISION_NAME": data.get("DIVISION_NAME", div_code),
            "CIRCLE_NAME": data.get("CIRCLE_NAME", ""),
            "ZONE_NAME": data.get("ZONE_NAME", ""),
            "DISCOM": data.get("DISCOM", ""),
            "DISTRICT": data.get("DISTRICT", "")
        })
    if records:
        df_map = pd.DataFrame(records)
    else:
        df_map = pd.DataFrame(columns=["DIV_CODE", "DIVISION_NAME", "CIRCLE_NAME", "ZONE_NAME", "DISCOM", "DISTRICT"])
    
    con.register("div_map_df", df_map)
    con.execute("""
        CREATE OR REPLACE TABLE div_map AS 
        SELECT 
            DIV_CODE, 
            DIVISION_NAME, 
            CIRCLE_NAME, 
            ZONE_NAME, 
            DISCOM, 
            DISTRICT 
        FROM div_map_df;
    """)

# ----------------- DYNAMIC SQL BUILDER -----------------
def build_pivot_sql(
    file_list,
    row_fields,
    col_field=None,
    value_fields=None,
    filters=None,
    limit=None
):
    """
    Constructs an optimized DuckDB SQL query that aggregates master data directly
    from compressed CSV files. Joins with 'div_map' when administrative fields are referenced.
    """
    if not file_list:
        raise ValueError("No master files in scope to query.")
    if not row_fields:
        raise ValueError("At least one Row field must be selected.")
    if not value_fields:
        raise ValueError("At least one Value metric must be selected.")

    # Determine whether administrative mapping join is needed
    admin_fields = {'DISCOM', 'ZONE_NAME', 'CIRCLE_NAME', 'DIVISION_NAME', 'DISTRICT'}
    all_requested_fields = set(row_fields) | ({col_field} if col_field else set())
    if filters:
        for f in filters:
            all_requested_fields.add(f['field'])
            
    needs_admin_join = bool(all_requested_fields & admin_fields)
    
    # Format file list for DuckDB read_csv_auto
    # If list has many files, format as Python list literal
    escaped_files = [f"'{f}'" for f in file_list]
    files_str = f"[{', '.join(escaped_files)}]"
    
    # Build SELECT and GROUP BY clauses
    select_items = []
    group_by_items = []
    
    # Helper to qualify field names
    def qualify_field(f_name):
        f_upper = f_name.upper()
        if f_upper in {'ZONE_NAME', 'CIRCLE_NAME', 'DIVISION_NAME', 'DISTRICT'}:
            return f"COALESCE(m.{f_upper}, 'Unmapped') AS {f_upper}", f"COALESCE(m.{f_upper}, 'Unmapped')"
        elif f_upper == 'DISCOM':
            # DISCOM derived cleanly from mapping or standard division code prefix
            return "COALESCE(m.DISCOM, CASE WHEN d.DIV_CODE LIKE 'DIV1%' THEN 'PVVNL' WHEN d.DIV_CODE LIKE 'DIV2%' THEN 'DVVNL' WHEN d.DIV_CODE LIKE 'DIV3%' THEN 'MVVNL' WHEN d.DIV_CODE LIKE 'DIV4%' THEN 'PuVVNL' WHEN d.DIV_CODE LIKE 'DIV5%' THEN 'KESCO' ELSE 'OTHER' END) AS DISCOM", "COALESCE(m.DISCOM, CASE WHEN d.DIV_CODE LIKE 'DIV1%' THEN 'PVVNL' WHEN d.DIV_CODE LIKE 'DIV2%' THEN 'DVVNL' WHEN d.DIV_CODE LIKE 'DIV3%' THEN 'MVVNL' WHEN d.DIV_CODE LIKE 'DIV4%' THEN 'PuVVNL' WHEN d.DIV_CODE LIKE 'DIV5%' THEN 'KESCO' ELSE 'OTHER' END)"
        else:
            return f"COALESCE(TRIM(d.{f_name}), 'BLANK') AS {f_name}", f"COALESCE(TRIM(d.{f_name}), 'BLANK')"

    # Row fields
    for r in row_fields:
        s_expr, g_expr = qualify_field(r)
        select_items.append(s_expr)
        group_by_items.append(g_expr)
        
    # Column field (if present)
    if col_field:
        s_expr, g_expr = qualify_field(col_field)
        select_items.append(s_expr)
        group_by_items.append(g_expr)
        
    # Value fields / Aggregations
    for idx, v in enumerate(value_fields):
        field = v['field']
        agg = v['agg'].upper()
        label = v.get('label') or f"{field}_{agg}"
        # Clean label for SQL alias
        alias = re.sub(r'[^a-zA-Z0-9_]', '_', label)
        if not alias:
            alias = f"metric_{idx}"
            
        is_num = field in NUMERIC_COLUMNS
        target_col = f"d.{field}"
        
        if 'COUNT DISTINCT' in agg or 'UNIQUE' in agg:
            agg_expr = f"COUNT(DISTINCT {target_col})"
        elif 'COUNT' in agg:
            agg_expr = f"COUNT(*)"
        elif 'SUM' in agg:
            agg_expr = f"SUM(TRY_CAST({target_col} AS DOUBLE))" if is_num else f"COUNT(*)"
        elif 'AVG' in agg or 'MEAN' in agg:
            agg_expr = f"AVG(TRY_CAST({target_col} AS DOUBLE))" if is_num else f"COUNT(*)"
        elif 'MIN' in agg:
            agg_expr = f"MIN(TRY_CAST({target_col} AS DOUBLE))" if is_num else f"MIN({target_col})"
        elif 'MAX' in agg:
            agg_expr = f"MAX(TRY_CAST({target_col} AS DOUBLE))" if is_num else f"MAX({target_col})"
        else:
            agg_expr = f"SUM(TRY_CAST({target_col} AS DOUBLE))" if is_num else f"COUNT(*)"
            
        select_items.append(f"{agg_expr} AS {alias}")
        
    # Build FROM and JOIN clauses
    from_clause = f"FROM read_csv_auto({files_str}, all_varchar=true) d"
    if needs_admin_join:
        from_clause += "\nLEFT JOIN div_map m ON TRIM(d.DIV_CODE) = m.DIV_CODE"
        
    # Build WHERE clause
    where_clauses = []
    if filters:
        for f in filters:
            f_field = f['field']
            f_op = f['op'].upper()
            f_val = f['value']
            
            # Field reference
            if f_field.upper() in admin_fields:
                col_ref = f"COALESCE(m.{f_field.upper()}, '')"
            elif f_field.upper() == 'DISCOM':
                col_ref = "COALESCE(m.DISCOM, '')"
            else:
                col_ref = f"TRIM(d.{f_field})"
                
            if f_op == '=':
                where_clauses.append(f"{col_ref} = '{f_val}'")
            elif f_op == '!=':
                where_clauses.append(f"{col_ref} != '{f_val}'")
            elif f_op == 'IN':
                if isinstance(f_val, (list, tuple, set)):
                    items = ", ".join(f"'{x}'" for x in f_val)
                    where_clauses.append(f"{col_ref} IN ({items})")
                else:
                    where_clauses.append(f"{col_ref} = '{f_val}'")
            elif f_op == 'NOT IN':
                if isinstance(f_val, (list, tuple, set)):
                    items = ", ".join(f"'{x}'" for x in f_val)
                    where_clauses.append(f"{col_ref} NOT IN ({items})")
            elif f_op == '>=':
                where_clauses.append(f"TRY_CAST({col_ref} AS DOUBLE) >= {float(f_val)}")
            elif f_op == '<=':
                where_clauses.append(f"TRY_CAST({col_ref} AS DOUBLE) <= {float(f_val)}")
            elif f_op == '>':
                where_clauses.append(f"TRY_CAST({col_ref} AS DOUBLE) > {float(f_val)}")
            elif f_op == '<':
                where_clauses.append(f"TRY_CAST({col_ref} AS DOUBLE) < {float(f_val)}")
            elif f_op == 'LIKE':
                where_clauses.append(f"{col_ref} ILIKE '%{f_val}%'")
            elif f_op == 'IS NULL':
                where_clauses.append(f"({col_ref} IS NULL OR {col_ref} = '')")
            elif f_op == 'IS NOT NULL':
                where_clauses.append(f"({col_ref} IS NOT NULL AND {col_ref} != '')")

    where_str = ""
    if where_clauses:
        where_str = "\nWHERE " + " AND ".join(where_clauses)
        
    select_str = ",\n    ".join(select_items)
    group_by_str = ",\n    ".join(group_by_items)
    
    # Ordering: primary metric descending or first row field ascending
    order_by_str = f"ORDER BY 1 ASC"
    if len(row_fields) > 1:
        order_by_str = f"ORDER BY " + ", ".join(str(i+1) for i in range(len(row_fields)))
        
    limit_str = f"\nLIMIT {limit}" if limit else ""
    
    sql = f"""
SELECT 
    {select_str}
{from_clause}{where_str}
GROUP BY 
    {group_by_str}
{order_by_str}{limit_str};
"""
    return sql

# ----------------- QUERY EXECUTION -----------------
def execute_pivot_query(con, sql):
    """Executes SQL in DuckDB, timing the execution and returning a Pandas DataFrame."""
    t0 = time.time()
    df = con.execute(sql).df()
    duration = time.time() - t0
    return df, duration

# ----------------- EXCEL PIVOT TABLE RESHAPING -----------------
def reshape_to_pivot_matrix(
    df,
    row_fields,
    col_field,
    value_fields,
    show_grand_total=True
):
    """
    Transforms the aggregated query result into a complete Excel Pivot Table:
    - If col_field is specified, creates a 2D cross-tabulation matrix with columns.
    - Adds bold Row Grand Total and Column Grand Total.
    - Handles multiple metrics cleanly.
    """
    if df.empty:
        return df, None, None

    metric_aliases = []
    for idx, v in enumerate(value_fields):
        label = v.get('label') or f"{v['field']}_{v['agg']}"
        alias = re.sub(r'[^a-zA-Z0-9_]', '_', label)
        if not alias:
            alias = f"metric_{idx}"
        metric_aliases.append(alias)

    if not col_field:
        # Flat / Tabular summary
        pivot_df = df.copy()
        
        # Calculate Grand Total Row
        if show_grand_total:
            gt_row = {}
            for idx, r in enumerate(row_fields):
                gt_row[r] = "GRAND TOTAL" if idx == 0 else ""
                
            for idx, v in enumerate(value_fields):
                alias = metric_aliases[idx]
                agg = v['agg'].upper()
                if 'COUNT' in agg or 'SUM' in agg:
                    gt_row[alias] = df[alias].sum()
                elif 'AVG' in agg:
                    gt_row[alias] = df[alias].mean()
                elif 'MIN' in agg:
                    gt_row[alias] = df[alias].min()
                elif 'MAX' in agg:
                    gt_row[alias] = df[alias].max()
                else:
                    gt_row[alias] = df[alias].sum()
                    
            gt_df = pd.DataFrame([gt_row])
            return pivot_df, gt_df, metric_aliases
        return pivot_df, None, metric_aliases

    # 2D Cross-Tabulation Matrix
    # Use pd.pivot_table
    try:
        pivot_table = pd.pivot_table(
            df,
            index=row_fields,
            columns=col_field,
            values=metric_aliases,
            aggfunc='sum',
            fill_value=0
        )
    except Exception:
        # Fallback if pivot table fails
        return df, None, metric_aliases

    # Compute Row Grand Total (across columns)
    row_gt = pivot_table.sum(axis=1)
    
    # Compute Column Grand Total (across rows)
    col_gt = pivot_table.sum(axis=0)

    return pivot_table, col_gt, metric_aliases

# ----------------- NATIVE EXCEL WORKBOOK EXPORT (.XLSX) -----------------
def export_pivot_to_excel(
    pivot_df,
    output_path,
    title="UPPCL Master Billing Dynamic Pivot Summary",
    row_fields=None,
    gt_df=None
):
    """
    Writes a professionally styled Microsoft Excel file (.xlsx) with:
    - Dark navy headers with bold white text
    - Proper column widths
    - Formatted numbers (Indian numbering standard)
    - Highlighted Grand Total row
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Pivot Summary"

    # Styling definitions
    font_title = Font(name="Calibri", size=15, bold=True, color="0f172a")
    font_sub = Font(name="Calibri", size=10, italic=True, color="64748b")
    font_header = Font(name="Calibri", size=11, bold=True, color="ffffff")
    fill_header = PatternFill(start_color="0f172a", end_color="0f172a", fill_type="solid")
    font_gt = Font(name="Calibri", size=11, bold=True, color="0369a1")
    fill_gt = PatternFill(start_color="e0f2fe", end_color="e0f2fe", fill_type="solid")
    border_thin = Border(
        left=Side(style='thin', color='cbd5e1'),
        right=Side(style='thin', color='cbd5e1'),
        top=Side(style='thin', color='cbd5e1'),
        bottom=Side(style='thin', color='cbd5e1')
    )
    border_gt = Border(
        top=Side(style='double', color='0284c7'),
        bottom=Side(style='double', color='0284c7'),
        left=Side(style='thin', color='cbd5e1'),
        right=Side(style='thin', color='cbd5e1')
    )
    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")

    # Title Block
    ws.append([title])
    ws.cell(row=1, column=1).font = font_title
    ws.append([f"Generated on {time.strftime('%Y-%m-%d %H:%M:%S')} | Dataset: D:\\Master Data\\102026 | Pure Authentic Portal Data"])
    ws.cell(row=2, column=1).font = font_sub
    ws.append([]) # Blank row

    # Headers
    headers = list(pivot_df.columns)
    ws.append(headers)
    header_row_idx = 4
    for col_idx in range(1, len(headers) + 1):
        c = ws.cell(row=header_row_idx, column=col_idx)
        c.font = font_header
        c.fill = fill_header
        c.alignment = align_center
        c.border = border_thin

    # Body Data
    start_data_row = 5
    for _, row in pivot_df.iterrows():
        row_vals = []
        for col in headers:
            row_vals.append(row[col])
        ws.append(row_vals)
        curr_row = ws.max_row
        for col_idx, val in enumerate(row_vals, 1):
            cell = ws.cell(row=curr_row, column=col_idx)
            cell.border = border_thin
            if isinstance(val, (int, float, np.integer, np.floating)):
                cell.alignment = align_right
                cell.number_format = '#,##,##0' if isinstance(val, (int, np.integer)) else '#,##,##0.00'
            else:
                cell.alignment = align_left

    # Grand Total Row
    if gt_df is not None and not gt_df.empty:
        gt_vals = []
        for col in headers:
            gt_vals.append(gt_df[col].iloc[0] if col in gt_df else "")
        ws.append(gt_vals)
        gt_row_idx = ws.max_row
        for col_idx, val in enumerate(gt_vals, 1):
            cell = ws.cell(row=gt_row_idx, column=col_idx)
            cell.font = font_gt
            cell.fill = fill_gt
            cell.border = border_gt
            if isinstance(val, (int, float, np.integer, np.floating)):
                cell.alignment = align_right
                cell.number_format = '#,##,##0' if isinstance(val, (int, np.integer)) else '#,##,##0.00'
            else:
                cell.alignment = align_left

    # Auto-adjust column widths
    for col in ws.columns:
        max_len = max(len(str(cell.value or '')) for cell in col)
        col_letter = get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = max(max_len + 3, 12)

    # Freeze panes below headers
    ws.freeze_panes = "A5"

    wb.save(output_path)
    return output_path
