r"""
Multi-Sheet Excel Report Generator (Rules #4, #8, #13.9).

Builds professional UPPCL Billing Performance workbooks with:
  - Title banner, reporting month/year, generation timestamp, definitions
  - Frozen header panes, AutoFilter enabled, Indian number formatting
  - Percentage formatting, bold Grand Total rows, XML sanitization
"""

from __future__ import annotations

import json
import time
from pathlib import Path
from typing import Any, Dict, List, Mapping, Optional, Sequence

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from duckdb_pivot_engine import sanitize_excel_value

_HEADER_FILL = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
_SUBHEADER_FILL = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
_TOTAL_FILL = PatternFill(start_color="DBEAFE", end_color="DBEAFE", fill_type="solid")
_TITLE_FILL = PatternFill(start_color="1D4ED8", end_color="1D4ED8", fill_type="solid")
_WHITE_BOLD = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
_TITLE_FONT = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
_BOLD_FONT = Font(name="Calibri", size=10, bold=True, color="0F172A")
_BODY_FONT = Font(name="Calibri", size=10, color="0F172A")
_THIN_BORDER = Border(
    left=Side(style="thin", color="CBD5E1"),
    right=Side(style="thin", color="CBD5E1"),
    top=Side(style="thin", color="CBD5E1"),
    bottom=Side(style="thin", color="CBD5E1"),
)

_COUNT_HINTS = ("consumer", "count", "rows", "files", "unmapped", "duplicate", "billed", "unbilled", "eligible", "zero", "negative", "abnormal", "null")
_PCT_HINTS = ("%", "pct", "percent", "efficiency", "share")


def _number_format_for_col(col_name: str, val: Any) -> Optional[str]:
    if not isinstance(val, (int, float)) or isinstance(val, bool):
        return None
    low = col_name.lower()
    if any(h in low for h in _PCT_HINTS):
        return "0.00"
    if isinstance(val, int) or (any(h in low for h in _COUNT_HINTS) and "avg" not in low and "units" not in low and "amt" not in low and "amount" not in low and "assessment" not in low and "outstanding" not in low):
        return "#,##,##0"
    return "#,##,##0.00"


def _write_table_sheet(
    wb: openpyxl.Workbook,
    sheet_name: str,
    title: str,
    subtitle: str,
    records: Sequence[Mapping[str, Any]],
    empty_message: str = "Not Available on Portal / No qualifying records in active scope.",
    add_total_row: bool = False,
) -> None:
    safe_name = sheet_name[:31]
    ws = wb.create_sheet(title=safe_name)

    cols: List[str] = list(records[0].keys()) if records else ["Status"]
    n_cols = max(1, len(cols))

    # Title banner
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n_cols)
    t_cell = ws.cell(row=1, column=1, value=sanitize_excel_value(title))
    t_cell.font = _TITLE_FONT
    t_cell.fill = _TITLE_FILL
    t_cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 24

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=n_cols)
    s_cell = ws.cell(row=2, column=1, value=sanitize_excel_value(subtitle))
    s_cell.font = _BOLD_FONT
    s_cell.fill = _SUBHEADER_FILL
    s_cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[2].height = 18

    header_row = 4
    for ci, col_name in enumerate(cols, start=1):
        c = ws.cell(row=header_row, column=ci, value=sanitize_excel_value(col_name))
        c.font = _WHITE_BOLD
        c.fill = _HEADER_FILL
        c.border = _THIN_BORDER
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[header_row].height = 24

    col_widths: Dict[int, int] = {ci: max(12, min(42, len(str(c)) + 4)) for ci, c in enumerate(cols, start=1)}

    if not records:
        msg_cell = ws.cell(row=header_row + 1, column=1, value=sanitize_excel_value(empty_message))
        msg_cell.font = _BODY_FONT
        msg_cell.border = _THIN_BORDER
        col_widths[1] = max(col_widths[1], 56)
    else:
        for ri, rec in enumerate(records, start=header_row + 1):
            for ci, col_name in enumerate(cols, start=1):
                raw_val = rec.get(col_name, "-")
                if raw_val is None or raw_val == "":
                    raw_val = "-"
                val = sanitize_excel_value(raw_val)
                cell = ws.cell(row=ri, column=ci, value=val)
                cell.font = _BODY_FONT
                cell.border = _THIN_BORDER
                nf = _number_format_for_col(col_name, val)
                if nf:
                    cell.number_format = nf
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center")
                col_widths[ci] = max(col_widths[ci], min(44, len(str(val)) + 3))

        last_data_row = header_row + len(records)
        if add_total_row and len(records) > 1:
            tot_row = last_data_row + 1
            for ci, col_name in enumerate(cols, start=1):
                cell = ws.cell(row=tot_row, column=ci)
                cell.font = _BOLD_FONT
                cell.fill = _TOTAL_FILL
                cell.border = _THIN_BORDER
                low = col_name.lower()
                if ci == 1:
                    cell.value = "GRAND TOTAL"
                    cell.alignment = Alignment(horizontal="left", vertical="center")
                elif any(h in low for h in _PCT_HINTS) or "avg" in low or "mean" in low:
                    cell.value = "-"
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    numeric_vals = [
                        r.get(col_name)
                        for r in records
                        if isinstance(r.get(col_name), (int, float)) and not isinstance(r.get(col_name), bool)
                    ]
                    if numeric_vals and len(numeric_vals) == sum(
                        1 for r in records if r.get(col_name) not in (None, "", "-")
                    ):
                        s_val = sum(numeric_vals)
                        cell.value = int(round(s_val)) if all(isinstance(v, int) for v in numeric_vals) else round(float(s_val), 2)
                        nf = _number_format_for_col(col_name, cell.value)
                        if nf:
                            cell.number_format = nf
                        cell.alignment = Alignment(horizontal="right", vertical="center")
                    else:
                        cell.value = "-"
                        cell.alignment = Alignment(horizontal="center", vertical="center")

        ws.auto_filter.ref = f"A{header_row}:{get_column_letter(n_cols)}{last_data_row}"

    ws.freeze_panes = f"A{header_row + 1}"
    for ci, width in col_widths.items():
        ws.column_dimensions[get_column_letter(ci)].width = width


def build_consolidated_billing_workbook(
    output_path: Path,
    period_label: str,
    executive_kpis: Dict[str, Any],
    observations: Sequence[str],
    definitions: Dict[str, Any],
    discom_summary: Sequence[Mapping[str, Any]],
    division_summary: Sequence[Mapping[str, Any]],
    supply_type_summary: Sequence[Mapping[str, Any]],
    consumer_stats: Sequence[Mapping[str, Any]],
    energy_stats: Sequence[Mapping[str, Any]],
    revenue_stats: Sequence[Mapping[str, Any]],
    dq_records: Sequence[Mapping[str, Any]],
    audit_meta: Dict[str, Any],
    mom_records: Sequence[Mapping[str, Any]] = (),
    declining_divisions: Sequence[Mapping[str, Any]] = (),
) -> List[str]:
    """Creates the multi-sheet Consolidated UPPCL Billing Performance Excel workbook."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    gen_ts = time.strftime("%Y-%m-%d %H:%M:%S")
    subtitle = f"Reporting Period: {period_label or '-'} | Generated: {gen_ts} | Source: Authentic UPPCL Master Data"

    # 1. Executive Summary
    exec_rows: List[Dict[str, Any]] = [
        {"Metric": k, "Value": v} for k, v in executive_kpis.items()
    ]
    for idx, obs in enumerate(observations, start=1):
        exec_rows.append({"Metric": f"Observation {idx}", "Value": obs})
    for k, v in definitions.items():
        exec_rows.append({"Metric": f"Definition: {k}", "Value": str(v)})
    _write_table_sheet(
        wb,
        "Executive Summary",
        f"UPPCL Billing Performance Report — {period_label or 'Active Period'}",
        subtitle,
        exec_rows,
        add_total_row=False,
    )

    # 2. DISCOM-wise Summary
    _write_table_sheet(
        wb, "DISCOM-wise Summary", "DISCOM-wise Billing Performance Summary", subtitle, discom_summary, add_total_row=True
    )
    # 3. Division-wise Summary
    _write_table_sheet(
        wb, "Division-wise Summary", "Division-wise Billing Performance Summary", subtitle, division_summary, add_total_row=True
    )
    # 4. Supply Type Analysis
    _write_table_sheet(
        wb, "Supply Type Analysis", "Supply Type (LMV / HV) Tariff Analysis", subtitle, supply_type_summary, add_total_row=True
    )
    # 5. Consumer Statistics
    _write_table_sheet(
        wb, "Consumer Statistics", "Consumer Eligibility & Billing Statistics", subtitle, consumer_stats, add_total_row=True
    )
    # 6. Energy Statistics
    _write_table_sheet(
        wb, "Energy Statistics", "Energy Consumption & Abnormal Units Analysis", subtitle, energy_stats, add_total_row=True
    )
    # 7. Revenue and Assessment
    _write_table_sheet(
        wb, "Revenue and Assessment", "Assessment, Collection & Outstanding Summary", subtitle, revenue_stats, add_total_row=True
    )
    # 8. Data Quality and Exceptions
    _write_table_sheet(
        wb, "Data Quality and Exceptions", "Data Quality, Missing Mapping & Exception Audit", subtitle, dq_records, add_total_row=False
    )
    # 9. MoM Comparison (when previous month data is provided)
    if mom_records:
        _write_table_sheet(
            wb, "MoM Comparison", "Month-over-Month Comparative Billing Performance", subtitle, mom_records, add_total_row=False
        )
    if declining_divisions:
        _write_table_sheet(
            wb, "Declining Divisions", "Divisions with Declining Billing Percentage (MoM)", subtitle, declining_divisions, add_total_row=False
        )
    # Final Sheet: Export Audit
    audit_rows = [
        {"Audit Field": k, "Value": json.dumps(v, default=str) if isinstance(v, (dict, list)) else str(v)}
        for k, v in audit_meta.items()
    ]
    _write_table_sheet(
        wb, "Export Audit", "Traceability & Export Audit Log", subtitle, audit_rows, add_total_row=False
    )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return list(wb.sheetnames)


def build_discom_report_workbook(
    output_path: Path,
    discom_name: str,
    period_label: str,
    discom_summary_row: Sequence[Mapping[str, Any]],
    division_rows: Sequence[Mapping[str, Any]],
    audit_meta: Dict[str, Any],
) -> None:
    """Creates an individual DISCOM-wise billing performance Excel report."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    gen_ts = time.strftime("%Y-%m-%d %H:%M:%S")
    subtitle = f"DISCOM: {discom_name} | Period: {period_label or '-'} | Generated: {gen_ts}"

    _write_table_sheet(wb, "Summary", f"{discom_name} — Billing Performance Summary", subtitle, discom_summary_row, add_total_row=False)
    _write_table_sheet(wb, "Divisions", f"{discom_name} — Division-wise Breakdown", subtitle, division_rows, add_total_row=True)
    audit_rows = [
        {"Audit Field": k, "Value": json.dumps(v, default=str) if isinstance(v, (dict, list)) else str(v)}
        for k, v in audit_meta.items()
    ]
    _write_table_sheet(wb, "Export Audit", f"{discom_name} — Audit Metadata", subtitle, audit_rows, add_total_row=False)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


def build_division_detail_workbook(
    output_path: Path,
    period_label: str,
    division_rows: Sequence[Mapping[str, Any]],
    audit_meta: Dict[str, Any],
) -> None:
    """Creates a dedicated Division-wise detailed billing performance Excel workbook."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    gen_ts = time.strftime("%Y-%m-%d %H:%M:%S")
    subtitle = f"Period: {period_label or '-'} | Generated: {gen_ts}"
    _write_table_sheet(wb, "Division-wise Report", "UPPCL Division-wise Billing Performance Detail", subtitle, division_rows, add_total_row=True)
    audit_rows = [
        {"Audit Field": k, "Value": json.dumps(v, default=str) if isinstance(v, (dict, list)) else str(v)}
        for k, v in audit_meta.items()
    ]
    _write_table_sheet(wb, "Export Audit", "Division Report Audit Metadata", subtitle, audit_rows, add_total_row=False)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
