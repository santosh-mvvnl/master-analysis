r"""
Stage 4 — Report Generation (`ReportResult`).

Generates:
  - Consolidated UPPCL Billing Performance Excel workbook (9–11 sheets)
  - Individual DISCOM-wise Excel reports
  - Division-wise detailed Excel report
  - Data Quality & Exceptions CSV / metadata sidecar (`.meta.json`)
  - Opaque-token 1:1 parity hyperlink registration via `download_server.py`
"""

from __future__ import annotations

import time
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from typing import Any, Dict, List

import pandas as pd

from analytics_extras import write_export_audit_json
from config import CONFIG, AppConfig
from download_server import register_download_link
from models.result_models import AnalyticsResult, ProcessingResult, ReportResult, SourceInventory
from models.task_models import StageStatus
from reporting.excel_templates import (
    build_consolidated_billing_workbook,
    build_discom_report_workbook,
    build_division_detail_workbook,
)


def _safe_slug(val: str) -> str:
    return "".join(ch if ch.isalnum() or ch in ("_", "-") else "_" for ch in str(val or "UNKNOWN")).strip("_") or "UNKNOWN"


def run_stage_reporting(
    task_id: str,
    inventory: SourceInventory,
    processing: ProcessingResult,
    analytics: AnalyticsResult,
    output_dir: Path,
    config: AppConfig = CONFIG,
) -> ReportResult:
    """Executes Stage 4 report generation with full `.meta.json` audit trail."""
    res = ReportResult(
        output_dir=str(output_dir),
        generated_at=time.strftime("%Y-%m-%d %H:%M:%S"),
    )
    try:
        task_out = Path(output_dir) / task_id
        task_out.mkdir(parents=True, exist_ok=True)
        res.output_dir = str(task_out)
        period_slug = _safe_slug(inventory.period_token or inventory.billing_period_label or "report")

        # Assemble unified Data Quality & Exception rows for Excel sheet & CSV export
        dq_rows: List[Dict[str, Any]] = []
        for fp in inventory.empty_files:
            dq_rows.append({"Category": "Empty File Skipped", "Item": fp, "Detail": "0 bytes / empty CSV.GZ"})
        for fp in inventory.corrupted_files:
            dq_rows.append({"Category": "Corrupted/Unreadable File", "Item": fp, "Detail": "Failed schema read"})
        for fp in inventory.duplicate_files:
            dq_rows.append({"Category": "Duplicate Source File", "Item": fp, "Detail": "Matching content fingerprint"})
        for col in processing.missing_mandatory_columns:
            dq_rows.append({"Category": "Missing Mandatory Column", "Item": col, "Detail": "Absent from discovered schema"})
        for rec in processing.unmapped_div_records:
            dq_rows.append({"Category": "Unmapped DIV_CODE", "Item": rec.get("DIV_CODE", "-"), "Detail": f"{rec.get('Consumer Count', 0)} consumer(s)"})
        for rec in processing.duplicate_sample_records:
            dq_rows.append({"Category": "Duplicate ACCT_ID", "Item": rec.get("ACCT_ID", "-"), "Detail": f"{rec.get('Occurrences', 0)} occurrences"})
        for rec in processing.column_null_records:
            dq_rows.append({"Category": "Column Null %", "Item": rec.get("Column", "-"), "Detail": f"{rec.get('Blank / Null Count', 0)} blank ({rec.get('Blank %', 0)}%)"})

        audit_meta: Dict[str, Any] = {
            "task_id": task_id,
            "billing_period_label": inventory.billing_period_label,
            "period_token": inventory.period_token,
            "source_dir": inventory.source_dir,
            "prev_source_dir": inventory.prev_source_dir or "None",
            "mapping_path": inventory.mapping_path or "Skipped",
            "parquet_mode": inventory.parquet_mode,
            "source_files_count": len(inventory.valid_files),
            "source_row_count": processing.source_row_count,
            "view_row_count": processing.view_row_count,
            "parity_message": processing.parity_message,
            "duplicate_acct_count": processing.duplicate_acct_count,
            "missing_discoms": inventory.missing_discoms,
            "generated_at": res.generated_at,
            "calculation_definitions": analytics.definitions,
            "sql_audit_log": analytics.sql_audit_log,
        }

        # 1. Consolidated UPPCL Billing Performance Report
        cons_path = task_out / f"UPPCL_Billing_Performance_{period_slug}.xlsx"
        res.sheets_included = build_consolidated_billing_workbook(
            output_path=cons_path,
            period_label=inventory.billing_period_label,
            executive_kpis=analytics.executive_kpis,
            observations=analytics.observations,
            definitions=analytics.definitions,
            discom_summary=analytics.discom_summary_records,
            division_summary=analytics.division_summary_records,
            supply_type_summary=analytics.supply_type_records,
            consumer_stats=analytics.consumer_stats_records,
            energy_stats=analytics.energy_stats_records,
            revenue_stats=analytics.revenue_stats_records,
            dq_records=dq_rows,
            audit_meta=audit_meta,
            mom_records=analytics.mom_comparison_records,
            declining_divisions=analytics.declining_divisions_records,
        )
        res.consolidated_report_path = str(cons_path)

        # 2. Division-wise Detailed Excel Workbook
        div_path = task_out / f"UPPCL_Division_Detail_{period_slug}.xlsx"
        build_division_detail_workbook(
            output_path=div_path,
            period_label=inventory.billing_period_label,
            division_rows=analytics.division_summary_records,
            audit_meta=audit_meta,
        )
        res.division_report_path = str(div_path)

        # 3. Data Quality & Exceptions CSV
        dq_path = task_out / f"UPPCL_Data_Quality_Exceptions_{period_slug}.csv"
        pd.DataFrame(dq_rows if dq_rows else [{"Category": "Status", "Item": "OK", "Detail": "No data-quality exceptions recorded."}]).to_csv(dq_path, index=False)
        res.data_quality_report_path = str(dq_path)
        res.exception_report_path = str(dq_path)

        # 4. Individual DISCOM-wise Excel reports (parallelized safely across independent files)
        discom_dir = task_out / "discom_reports"
        discom_dir.mkdir(parents=True, exist_ok=True)

        def _write_one_discom(d_rec: Dict[str, Any]) -> tuple[str, str]:
            d_name = str(d_rec.get("DISCOM", "-")).strip()
            out_fp = discom_dir / f"{_safe_slug(d_name)}_Billing_Report_{period_slug}.xlsx"
            div_rows = [r for r in analytics.division_summary_records if str(r.get("DISCOM", "")).strip() == d_name]
            build_discom_report_workbook(
                output_path=out_fp,
                discom_name=d_name,
                period_label=inventory.billing_period_label,
                discom_summary_row=[d_rec],
                division_rows=div_rows,
                audit_meta={**audit_meta, "discom": d_name},
            )
            return d_name, str(out_fp)

        valid_d_recs = [r for r in analytics.discom_summary_records if str(r.get("DISCOM", "")).strip() not in ("", config.missing_value_label)]
        if valid_d_recs:
            with ThreadPoolExecutor(max_workers=min(5, len(valid_d_recs))) as pool:
                for d_name, fp_str in pool.map(_write_one_discom, valid_d_recs):
                    res.discom_report_paths[d_name] = fp_str

        # 5. Companion .meta.json audit sidecar
        meta_path = write_export_audit_json(cons_path, audit_meta)
        res.meta_json_path = str(meta_path)

        # 6. Register Rule #6 1:1 parity drill-down CSV download links (best-effort; never fatal offline)
        try:
            res.download_links["ALL_CONSUMERS_CSV"] = register_download_link(
                file_list=processing.active_files,
                filters=[],
                mapping_path=inventory.mapping_path,
                requested_format="csv",
                filename_stem=f"UPPCL_All_Consumers_{period_slug}",
                expected_count=processing.view_row_count,
            )
            for d_rec in valid_d_recs:
                d_name = str(d_rec.get("DISCOM", "")).strip()
                res.download_links[f"DISCOM_{d_name}_CSV"] = register_download_link(
                    file_list=processing.active_files,
                    filters=[{"field": "DISCOM", "op": "=", "value": d_name}],
                    mapping_path=inventory.mapping_path,
                    requested_format="csv",
                    filename_stem=f"{_safe_slug(d_name)}_Consumers_{period_slug}",
                    expected_count=int(d_rec.get("Total Rows", 0)),
                )
        except Exception as exc:
            res.warnings.append(f"On-demand hyperlink registration skipped: {exc}")

        res.validation_results = {
            "consolidated_exists": cons_path.is_file() and cons_path.stat().st_size > 0,
            "discom_reports_generated": len(res.discom_report_paths),
            "sheets_count": len(res.sheets_included),
            "dq_rows_count": len(dq_rows),
        }
        res.status = StageStatus.COMPLETED
        return res
    except Exception as exc:
        res.status = StageStatus.FAILED
        res.errors.append(f"Stage 4 Reporting failed: {exc}")
        return res
