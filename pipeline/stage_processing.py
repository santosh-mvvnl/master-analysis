r"""
Stage 2 — Data Processing & Zero-Copy DuckDB Preparation (`ProcessingResult`).

Design:
  - Uses dynamic host sizing & disk spilling via `get_duckdb_connection()` (Rule #14.12).
  - Creates zero-copy consolidated `master_data` view + logical DISCOM views
    (avoids bloating disk/RAM by duplicating tens of millions of raw rows).
  - Stages any `.xlsx` source inputs into temporary Parquet without touching originals.
  - Preserves all raw rows (never silently drops duplicate `ACCT_ID`s) and validates
    exact source-to-view row-count parity (Rule #6).
"""

from __future__ import annotations

from pathlib import Path
from typing import Dict, List, Sequence, Tuple

import duckdb
import pandas as pd

from analytics_extras import run_data_quality_audit
from config import CONFIG, AppConfig
from config_modules.business_rules import BUSINESS_RULES, BillingBusinessRules
from duckdb_pivot_engine import (
    _field_expr,
    escape_sql_literal,
    filter_nonempty_files,
    get_active_duckdb_settings,
    get_duckdb_connection,
    quote_ident,
    register_division_mapping,
    register_master_data_view,
    verify_count_parity,
)
from models.result_models import ProcessingResult, SourceInventory
from models.task_models import StageStatus


def _stage_xlsx_files_if_any(
    file_list: Sequence[str],
    staging_dir: Path,
) -> List[str]:
    """Converts `.xlsx` source files to temp Parquet without altering originals."""
    resolved: List[str] = []
    for idx, fp in enumerate(file_list):
        if fp.lower().endswith(".xlsx"):
            staging_dir.mkdir(parents=True, exist_ok=True)
            out_pq = staging_dir / f"staged_{idx}_{Path(fp).stem}.parquet"
            df = pd.read_excel(fp, dtype=str)
            df.to_parquet(out_pq, index=False)
            resolved.append(str(out_pq))
        else:
            resolved.append(fp)
    return resolved


def open_processed_duckdb_session(
    inventory: SourceInventory,
    staging_dir: Path,
    config: AppConfig = CONFIG,
) -> Tuple[duckdb.DuckDBPyConnection, List[str], List[str], int, List[str], int]:
    """
    Opens a dynamically sized DuckDB connection with `div_map`, `master_data` view,
    and logical `v_discom_<name>` views ready for Stage 3 & Stage 4 queries.
    """
    con = get_duckdb_connection(db_path=":memory:", config=config)
    mapped_rows = 0
    if inventory.mapping_path:
        mapped_rows = register_division_mapping(con, inventory.mapping_path, config=config)
    else:
        con.execute(
            "CREATE OR REPLACE TABLE div_map "
            "(DIV_CODE VARCHAR, DIVISION_NAME VARCHAR, CIRCLE_NAME VARCHAR, "
            "ZONE_NAME VARCHAR, DISCOM VARCHAR, DISTRICT VARCHAR)"
        )

    staged_curr = _stage_xlsx_files_if_any(inventory.valid_files, staging_dir / "curr")
    active_files, skipped_empty = filter_nonempty_files(staged_curr)
    if not active_files:
        return con, [], [], mapped_rows, [], skipped_empty

    register_master_data_view(con, active_files, has_mapping=bool(inventory.mapping_path))
    avail_cols = [str(r[0]) for r in con.execute("DESCRIBE SELECT * FROM master_data LIMIT 0").fetchall()]

    # Create logical zero-copy views per observed DISCOM
    if "DISCOM" in avail_cols:
        discom_rows = con.execute(
            'SELECT DISTINCT "DISCOM" FROM master_data WHERE NULLIF(TRIM("DISCOM"), \'\') IS NOT NULL ORDER BY 1'
        ).fetchall()
        for (d_val,) in discom_rows:
            d_str = str(d_val).strip()
            if not d_str or d_str == config.missing_value_label:
                continue
            safe_view = "v_discom_" + "".join(ch if ch.isalnum() else "_" for ch in d_str.lower())
            con.execute(
                f'CREATE OR REPLACE VIEW {quote_ident(safe_view)} AS '
                f'SELECT * FROM master_data WHERE "DISCOM" = {escape_sql_literal(d_str)}'
            )

    staged_prev = _stage_xlsx_files_if_any(inventory.prev_valid_files, staging_dir / "prev") if inventory.prev_valid_files else []
    prev_active, _ = filter_nonempty_files(staged_prev) if staged_prev else ([], 0)
    return con, active_files, prev_active, mapped_rows, avail_cols, skipped_empty


def run_stage_processing(
    inventory: SourceInventory,
    staging_dir: Path,
    config: AppConfig = CONFIG,
    rules: BillingBusinessRules = BUSINESS_RULES,
) -> ProcessingResult:
    """Executes Stage 2 validation, DuckDB view setup, DQ audit, and source-to-view parity."""
    res = ProcessingResult(
        db_path=":memory:",
        consolidated_view="master_data",
    )
    con: duckdb.DuckDBPyConnection | None = None
    try:
        con, active_files, prev_active, mapped_rows, avail_cols, skipped_empty = open_processed_duckdb_session(
            inventory, staging_dir=staging_dir, config=config
        )
        res.duckdb_settings = get_active_duckdb_settings(con)
        res.mapping_rows_loaded = mapped_rows
        res.active_files = active_files
        res.prev_active_files = prev_active
        res.available_columns = avail_cols
        res.skipped_empty_files = skipped_empty + len(inventory.empty_files)

        if not active_files:
            res.status = StageStatus.FAILED
            res.errors.append("No non-empty source files remain for DuckDB processing.")
            return res

        # Validate mandatory and recommended columns against discovered schema
        upper_set = {c.upper() for c in avail_cols}
        res.missing_mandatory_columns = [c for c in rules.mandatory_columns if c.upper() not in upper_set]
        res.missing_recommended_columns = [c for c in rules.recommended_columns if c.upper() not in upper_set]
        if res.missing_mandatory_columns:
            res.warnings.append(
                f"Mandatory column(s) absent from source schema: {', '.join(res.missing_mandatory_columns)}"
            )
        if res.missing_recommended_columns:
            res.warnings.append(
                f"Recommended column(s) absent from source schema: {', '.join(res.missing_recommended_columns)}"
            )

        # Register logical DISCOM view map in result
        d_rows = con.execute(
            'SELECT DISTINCT "DISCOM" FROM master_data WHERE NULLIF(TRIM("DISCOM"), \'\') IS NOT NULL ORDER BY 1'
        ).fetchall()
        for (dv,) in d_rows:
            ds = str(dv).strip()
            if ds and ds != config.missing_value_label:
                res.discom_views[ds] = "v_discom_" + "".join(ch if ch.isalnum() else "_" for ch in ds.lower())

        # Direct raw source row count vs consolidated view row count (Rule #6 parity)
        view_cnt = int(con.execute("SELECT COUNT(*) FROM master_data").fetchone()[0])
        res.view_row_count = view_cnt

        # Run authentic data-quality audit (empty, nulls, duplicate ACCT_ID, unmapped DIV_CODE)
        dq = run_data_quality_audit(
            con=con,
            file_list=active_files,
            has_mapping=bool(inventory.mapping_path),
            config=config,
        )
        res.source_row_count = int(dq["total_rows"])
        res.distinct_acct_id = int(dq["distinct_acct_id"])
        res.duplicate_acct_count = int(dq["duplicate_acct_count"])
        res.unmapped_div_count = int(dq["unmapped_div_count"])
        res.column_null_records = dq["column_null_df"].to_dict(orient="records") if not dq["column_null_df"].empty else []
        res.unmapped_div_records = dq["unmapped_div_df"].to_dict(orient="records") if not dq["unmapped_div_df"].empty else []
        res.load_unit_records = dq["load_unit_df"].to_dict(orient="records") if not dq["load_unit_df"].empty else []

        # Sample duplicate ACCT_IDs for exception reporting (never silently delete duplicates!)
        acct_col = rules.account_id_column
        if acct_col.upper() in upper_set and res.duplicate_acct_count > 0:
            res.warnings.append(
                f"Detected {res.duplicate_acct_count:,} duplicate {acct_col} record(s). "
                "Preserved in source view and flagged for review (never silently deleted)."
            )
            dup_df = con.execute(
                f"""
                SELECT TRIM(CAST({quote_ident(acct_col)} AS VARCHAR)) AS "ACCT_ID",
                       COUNT(*) AS "Occurrences"
                FROM master_data
                WHERE NULLIF(TRIM(CAST({quote_ident(acct_col)} AS VARCHAR)), '') IS NOT NULL
                GROUP BY 1
                HAVING COUNT(*) > 1
                ORDER BY 2 DESC
                LIMIT 100
                """
            ).df()
            res.duplicate_sample_records = dup_df.to_dict(orient="records")

        if res.unmapped_div_count > 0:
            res.warnings.append(f"{res.unmapped_div_count} DIV_CODE value(s) missing from Division Mapping workbook.")

        parity_ok, parity_msg = verify_count_parity(res.source_row_count, res.view_row_count, label="Source vs master_data View")
        res.parity_ok = parity_ok
        res.parity_message = parity_msg
        if not parity_ok:
            res.warnings.append(parity_msg)

        res.validation_results = {
            "source_row_count": res.source_row_count,
            "view_row_count": res.view_row_count,
            "parity_ok": res.parity_ok,
            "distinct_acct_id": res.distinct_acct_id,
            "duplicate_acct_count": res.duplicate_acct_count,
            "unmapped_div_count": res.unmapped_div_count,
            "missing_mandatory_count": len(res.missing_mandatory_columns),
            "discoms_detected": sorted(res.discom_views.keys()),
        }
        res.status = StageStatus.COMPLETED
        return res
    except Exception as exc:
        res.status = StageStatus.FAILED
        res.errors.append(f"Stage 2 DuckDB processing failed: {exc}")
        return res
    finally:
        if con is not None:
            con.close()
