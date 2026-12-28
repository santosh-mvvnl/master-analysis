r"""Pydantic v2 structured output contracts exchanged across all 5 modular stages."""

from __future__ import annotations

from typing import Any, Dict, List, Optional

from pydantic import BaseModel, Field

from models.task_models import StageStatus


class SourceFileEntry(BaseModel):
    filepath: str
    filename: str
    extension: str
    size_bytes: int = 0
    size_mb: float = 0.0
    mtime: float = 0.0
    discom_hint: str = "-"
    is_empty: bool = False
    is_corrupted: bool = False
    is_duplicate: bool = False
    error: str = ""


class SourceInventory(BaseModel):
    """Output contract of Stage 1 (`stage_import.py`)."""

    status: StageStatus = StageStatus.COMPLETED
    billing_period_label: str = ""
    period_token: str = ""
    source_dir: str = ""
    prev_source_dir: str = ""
    mapping_path: str = ""
    parquet_mode: str = "no_cache"
    parquet_dir: str = ""
    total_files_found: int = 0
    valid_files: List[str] = Field(default_factory=list)
    prev_valid_files: List[str] = Field(default_factory=list)
    empty_files: List[str] = Field(default_factory=list)
    corrupted_files: List[str] = Field(default_factory=list)
    duplicate_files: List[str] = Field(default_factory=list)
    discovered_columns: List[str] = Field(default_factory=list)
    column_types: Dict[str, str] = Field(default_factory=dict)
    discom_file_counts: Dict[str, int] = Field(default_factory=dict)
    missing_discoms: List[str] = Field(default_factory=list)
    total_source_bytes: int = 0
    file_entries: List[SourceFileEntry] = Field(default_factory=list)
    validation_results: Dict[str, Any] = Field(default_factory=dict)
    warnings: List[str] = Field(default_factory=list)
    errors: List[str] = Field(default_factory=list)


class ProcessingResult(BaseModel):
    """Output contract of Stage 2 (`stage_processing.py`)."""

    status: StageStatus = StageStatus.COMPLETED
    db_path: str = ":memory:"
    consolidated_view: str = "master_data"
    discom_views: Dict[str, str] = Field(default_factory=dict)
    mapping_rows_loaded: int = 0
    active_files: List[str] = Field(default_factory=list)
    prev_active_files: List[str] = Field(default_factory=list)
    available_columns: List[str] = Field(default_factory=list)
    missing_mandatory_columns: List[str] = Field(default_factory=list)
    missing_recommended_columns: List[str] = Field(default_factory=list)
    source_row_count: int = 0
    view_row_count: int = 0
    parity_ok: bool = False
    parity_message: str = ""
    distinct_acct_id: int = 0
    duplicate_acct_count: int = 0
    unmapped_div_count: int = 0
    skipped_empty_files: int = 0
    column_null_records: List[Dict[str, Any]] = Field(default_factory=list)
    unmapped_div_records: List[Dict[str, Any]] = Field(default_factory=list)
    load_unit_records: List[Dict[str, Any]] = Field(default_factory=list)
    duplicate_sample_records: List[Dict[str, Any]] = Field(default_factory=list)
    duckdb_settings: Dict[str, str] = Field(default_factory=dict)
    validation_results: Dict[str, Any] = Field(default_factory=dict)
    warnings: List[str] = Field(default_factory=list)
    errors: List[str] = Field(default_factory=list)


class AnalyticsResult(BaseModel):
    """Output contract of Stage 3 (`stage_analytics.py`)."""

    status: StageStatus = StageStatus.COMPLETED
    billing_period_label: str = ""
    period_token: str = ""
    has_mom_comparison: bool = False
    executive_kpis: Dict[str, Any] = Field(default_factory=dict)
    consumer_stats_records: List[Dict[str, Any]] = Field(default_factory=list)
    energy_stats_records: List[Dict[str, Any]] = Field(default_factory=list)
    revenue_stats_records: List[Dict[str, Any]] = Field(default_factory=list)
    discom_summary_records: List[Dict[str, Any]] = Field(default_factory=list)
    division_summary_records: List[Dict[str, Any]] = Field(default_factory=list)
    supply_type_records: List[Dict[str, Any]] = Field(default_factory=list)
    opr_flg_records: List[Dict[str, Any]] = Field(default_factory=list)
    mom_comparison_records: List[Dict[str, Any]] = Field(default_factory=list)
    declining_divisions_records: List[Dict[str, Any]] = Field(default_factory=list)
    abnormal_consumption_count: int = 0
    negative_consumption_count: int = 0
    zero_consumption_count: int = 0
    null_consumption_count: int = 0
    sql_audit_log: Dict[str, str] = Field(default_factory=dict)
    definitions: Dict[str, Any] = Field(default_factory=dict)
    observations: List[str] = Field(default_factory=list)
    narrative_provider: str = "deterministic-summary"
    validation_results: Dict[str, Any] = Field(default_factory=dict)
    warnings: List[str] = Field(default_factory=list)
    errors: List[str] = Field(default_factory=list)


class ReportResult(BaseModel):
    """Output contract of Stage 4 (`stage_reporting.py`)."""

    status: StageStatus = StageStatus.COMPLETED
    output_dir: str = ""
    consolidated_report_path: str = ""
    discom_report_paths: Dict[str, str] = Field(default_factory=dict)
    division_report_path: str = ""
    data_quality_report_path: str = ""
    exception_report_path: str = ""
    meta_json_path: str = ""
    download_links: Dict[str, str] = Field(default_factory=dict)
    generated_at: str = ""
    sheets_included: List[str] = Field(default_factory=list)
    validation_results: Dict[str, Any] = Field(default_factory=dict)
    warnings: List[str] = Field(default_factory=list)
    errors: List[str] = Field(default_factory=list)


class CommunicationResult(BaseModel):
    """Output contract of Stage 5 (`stage_communication.py`)."""

    status: StageStatus = StageStatus.REQUIRES_APPROVAL
    subject: str = ""
    body_text: str = ""
    recipients_to: List[str] = Field(default_factory=list)
    recipients_cc: List[str] = Field(default_factory=list)
    recipients_source: str = "unconfigured"
    attachments: List[str] = Field(default_factory=list)
    total_attachment_mb: float = 0.0
    oversized_attachments_note: str = ""
    approved: bool = False
    approved_by: str = ""
    sent: bool = False
    message_id: str = ""
    sent_at: str = ""
    provider_response: str = ""
    draft_provider: str = "deterministic-template"
    validation_results: Dict[str, Any] = Field(default_factory=dict)
    warnings: List[str] = Field(default_factory=list)
    errors: List[str] = Field(default_factory=list)


class FinalTaskResult(BaseModel):
    """Verified end-to-end result returned by `pipeline/workflow_runner.py`."""

    task_id: str
    overall_status: StageStatus
    billing_period_label: str = ""
    completed_stages: List[str] = Field(default_factory=list)
    covered_discoms: List[str] = Field(default_factory=list)
    excluded_discoms: List[str] = Field(default_factory=list)
    verification_checks: Dict[str, bool] = Field(default_factory=dict)
    summary_message: str = ""
    log_file_path: str = ""
    jsonl_log_path: str = ""
    checkpoint_path: str = ""
    warnings: List[str] = Field(default_factory=list)
    errors: List[str] = Field(default_factory=list)
