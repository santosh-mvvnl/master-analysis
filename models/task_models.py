r"""Pydantic v2 task, intent, stage-status, and checkpoint models."""

from __future__ import annotations

import time
import uuid
from enum import Enum
from typing import Any, Dict, List, Optional

from pydantic import BaseModel, Field


class StageStatus(str, Enum):
    NOT_STARTED = "Not Started"
    RUNNING = "Running"
    WAITING_INPUT = "Waiting for Input"
    COMPLETED = "Completed"
    FAILED = "Failed"
    REQUIRES_APPROVAL = "Requires Approval"
    SKIPPED = "Skipped"


class TaskIntent(str, Enum):
    FULL_REPORT = "full_report"
    MOM_COMPARISON = "mom_comparison"
    DISCOM_STATS = "discom_stats"
    DIVISION_DECLINE = "division_decline"
    AD_HOC_SQL = "ad_hoc_sql"


class ParsedTaskIntent(BaseModel):
    """Structured intent extracted by the single AI Agent (or offline deterministic fallback)."""

    raw_prompt: str
    intent: TaskIntent = TaskIntent.FULL_REPORT
    billing_period_label: str = ""
    period_token: str = ""  # e.g., NOV-2026
    month_folder_hint: str = ""  # e.g., 112026
    comparison_period_label: str = ""
    comparison_month_hint: str = ""  # e.g., 102026
    discom_filter: List[str] = Field(default_factory=list)
    clarifications: List[str] = Field(default_factory=list)
    provider_used: str = "offline-intent"


class TaskRequest(BaseModel):
    """Input request submitted to the deterministic workflow orchestrator."""

    task_id: str = Field(default_factory=lambda: f"uppcl_{time.strftime('%Y%m%d_%H%M%S')}_{uuid.uuid4().hex[:6]}")
    prompt: str
    source_dir: str = ""
    prev_source_dir: str = ""
    mapping_path: str = ""
    use_mapping: bool = True
    parquet_mode: str = ""  # "" (unset -> pause) | no_cache | build_cache | use_cache
    output_dir: str = ""
    discoms: List[str] = Field(default_factory=list)
    include_email_draft: bool = True
    approve_send_email: bool = False  # Always False by default — mandatory human gate
    approved_by: str = ""
    email_subject_override: str = ""
    email_body_override: str = ""
    recipients_file: str = ""
    case_insensitive: bool = False
    ai_provider: str = ""
    ai_api_key: str = ""
    ai_base_url: str = ""
    ai_model: str = ""
    created_at: str = Field(default_factory=lambda: time.strftime("%Y-%m-%d %H:%M:%S"))


class StageExecutionRecord(BaseModel):
    """Live monitoring status record for one pipeline stage."""

    stage_key: str
    stage_name: str
    assigned_task: str
    status: StageStatus = StageStatus.NOT_STARTED
    current_activity: str = ""
    started_at: str = ""
    completed_at: str = ""
    duration_sec: float = 0.0
    output_summary: str = ""
    validation_results: Dict[str, Any] = Field(default_factory=dict)
    warnings: List[str] = Field(default_factory=list)
    errors: List[str] = Field(default_factory=list)
    next_action: str = ""


class TaskPlan(BaseModel):
    """Ordered deterministic execution plan constructed after intent parsing."""

    task_id: str
    intent: ParsedTaskIntent
    stages: List[str] = Field(
        default_factory=lambda: [
            "stage_import",
            "stage_processing",
            "stage_analytics",
            "stage_reporting",
            "stage_communication",
        ]
    )
    created_at: str = Field(default_factory=lambda: time.strftime("%Y-%m-%d %H:%M:%S"))


class CheckpointState(BaseModel):
    """Resumable task state persisted atomically under `output/checkpoints/<task_id>/`."""

    task_id: str
    request: TaskRequest
    plan: Optional[TaskPlan] = None
    stage_records: Dict[str, StageExecutionRecord] = Field(default_factory=dict)
    completed_stages: List[str] = Field(default_factory=list)
    last_updated_at: str = Field(default_factory=lambda: time.strftime("%Y-%m-%d %H:%M:%S"))
    overall_status: StageStatus = StageStatus.NOT_STARTED
    source_inventory_json: Optional[Dict[str, Any]] = None
    processing_result_json: Optional[Dict[str, Any]] = None
    analytics_result_json: Optional[Dict[str, Any]] = None
    report_result_json: Optional[Dict[str, Any]] = None
    communication_result_json: Optional[Dict[str, Any]] = None
    final_result_json: Optional[Dict[str, Any]] = None
