r"""
Deterministic Python Workflow Orchestrator (Option A).

Coordinates:
  0. Single AI Agent intent/period extraction (`sql_agent.extract_task_intent`)
  1. Stage 1: Data Import & Rule #15 Validation (`stage_import.py`)
  2. Stage 2: Zero-Copy DuckDB Views & DQ Audit (`stage_processing.py`)
  3. Stage 3: Deterministic SQL Billing KPIs & MoM (`stage_analytics.py`)
  4. Stage 4: Multi-Sheet Consolidated, DISCOM & Division Reports (`stage_reporting.py`)
  5. Stage 5: Email Draft, Human Approval Gate & Authorized Send (`stage_communication.py`)
  6. Real Physical Verification (`FinalTaskResult`)

Supports atomic checkpointing, bounded transient retries, pausing at
`Waiting for Input` / `Requires Approval`, and resuming from last completed stage.
"""

from __future__ import annotations

import time
from pathlib import Path
from typing import Callable, Dict, List, Optional, Tuple

from config import CONFIG, AppConfig
from config_modules.business_rules import BUSINESS_RULES, BillingBusinessRules
from models.result_models import (
    AnalyticsResult,
    CommunicationResult,
    FinalTaskResult,
    ProcessingResult,
    ReportResult,
    SourceInventory,
)
from models.task_models import (
    CheckpointState,
    StageExecutionRecord,
    StageStatus,
    TaskPlan,
    TaskRequest,
)
from pipeline.stage_analytics import run_stage_analytics
from pipeline.stage_communication import run_stage_communication
from pipeline.stage_import import run_stage_import
from pipeline.stage_processing import run_stage_processing
from pipeline.stage_reporting import run_stage_reporting
from sql_agent import derive_period_pattern, extract_task_intent
from utils.workflow_logger import (
    WorkflowLogger,
    checkpoint_file_path,
    load_checkpoint,
    save_checkpoint,
)

STAGE_META: List[Tuple[str, str, str]] = [
    ("stage_import", "Stage 1: Data Import", "Locate month folder, enforce Rule #15 Parquet gate, inventory source files"),
    ("stage_processing", "Stage 2: Data Processing", "Build zero-copy DuckDB views, join mapping, validate schema & duplicates"),
    ("stage_analytics", "Stage 3: Analytics & KPIs", "Compute SQL Consumer, Energy, Revenue, Supply Type & MoM KPIs"),
    ("stage_reporting", "Stage 4: Report Generation", "Generate consolidated, DISCOM & division Excel reports + audit trail"),
    ("stage_communication", "Stage 5: Communication", "Draft factual email, pause for human approval, send via authorized SMTP"),
]


def _init_stage_records() -> Dict[str, StageExecutionRecord]:
    return {
        k: StageExecutionRecord(stage_key=k, stage_name=name, assigned_task=desc)
        for k, name, desc in STAGE_META
    }


def _verify_completion(
    inventory: Optional[SourceInventory],
    processing: Optional[ProcessingResult],
    analytics: Optional[AnalyticsResult],
    report: Optional[ReportResult],
    comm: Optional[CommunicationResult],
    rules: BillingBusinessRules,
) -> Tuple[Dict[str, bool], List[str], List[str]]:
    checks: Dict[str, bool] = {}
    covered: List[str] = []
    excluded: List[str] = []

    checks["source_inventory_valid"] = bool(inventory and inventory.status == StageStatus.COMPLETED and inventory.valid_files)
    checks["duckdb_parity_ok"] = bool(processing and processing.status == StageStatus.COMPLETED and processing.parity_ok)
    checks["analytics_parity_ok"] = bool(
        analytics
        and analytics.status == StageStatus.COMPLETED
        and analytics.validation_results.get("discom_row_parity_ok", False)
    )
    cons_ok = bool(
        report
        and report.consolidated_report_path
        and Path(report.consolidated_report_path).is_file()
        and Path(report.consolidated_report_path).stat().st_size > 0
    )
    checks["consolidated_report_exists"] = cons_ok
    checks["communication_resolved"] = bool(
        comm and comm.status in {StageStatus.COMPLETED, StageStatus.REQUIRES_APPROVAL, StageStatus.SKIPPED}
    )

    if processing and processing.discom_views:
        covered = sorted(processing.discom_views.keys())
        excluded = sorted(set(rules.expected_discoms) - set(covered))
    elif inventory:
        covered = sorted(k for k in inventory.discom_file_counts if k != "-")
        excluded = list(inventory.missing_discoms)
    return checks, covered, excluded


def run_billing_workflow(
    request: TaskRequest,
    config: AppConfig = CONFIG,
    rules: BillingBusinessRules = BUSINESS_RULES,
    resume_checkpoint: Optional[CheckpointState] = None,
    on_progress: Optional[Callable[[CheckpointState], None]] = None,
) -> Tuple[CheckpointState, FinalTaskResult]:
    """
    Runs (or resumes) the complete 5-stage deterministic billing workflow with
    atomic checkpoint persistence after every stage.
    """
    out_dir = Path(request.output_dir.strip() or config.output_dir)
    logs_dir = Path(config.base_dir) / "logs"
    out_dir.mkdir(parents=True, exist_ok=True)
    staging_dir = out_dir / ".staging" / request.task_id

    if resume_checkpoint is not None:
        state = resume_checkpoint
        # Allow caller to supply updated runtime approval / folder / Parquet choice on resume
        state.request = request
        if not state.stage_records:
            state.stage_records = _init_stage_records()
    else:
        state = CheckpointState(
            task_id=request.task_id,
            request=request,
            stage_records=_init_stage_records(),
        )

    wlog = WorkflowLogger(state.task_id, logs_dir)
    warnings_all: List[str] = []
    errors_all: List[str] = []

    def _emit() -> None:
        save_checkpoint(out_dir, state)
        if on_progress:
            on_progress(state)

    try:
        # Step 0: Single AI Agent intent & period extraction (reused on resume if already planned)
        if state.plan is None:
            intent = extract_task_intent(
                request.prompt,
                config=config,
                runtime_provider=request.ai_provider,
                runtime_api_key=request.ai_api_key,
                runtime_base_url=request.ai_base_url,
                runtime_model=request.ai_model,
            )
            state.plan = TaskPlan(task_id=state.task_id, intent=intent)
            wlog.log(
                "intent",
                f"Intent={intent.intent.value} | Period={intent.billing_period_label or '-'} | Provider={intent.provider_used}",
            )
            _emit()
        intent = state.plan.intent

        # Hydrate already-completed stage outputs on resume
        inventory = SourceInventory.model_validate(state.source_inventory_json) if state.source_inventory_json else None
        processing = ProcessingResult.model_validate(state.processing_result_json) if state.processing_result_json else None
        analytics = AnalyticsResult.model_validate(state.analytics_result_json) if state.analytics_result_json else None
        report = ReportResult.model_validate(state.report_result_json) if state.report_result_json else None
        comm = CommunicationResult.model_validate(state.communication_result_json) if state.communication_result_json else None

        def _run_stage(key: str, fn: Callable[[], object]) -> Tuple[object, StageExecutionRecord]:
            rec = state.stage_records[key]
            rec.status = StageStatus.RUNNING
            rec.started_at = time.strftime("%Y-%m-%d %H:%M:%S")
            rec.errors = []
            rec.warnings = []
            t0 = time.perf_counter()
            wlog.log(key, f"Starting {rec.stage_name}")
            _emit()
            result = None
            attempts = max(1, 1 + (0 if key == "stage_communication" else rules.max_stage_retries))
            for att in range(1, attempts + 1):
                result = fn()
                if getattr(result, "status", None) != StageStatus.FAILED or att == attempts:
                    break
                wlog.log(key, f"Retrying after transient failure (attempt {att}/{attempts})", level="WARNING")
            rec.completed_at = time.strftime("%Y-%m-%d %H:%M:%S")
            rec.duration_sec = round(time.perf_counter() - t0, 3)
            rec.status = getattr(result, "status", StageStatus.FAILED)
            rec.warnings = list(getattr(result, "warnings", []))
            rec.errors = list(getattr(result, "errors", []))
            rec.validation_results = dict(getattr(result, "validation_results", {}))
            warnings_all.extend(rec.warnings)
            errors_all.extend(rec.errors)
            wlog.log(
                key,
                f"Finished status={rec.status.value} duration={rec.duration_sec:.2f}s",
                level="ERROR" if rec.status == StageStatus.FAILED else "INFO",
                extra={"warnings": rec.warnings, "errors": rec.errors},
            )
            return result, rec

        # Stage 1: Import
        if "stage_import" not in state.completed_stages or inventory is None:
            inventory, r1 = _run_stage("stage_import", lambda: run_stage_import(request, intent, config=config, rules=rules))
            r1.output_summary = f"{len(inventory.valid_files)} valid file(s), mode={inventory.parquet_mode}"
            state.source_inventory_json = inventory.model_dump(mode="json")
            if r1.status == StageStatus.COMPLETED:
                state.completed_stages.append("stage_import")
            else:
                state.overall_status = r1.status
                _emit()
                return state, _finalize_partial(state, inventory, processing, analytics, report, comm, out_dir, wlog, rules, warnings_all, errors_all)
            _emit()

        # Stage 2: Processing
        if "stage_processing" not in state.completed_stages or processing is None:
            processing, r2 = _run_stage("stage_processing", lambda: run_stage_processing(inventory, staging_dir=staging_dir, config=config, rules=rules))
            r2.output_summary = f"rows={processing.view_row_count:,}, dup={processing.duplicate_acct_count:,}, parity={'OK' if processing.parity_ok else 'MISMATCH'}"
            state.processing_result_json = processing.model_dump(mode="json")
            if r2.status == StageStatus.COMPLETED:
                state.completed_stages.append("stage_processing")
            else:
                state.overall_status = r2.status
                _emit()
                return state, _finalize_partial(state, inventory, processing, analytics, report, comm, out_dir, wlog, rules, warnings_all, errors_all)
            _emit()

        # Stage 3: Analytics
        prev_tok = derive_period_pattern(intent.comparison_period_label or Path(inventory.prev_source_dir).name) if inventory.prev_source_dir else ""
        if "stage_analytics" not in state.completed_stages or analytics is None:
            analytics, r3 = _run_stage(
                "stage_analytics",
                lambda: run_stage_analytics(inventory, processing, staging_dir=staging_dir, prev_period_token=prev_tok, config=config, rules=rules),
            )
            r3.output_summary = (
                f"DISCOMs={len(analytics.discom_summary_records)}, Divisions={len(analytics.division_summary_records)}, "
                f"MoM={'Yes' if analytics.has_mom_comparison else 'No'}"
            )
            state.analytics_result_json = analytics.model_dump(mode="json")
            if r3.status == StageStatus.COMPLETED:
                state.completed_stages.append("stage_analytics")
            else:
                state.overall_status = r3.status
                _emit()
                return state, _finalize_partial(state, inventory, processing, analytics, report, comm, out_dir, wlog, rules, warnings_all, errors_all)
            _emit()

        # Stage 4: Report Generation
        if "stage_reporting" not in state.completed_stages or report is None:
            report, r4 = _run_stage(
                "stage_reporting",
                lambda: run_stage_reporting(state.task_id, inventory, processing, analytics, output_dir=out_dir, config=config),
            )
            r4.output_summary = f"Consolidated + {len(report.discom_report_paths)} DISCOM report(s), {len(report.sheets_included)} sheets"
            state.report_result_json = report.model_dump(mode="json")
            if r4.status == StageStatus.COMPLETED:
                state.completed_stages.append("stage_reporting")
            else:
                state.overall_status = r4.status
                _emit()
                return state, _finalize_partial(state, inventory, processing, analytics, report, comm, out_dir, wlog, rules, warnings_all, errors_all)
            _emit()

        # Stage 5: Communication (Draft + Mandatory Approval Gate)
        if not request.include_email_draft:
            rec5 = state.stage_records["stage_communication"]
            rec5.status = StageStatus.SKIPPED
            rec5.output_summary = "Email draft skipped by user request."
            comm = CommunicationResult(status=StageStatus.SKIPPED)
            state.communication_result_json = comm.model_dump(mode="json")
            state.completed_stages.append("stage_communication")
        elif "stage_communication" not in state.completed_stages or request.approve_send_email:
            comm, r5 = _run_stage(
                "stage_communication",
                lambda: run_stage_communication(request, inventory, analytics, report, config=config, rules=rules),
            )
            r5.output_summary = (
                f"Sent ({comm.message_id})" if comm.sent else f"Draft ready ({len(comm.attachments)} attachment(s)) — {r5.status.value}"
            )
            state.communication_result_json = comm.model_dump(mode="json")
            if r5.status == StageStatus.COMPLETED:
                if "stage_communication" not in state.completed_stages:
                    state.completed_stages.append("stage_communication")

        final = _finalize_partial(state, inventory, processing, analytics, report, comm, out_dir, wlog, rules, warnings_all, errors_all)
        state.overall_status = final.overall_status
        state.final_result_json = final.model_dump(mode="json")
        _emit()
        return state, final
    finally:
        wlog.close()


def _finalize_partial(
    state: CheckpointState,
    inventory: Optional[SourceInventory],
    processing: Optional[ProcessingResult],
    analytics: Optional[AnalyticsResult],
    report: Optional[ReportResult],
    comm: Optional[CommunicationResult],
    out_dir: Path,
    wlog: WorkflowLogger,
    rules: BillingBusinessRules,
    warnings: List[str],
    errors: List[str],
) -> FinalTaskResult:
    checks, covered, excluded = _verify_completion(inventory, processing, analytics, report, comm, rules)
    core_ok = all(checks.get(k, False) for k in ("source_inventory_valid", "duckdb_parity_ok", "analytics_parity_ok", "consolidated_report_exists"))
    if state.overall_status in {StageStatus.WAITING_INPUT, StageStatus.FAILED}:
        overall = state.overall_status
    elif comm and comm.status == StageStatus.REQUIRES_APPROVAL and core_ok:
        overall = StageStatus.REQUIRES_APPROVAL
    elif core_ok and checks.get("communication_resolved", False) and not (comm and comm.status == StageStatus.FAILED):
        overall = StageStatus.COMPLETED
    else:
        overall = StageStatus.FAILED

    msg = (
        f"Workflow {state.task_id}: {overall.value} | "
        f"Completed stages={len(state.completed_stages)}/5 | "
        f"DISCOMs covered={', '.join(covered) if covered else '-'}"
        + (f" | Missing/excluded={', '.join(excluded)}" if excluded else "")
    )
    wlog.log("final", msg, extra={"verification_checks": checks})
    return FinalTaskResult(
        task_id=state.task_id,
        overall_status=overall,
        billing_period_label=(inventory.billing_period_label if inventory else ""),
        completed_stages=list(state.completed_stages),
        covered_discoms=covered,
        excluded_discoms=excluded,
        verification_checks=checks,
        summary_message=msg,
        log_file_path=str(wlog.text_log_path),
        jsonl_log_path=str(wlog.jsonl_log_path),
        checkpoint_path=str(checkpoint_file_path(out_dir, state.task_id)),
        warnings=warnings,
        errors=errors,
    )


def resume_billing_workflow(
    task_id: str,
    output_dir: Optional[str] = None,
    overrides: Optional[dict] = None,
    config: AppConfig = CONFIG,
    rules: BillingBusinessRules = BUSINESS_RULES,
) -> Tuple[CheckpointState, FinalTaskResult]:
    """Loads a saved checkpoint by `task_id` and resumes from the last incomplete stage."""
    out_p = Path(output_dir or config.output_dir)
    cp = load_checkpoint(out_p, task_id)
    if cp is None:
        raise FileNotFoundError(f"No checkpoint found for task_id='{task_id}' under {out_p}")
    req_data = cp.request.model_dump()
    if overrides:
        req_data.update(overrides)
    updated_req = TaskRequest.model_validate(req_data)
    return run_billing_workflow(updated_req, config=config, rules=rules, resume_checkpoint=cp)
