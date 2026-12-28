r"""
Comprehensive unit & integration tests for Option A:
Single AI Agent + Deterministic 5-Stage Monthly Billing Performance Workflow.

Uses strictly synthetic-free tiny test fixtures generated in pytest `tmp_path`
exclusively for automated logic verification (never shipped as portal data).
"""

from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path
from unittest.mock import MagicMock, patch

import openpyxl
import pandas as pd
import pytest

from config import CONFIG
from config_modules.business_rules import BUSINESS_RULES
from config_modules.recipients import load_authorized_recipients
from models.result_models import (
    AnalyticsResult,
    CommunicationResult,
    ProcessingResult,
    ReportResult,
    SourceInventory,
)
from models.task_models import StageStatus, TaskIntent, TaskRequest
from pipeline.workflow_runner import resume_billing_workflow, run_billing_workflow
from sql_agent import draft_executive_summary, extract_task_intent
from utils.workflow_logger import list_checkpoints


def _build_fixture_month(
    month_dir: Path,
    discom_rows: dict[str, list[dict]],
    include_empty: bool = False,
    include_duplicate_file: bool = False,
) -> Path:
    month_dir.mkdir(parents=True, exist_ok=True)
    for discom_name, rows in discom_rows.items():
        d_dir = month_dir / discom_name
        d_dir.mkdir(parents=True, exist_ok=True)
        fp = d_dir / f"{discom_name}_div1.csv"
        pd.DataFrame(rows).to_csv(fp, index=False)
        if include_duplicate_file:
            pd.DataFrame(rows).to_csv(d_dir / f"{discom_name}_div1_copy.csv", index=False)
    if include_empty:
        (month_dir / "EMPTY_0BYTE.csv").write_text("", encoding="utf-8")
    return month_dir


def _build_mapping_xlsx(path: Path) -> Path:
    df1 = pd.DataFrame(
        [
            {"Div_Code": "DIV301", "Division Name": "EDD Lucknow-1", "Circle Name": "EDC Lucknow", "Zone Name": "LUCKNOW", "DISCOM": "MVVNL", "District": "Lucknow"},
            {"Div_Code": "DIV501", "Division Name": "EDD Kanpur-1", "Circle Name": "EDC Kanpur", "Zone Name": "KANPUR", "DISCOM": "KESCO", "District": "Kanpur"},
        ]
    )
    df2 = pd.DataFrame(columns=["DIV_CODE", "DIV_NAME", "CIRCLE_NAME", "ZONE_NAME", "DISCOM"])
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        df1.to_excel(writer, sheet_name="Major Divisions", index=False)
        df2.to_excel(writer, sheet_name="All Div as per Billed Oct-25", index=False)
    return path


def _sample_nov_oct_dirs(tmp_path: Path) -> tuple[Path, Path, Path]:
    nov_rows = {
        "MVVNL": [
            # Eligible + billed
            {"ACCT_ID": "1001", "DIV_CODE": "DIV301", "OPR_FLG": "Y", "CON_STATUS": "ACTIVE", "SUPPLY_TYPE": "LMV-1", "LAST_BILL_DATE": "05-NOV-2026", "CONSUMPTION_CURR_MNTH": "150", "CURRENT_ASSESSMENT": "1200", "CA_EX_SUBS": "1000", "BILLED_AMOUNT": "1200", "TOTAL_PAY_AMT": "900", "TOTAL_OUTSTANDING": "300", "CMPRESYS_CODE": "C1"},
            # Eligible + unbilled + zero consumption
            {"ACCT_ID": "1002", "DIV_CODE": "DIV301", "OPR_FLG": "Y", "CON_STATUS": "ACTIVE", "SUPPLY_TYPE": "LMV-1", "LAST_BILL_DATE": "05-OCT-2026", "CONSUMPTION_CURR_MNTH": "0", "CURRENT_ASSESSMENT": "0", "CA_EX_SUBS": "0", "BILLED_AMOUNT": "0", "TOTAL_PAY_AMT": "0", "TOTAL_OUTSTANDING": "500", "CMPRESYS_CODE": "C1"},
            # Duplicate ACCT_ID (must be preserved, not dropped!) + negative consumption
            {"ACCT_ID": "1001", "DIV_CODE": "DIV301", "OPR_FLG": "Y", "CON_STATUS": "ACTIVE", "SUPPLY_TYPE": "LMV-2", "LAST_BILL_DATE": "07-NOV-2026", "CONSUMPTION_CURR_MNTH": "-25", "CURRENT_ASSESSMENT": "0", "CA_EX_SUBS": "0", "BILLED_AMOUNT": "100", "TOTAL_PAY_AMT": "100", "TOTAL_OUTSTANDING": "0", "CMPRESYS_CODE": "C2"},
            # Non-eligible (OPR_FLG = N) + NULL consumption
            {"ACCT_ID": "1003", "DIV_CODE": "DIV399", "OPR_FLG": "N", "CON_STATUS": "DISC", "SUPPLY_TYPE": "HV-2", "LAST_BILL_DATE": "", "CONSUMPTION_CURR_MNTH": "", "CURRENT_ASSESSMENT": "0", "CA_EX_SUBS": "0", "BILLED_AMOUNT": "0", "TOTAL_PAY_AMT": "0", "TOTAL_OUTSTANDING": "1500", "CMPRESYS_CODE": "C3"},
        ],
        "KESCO": [
            {"ACCT_ID": "2001", "DIV_CODE": "DIV501", "OPR_FLG": "Y", "CON_STATUS": "ACTIVE", "SUPPLY_TYPE": "HV-1", "LAST_BILL_DATE": "10-NOV-2026", "CONSUMPTION_CURR_MNTH": "2000", "CURRENT_ASSESSMENT": "15000", "CA_EX_SUBS": "14000", "BILLED_AMOUNT": "15000", "TOTAL_PAY_AMT": "15000", "TOTAL_OUTSTANDING": "0", "CMPRESYS_CODE": "C1"},
        ],
    }
    oct_rows = {
        "MVVNL": [
            # Higher Oct billing % for DIV301 (2/2 = 100%) vs Nov (2/3 = 66.67%) -> declining division!
            {"ACCT_ID": "1001", "DIV_CODE": "DIV301", "OPR_FLG": "Y", "CON_STATUS": "ACTIVE", "SUPPLY_TYPE": "LMV-1", "LAST_BILL_DATE": "05-OCT-2026", "CONSUMPTION_CURR_MNTH": "100", "CURRENT_ASSESSMENT": "1000", "CA_EX_SUBS": "900", "BILLED_AMOUNT": "1000", "TOTAL_PAY_AMT": "800", "TOTAL_OUTSTANDING": "200", "CMPRESYS_CODE": "C1"},
            {"ACCT_ID": "1002", "DIV_CODE": "DIV301", "OPR_FLG": "Y", "CON_STATUS": "ACTIVE", "SUPPLY_TYPE": "LMV-1", "LAST_BILL_DATE": "06-OCT-2026", "CONSUMPTION_CURR_MNTH": "80", "CURRENT_ASSESSMENT": "800", "CA_EX_SUBS": "700", "BILLED_AMOUNT": "800", "TOTAL_PAY_AMT": "800", "TOTAL_OUTSTANDING": "0", "CMPRESYS_CODE": "C1"},
        ],
        "KESCO": [
            {"ACCT_ID": "2001", "DIV_CODE": "DIV501", "OPR_FLG": "Y", "CON_STATUS": "ACTIVE", "SUPPLY_TYPE": "HV-1", "LAST_BILL_DATE": "09-OCT-2026", "CONSUMPTION_CURR_MNTH": "1800", "CURRENT_ASSESSMENT": "14000", "CA_EX_SUBS": "13000", "BILLED_AMOUNT": "14000", "TOTAL_PAY_AMT": "14000", "TOTAL_OUTSTANDING": "0", "CMPRESYS_CODE": "C1"},
        ],
    }
    nov_dir = _build_fixture_month(tmp_path / "112026", nov_rows, include_empty=True, include_duplicate_file=False)
    oct_dir = _build_fixture_month(tmp_path / "102026", oct_rows)
    map_fp = _build_mapping_xlsx(tmp_path / "mapping.xlsx")
    return nov_dir, oct_dir, map_fp


def test_intent_extraction_and_factual_summary():
    it1 = extract_task_intent("Prepare the November 2026 Billing Performance Report for all DISCOMs.", runtime_provider="offline")
    assert it1.intent == TaskIntent.FULL_REPORT
    assert it1.billing_period_label == "November 2026"
    assert it1.period_token == "NOV-2026"
    assert it1.month_folder_hint == "112026"

    it2 = extract_task_intent("Compare October and November 2026 billing performance for MVVNL and KESCO", runtime_provider="offline")
    assert it2.intent == TaskIntent.MOM_COMPARISON
    assert it2.comparison_period_label == "October 2026"
    assert it2.billing_period_label == "November 2026"
    assert set(it2.discom_filter) == {"MVVNL", "KESCO"}

    it3 = extract_task_intent("Identify divisions with a decline in billing percentage for November 2026", runtime_provider="offline")
    assert it3.intent == TaskIntent.DIVISION_DECLINE

    obs, body, prov = draft_executive_summary(
        {"Total Distinct Consumers": "4", "Eligible Consumers": "4", "Billed Consumers": "3", "Unbilled Consumers": "1", "Billing %": "75.00%", "Total Units Sold": "2,125.00", "Total CURRENT_ASSESSMENT (INR)": "16,200.00", "Total Outstanding (INR)": "2,300.00", "Collection Efficiency (%)": "98.16"},
        [{"DISCOM": "MVVNL"}],
        "November 2026",
        missing_discoms=["DVVNL"],
        runtime_provider="offline",
    )
    assert prov == "deterministic-template"
    assert any("DVVNL" in o for o in obs)
    assert "November 2026" in body


def test_stage_import_rule15_gates_wait_for_input(tmp_path: Path):
    # Missing source_dir must pause at Waiting for Input
    req_no_dir = TaskRequest(prompt="Prepare November 2026 report", output_dir=str(tmp_path / "out"), ai_provider="offline")
    cp1, fin1 = run_billing_workflow(req_no_dir)
    assert fin1.overall_status == StageStatus.WAITING_INPUT
    assert cp1.stage_records["stage_import"].status == StageStatus.WAITING_INPUT

    # Missing parquet_mode must pause at Waiting for Input
    nov_dir, _oct_dir, _map_fp = _sample_nov_oct_dirs(tmp_path)
    req_no_pq = TaskRequest(prompt="Prepare November 2026 report", source_dir=str(nov_dir), parquet_mode="", output_dir=str(tmp_path / "out"), ai_provider="offline")
    _cp2, fin2 = run_billing_workflow(req_no_pq)
    assert fin2.overall_status == StageStatus.WAITING_INPUT


def test_full_5_stage_workflow_mom_reports_and_resume_email_approval(tmp_path: Path):
    nov_dir, oct_dir, map_fp = _sample_nov_oct_dirs(tmp_path)
    out_dir = tmp_path / "out"
    recips_fp = tmp_path / "recipients.json"
    recips_fp.write_text(json.dumps({"to": ["billing.lead@example.org"], "cc": ["audit@example.org"]}), encoding="utf-8")

    req = TaskRequest(
        prompt="Compare October and November 2026 billing performance for all DISCOMs.",
        source_dir=str(nov_dir),
        prev_source_dir=str(oct_dir),
        mapping_path=str(map_fp),
        use_mapping=True,
        parquet_mode="no_cache",
        output_dir=str(out_dir),
        recipients_file=str(recips_fp),
        include_email_draft=True,
        approve_send_email=False,
        ai_provider="offline",
    )

    cp, fin = run_billing_workflow(req)
    assert fin.overall_status == StageStatus.REQUIRES_APPROVAL
    assert fin.verification_checks["source_inventory_valid"] is True
    assert fin.verification_checks["duckdb_parity_ok"] is True
    assert fin.verification_checks["analytics_parity_ok"] is True
    assert fin.verification_checks["consolidated_report_exists"] is True
    assert set(fin.covered_discoms) == {"MVVNL", "KESCO"}
    assert "DVVNL" in fin.excluded_discoms

    inv = SourceInventory.model_validate(cp.source_inventory_json)
    assert len(inv.empty_files) == 1
    assert len(inv.valid_files) == 2

    proc = ProcessingResult.model_validate(cp.processing_result_json)
    assert proc.source_row_count == 5
    assert proc.view_row_count == 5
    assert proc.distinct_acct_id == 4
    assert proc.duplicate_acct_count == 1  # ACCT_ID 1001 duplicated — preserved!
    assert proc.unmapped_div_count == 1  # DIV399 unmapped

    an = AnalyticsResult.model_validate(cp.analytics_result_json)
    assert an.zero_consumption_count == 1
    assert an.null_consumption_count == 1
    assert an.negative_consumption_count == 1
    assert an.has_mom_comparison is True
    assert any(r.get("DIV_CODE") == "DIV301" or "Lucknow" in str(r.get("DIVISION_NAME")) for r in an.declining_divisions_records)

    rep = ReportResult.model_validate(cp.report_result_json)
    cons_path = Path(rep.consolidated_report_path)
    assert cons_path.is_file()
    wb = openpyxl.load_workbook(cons_path)
    for sheet in (
        "Executive Summary",
        "DISCOM-wise Summary",
        "Division-wise Summary",
        "Supply Type Analysis",
        "Consumer Statistics",
        "Energy Statistics",
        "Revenue and Assessment",
        "Data Quality and Exceptions",
        "MoM Comparison",
        "Declining Divisions",
        "Export Audit",
    ):
        assert sheet in wb.sheetnames
    wb.close()
    assert Path(rep.meta_json_path).is_file()
    assert set(rep.discom_report_paths.keys()) == {"MVVNL", "KESCO"}
    assert Path(fin.log_file_path).is_file()
    assert Path(fin.jsonl_log_path).is_file()

    comm = CommunicationResult.model_validate(cp.communication_result_json)
    assert comm.status == StageStatus.REQUIRES_APPROVAL
    assert comm.sent is False
    assert comm.recipients_to == ["billing.lead@example.org"]

    # Checkpoints listed properly
    cps = list_checkpoints(out_dir)
    assert len(cps) == 1 and cps[0]["task_id"] == cp.task_id

    # Resume with explicit human approval + mocked SMTP delivery (stages 1-4 NOT re-run)
    mock_smtp_inst = MagicMock()
    mock_smtp_cm = MagicMock()
    mock_smtp_cm.__enter__.return_value = mock_smtp_inst
    mock_smtp_cm.__exit__.return_value = False
    with (
        patch.dict("os.environ", {"SMTP_HOST": "smtp.example.org", "SMTP_FROM": "noreply@example.org", "SMTP_USE_TLS": "false"}),
        patch("communication.email_service.smtplib.SMTP", return_value=mock_smtp_cm),
    ):
        cp2, fin2 = resume_billing_workflow(
            cp.task_id,
            output_dir=str(out_dir),
            overrides={"approve_send_email": True, "approved_by": "QA Reviewer"},
        )
    assert fin2.overall_status == StageStatus.COMPLETED
    comm2 = CommunicationResult.model_validate(cp2.communication_result_json)
    assert comm2.sent is True and comm2.approved_by == "QA Reviewer"
    assert mock_smtp_inst.send_message.call_count == 1


def test_recipients_never_invented_when_unconfigured(monkeypatch):
    monkeypatch.delenv("UPPCL_EMAIL_TO", raising=False)
    monkeypatch.delenv("UPPCL_EMAIL_CC", raising=False)
    monkeypatch.delenv("UPPCL_RECIPIENTS_FILE", raising=False)
    rec = load_authorized_recipients()
    assert rec.to == [] and rec.cc == [] and rec.is_configured is False


def test_standalone_workflow_cli_end_to_end(tmp_path: Path):
    nov_dir, oct_dir, map_fp = _sample_nov_oct_dirs(tmp_path)
    out_dir = tmp_path / "cli_out"
    cmd = [
        sys.executable,
        "master_analysis_standalone.py",
        "--input", str(nov_dir),
        "--compare-input", str(oct_dir),
        "--mapping", str(map_fp),
        "--no-cache",
        "--output", str(out_dir),
        "--workflow", "Prepare the November 2026 Billing Performance Report for all DISCOMs.",
    ]
    proc = subprocess.run(cmd, cwd=str(CONFIG.base_dir), capture_output=True, text=True, timeout=60)
    assert proc.returncode == 0, f"stderr={proc.stderr}\nstdout={proc.stdout}"
    assert "[WORKFLOW]" in proc.stdout
    assert "consolidated_report_exists: OK" in proc.stdout
