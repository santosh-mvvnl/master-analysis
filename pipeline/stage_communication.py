r"""
Stage 5 — Communication Draft, Human Approval Gate & Authorized Send (`CommunicationResult`).

Rules enforced:
  - Uses Single AI Agent ONLY to draft factual prose strictly from pre-computed KPIs.
  - Resolves recipients strictly from `config_modules/recipients.py` (never invents emails).
  - Never sends official communication without explicit `approve_send=True`.
"""

from __future__ import annotations

import time
from typing import List

from communication.email_service import filter_attachments_by_size, send_approved_email
from config import CONFIG, AppConfig
from config_modules.business_rules import BUSINESS_RULES, BillingBusinessRules
from config_modules.recipients import load_authorized_recipients
from models.result_models import (
    AnalyticsResult,
    CommunicationResult,
    ReportResult,
    SourceInventory,
)
from models.task_models import StageStatus, TaskRequest
from sql_agent import draft_executive_summary


def run_stage_communication(
    request: TaskRequest,
    inventory: SourceInventory,
    analytics: AnalyticsResult,
    report: ReportResult,
    config: AppConfig = CONFIG,
    rules: BillingBusinessRules = BUSINESS_RULES,
) -> CommunicationResult:
    """Prepares email draft + attachments, pauses for approval, and sends only when approved."""
    recips = load_authorized_recipients(request.recipients_file or None)
    all_attachments: List[str] = []
    if report.consolidated_report_path:
        all_attachments.append(report.consolidated_report_path)
    all_attachments.extend(report.discom_report_paths.values())

    attached, skipped, total_mb = filter_attachments_by_size(
        all_attachments, max_total_mb=rules.max_email_attachment_mb
    )
    oversized_note = (
        f"Skipped {len(skipped)} attachment(s) exceeding {rules.max_email_attachment_mb:.1f} MB limit: "
        + ", ".join(skipped)
        if skipped
        else ""
    )

    obs, draft_body, draft_prov = draft_executive_summary(
        analytics_kpis=analytics.executive_kpis,
        discom_summary=analytics.discom_summary_records,
        period_label=inventory.billing_period_label,
        missing_discoms=inventory.missing_discoms,
        warnings=list(inventory.warnings) + list(analytics.warnings),
        config=config,
        runtime_provider=request.ai_provider,
        runtime_api_key=request.ai_api_key,
        runtime_base_url=request.ai_base_url,
        runtime_model=request.ai_model,
    )

    subject = (
        request.email_subject_override.strip()
        or f"UPPCL Billing Performance Report — {inventory.billing_period_label or 'Active Period'}"
    )
    body_text = request.email_body_override.strip() or draft_body
    if oversized_note and oversized_note not in body_text:
        body_text += f"\n\nNote: {oversized_note}"

    res = CommunicationResult(
        subject=subject,
        body_text=body_text,
        recipients_to=recips.to,
        recipients_cc=recips.cc,
        recipients_source=recips.source,
        attachments=attached,
        total_attachment_mb=total_mb,
        oversized_attachments_note=oversized_note,
        draft_provider=draft_prov,
    )
    if not recips.is_configured:
        res.warnings.append(
            "No authorized recipients configured (set UPPCL_EMAIL_TO or UPPCL_RECIPIENTS_FILE). Email kept as draft."
        )
    if oversized_note:
        res.warnings.append(oversized_note)

    # Mandatory human approval gate
    if not request.approve_send_email:
        res.status = StageStatus.REQUIRES_APPROVAL
        res.approved = False
        res.sent = False
        res.validation_results = {
            "draft_ready": True,
            "recipients_configured": recips.is_configured,
            "attachments_count": len(attached),
            "requires_human_approval": True,
        }
        return res

    # Explicit approval received — attempt authorized SMTP send
    res.approved = True
    res.approved_by = request.approved_by.strip() or "user"
    ok_send, msg_id, resp_msg = send_approved_email(
        subject=subject,
        body_text=body_text,
        recipients_to=recips.to,
        recipients_cc=recips.cc,
        attachments=attached,
    )
    res.sent = ok_send
    res.message_id = msg_id
    res.provider_response = resp_msg
    res.sent_at = time.strftime("%Y-%m-%d %H:%M:%S") if ok_send else ""
    if ok_send:
        res.status = StageStatus.COMPLETED
    else:
        res.status = StageStatus.FAILED
        res.errors.append(resp_msg)
    res.validation_results = {
        "draft_ready": True,
        "approved": True,
        "sent": ok_send,
        "message_id": msg_id,
    }
    return res
