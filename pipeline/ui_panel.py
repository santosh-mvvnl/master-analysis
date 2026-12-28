r"""
Streamlit UI Panel for the Single-Agent + 5-Stage Monthly Billing Workflow (Option A).

Keeps `portal.py` clean and modular while providing:
  A. Natural-language task submission + quick prompts
  B. Live stage monitoring cards + progress bar + resume button
  C. Verified KPI results dashboard (Indian number formatting)
  D. Download buttons (Consolidated Excel, DISCOM reports, DQ CSV, .meta.json, logs)
  E. Reviewable Email Preview with mandatory explicit Human Approval gate
"""

from __future__ import annotations

from pathlib import Path
from typing import Any, Dict, List

import pandas as pd
import streamlit as st

from config import CONFIG, AppConfig
from models.result_models import (
    AnalyticsResult,
    CommunicationResult,
    FinalTaskResult,
    ReportResult,
)
from models.task_models import CheckpointState, StageStatus, TaskRequest
from pipeline.workflow_runner import resume_billing_workflow, run_billing_workflow
from utils.workflow_logger import list_checkpoints

_STATUS_BADGE = {
    StageStatus.COMPLETED: "🟢 Completed",
    StageStatus.RUNNING: "🔵 Running",
    StageStatus.WAITING_INPUT: "🟡 Waiting for Input",
    StageStatus.REQUIRES_APPROVAL: "🟠 Requires Approval",
    StageStatus.FAILED: "🔴 Failed",
    StageStatus.SKIPPED: "⚪ Skipped",
    StageStatus.NOT_STARTED: "⚫ Not Started",
}


def render_billing_workflow_panel(
    active_data_dir: str,
    active_mapping_path: str,
    active_parquet_mode: str,
    ai_provider: str,
    ai_api_key: str,
    ai_base_url: str,
    ai_model: str,
    case_insensitive: bool,
    config: AppConfig = CONFIG,
) -> None:
    """Renders the complete collapsible Option A Billing Performance Workflow inside Streamlit."""
    with st.expander(
        "Monthly Billing Performance Workflow (Single AI Agent + 5 Deterministic Stages)",
        expanded=bool(st.session_state.get("wf_expanded", False)),
    ):
        st.caption(
            "Uses your active Rule #15 folder, mapping workbook, Parquet mode, and selected AI Brain "
            "(OpenAI default, Gemini / Ollama selectable) to execute verified DuckDB KPIs, multi-sheet "
            "Excel reports, and human-approved email drafts."
        )

        # Quick-example prompts
        q1, q2, q3, q4 = st.columns(4)
        if q1.button("Nov 2026 Full Report", key="wf_q1", use_container_width=True):
            st.session_state["wf_prompt_in"] = "Prepare the November 2026 Billing Performance Report for all DISCOMs."
        if q2.button("Oct vs Nov Comparison", key="wf_q2", use_container_width=True):
            st.session_state["wf_prompt_in"] = "Compare October and November 2026 billing performance for all DISCOMs."
        if q3.button("DISCOM Consumer Stats", key="wf_q3", use_container_width=True):
            st.session_state["wf_prompt_in"] = "Generate DISCOM-wise consumer statistics for November 2026."
        if q4.button("Declining Divisions", key="wf_q4", use_container_width=True):
            st.session_state["wf_prompt_in"] = "Identify divisions with a decline in billing percentage between October and November 2026."

        wf_prompt = st.text_input(
            "Billing Workflow Task:",
            value=st.session_state.get("wf_prompt_in", "Prepare the November 2026 Billing Performance Report for all DISCOMs."),
            key="wf_prompt_in",
            placeholder="e.g., Prepare the November 2026 Billing Performance Report for all DISCOMs.",
        )

        c_prev, c_mail, c_run = st.columns([2.2, 1.1, 1.1])
        with c_prev:
            wf_prev_dir = st.text_input(
                "Optional Previous-Month Folder (for MoM comparison):",
                value=st.session_state.get("wf_prev_dir_in", ""),
                key="wf_prev_dir_in",
                placeholder="e.g., D:\\Master Data\\102026",
            ).strip()
        with c_mail:
            wf_draft_email = st.checkbox("Prepare Email Draft", value=True, key="wf_draft_email_chk")
        with c_run:
            st.write("")
            run_clicked = st.button("Run 5-Stage Workflow", key="btn_run_wf", type="primary", use_container_width=True)

        # Resume selector for saved checkpoints
        checkpoints = list_checkpoints(Path(config.output_dir))
        if checkpoints:
            rc1, rc2 = st.columns([2.6, 1.0])
            cp_opts = {f"{c['task_id']} — {c['overall_status']} ({len(c['completed_stages'])}/5 stages)": c["task_id"] for c in checkpoints[:15]}
            sel_cp_label = rc1.selectbox("Saved Checkpoints (Resume from last stage):", options=list(cp_opts.keys()), key="wf_cp_sel")
            if rc2.button("Resume Selected", key="btn_resume_wf", use_container_width=True):
                st.session_state["wf_expanded"] = True
                with st.spinner("Resuming workflow from checkpoint..."):
                    cp_state, final_res = resume_billing_workflow(
                        cp_opts[sel_cp_label],
                        output_dir=config.output_dir,
                        overrides={
                            "source_dir": active_data_dir,
                            "prev_source_dir": wf_prev_dir,
                            "mapping_path": active_mapping_path,
                            "use_mapping": bool(active_mapping_path),
                            "parquet_mode": active_parquet_mode,
                            "ai_provider": ai_provider,
                            "ai_api_key": ai_api_key,
                            "ai_base_url": ai_base_url,
                            "ai_model": ai_model,
                            "case_insensitive": bool(case_insensitive),
                        },
                        config=config,
                    )
                st.session_state["wf_state"] = cp_state
                st.session_state["wf_final"] = final_res

        if run_clicked:
            st.session_state["wf_expanded"] = True
            req = TaskRequest(
                prompt=wf_prompt,
                source_dir=active_data_dir,
                prev_source_dir=wf_prev_dir,
                mapping_path=active_mapping_path,
                use_mapping=bool(active_mapping_path),
                parquet_mode=active_parquet_mode,
                output_dir=config.output_dir,
                include_email_draft=bool(wf_draft_email),
                approve_send_email=False,
                case_insensitive=bool(case_insensitive),
                ai_provider=ai_provider,
                ai_api_key=ai_api_key,
                ai_base_url=ai_base_url,
                ai_model=ai_model,
            )
            with st.spinner("Executing deterministic 5-stage billing workflow..."):
                cp_state, final_res = run_billing_workflow(req, config=config)
            st.session_state["wf_state"] = cp_state
            st.session_state["wf_final"] = final_res

        cp_state: CheckpointState | None = st.session_state.get("wf_state")
        final_res: FinalTaskResult | None = st.session_state.get("wf_final")
        if not cp_state or not final_res:
            return

        # B. Progress bar & stage monitoring table
        st.markdown("---")
        prog = len(cp_state.completed_stages) / 5.0
        st.progress(min(1.0, prog), text=f"Task `{final_res.task_id}` — {_STATUS_BADGE.get(final_res.overall_status, final_res.overall_status.value)} ({len(cp_state.completed_stages)}/5 stages completed)")
        if cp_state.plan:
            it = cp_state.plan.intent
            st.caption(
                f"AI Intent: `{it.intent.value}` | Period: `{final_res.billing_period_label or '-'}` | "
                f"Brain: `{it.provider_used}` | DISCOMs Covered: `{', '.join(final_res.covered_discoms) or '-'}`"
                + (f" | Excluded/Missing: `{', '.join(final_res.excluded_discoms)}`" if final_res.excluded_discoms else "")
            )

        mon_rows: List[Dict[str, Any]] = []
        for rec in cp_state.stage_records.values():
            mon_rows.append(
                {
                    "Stage": rec.stage_name,
                    "Status": _STATUS_BADGE.get(rec.status, rec.status.value),
                    "Duration (s)": f"{rec.duration_sec:.2f}",
                    "Started": rec.started_at or "-",
                    "Output Summary": rec.output_summary or "-",
                    "Warnings": len(rec.warnings),
                    "Errors": "; ".join(rec.errors) if rec.errors else "-",
                }
            )
        st.dataframe(pd.DataFrame(mon_rows), use_container_width=True, hide_index=True)

        # C. KPI Results Summary
        if cp_state.analytics_result_json:
            an = AnalyticsResult.model_validate(cp_state.analytics_result_json)
            k = an.executive_kpis
            m1, m2, m3, m4 = st.columns(4)
            m1.metric("Distinct Consumers", k.get("Total Distinct Consumers", "-"))
            m2.metric("Billed Consumers", k.get("Billed Consumers", "-"))
            m3.metric("Unbilled Consumers", k.get("Unbilled Consumers", "-"))
            m4.metric("Billing %", k.get("Billing %", "-"))
            m5, m6, m7, m8 = st.columns(4)
            m5.metric("Units Sold", k.get("Total Units Sold", "-"))
            m6.metric("CURRENT_ASSESSMENT", k.get("Total CURRENT_ASSESSMENT (INR)", "-"))
            m7.metric("CA_EX_SUBS", k.get("Total CA_EX_SUBS (INR)", "-"))
            m8.metric("Total Outstanding", k.get("Total Outstanding (INR)", "-"))
            if an.discom_summary_records:
                st.markdown("**DISCOM-wise Billing Performance**")
                st.dataframe(pd.DataFrame(an.discom_summary_records), use_container_width=True, hide_index=True)
            if an.declining_divisions_records:
                st.markdown("**Divisions with Declining Billing % (MoM)**")
                st.dataframe(pd.DataFrame(an.declining_divisions_records), use_container_width=True, hide_index=True)

        # D. Downloads
        if cp_state.report_result_json:
            rp = ReportResult.model_validate(cp_state.report_result_json)
            st.markdown("**Generated Reports & Audit Downloads**")
            dcols = st.columns(4)
            if rp.consolidated_report_path and Path(rp.consolidated_report_path).is_file():
                dcols[0].download_button(
                    "Consolidated Report (.xlsx)",
                    data=Path(rp.consolidated_report_path).read_bytes(),
                    file_name=Path(rp.consolidated_report_path).name,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )
            if rp.division_report_path and Path(rp.division_report_path).is_file():
                dcols[1].download_button(
                    "Division Detail (.xlsx)",
                    data=Path(rp.division_report_path).read_bytes(),
                    file_name=Path(rp.division_report_path).name,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )
            if rp.data_quality_report_path and Path(rp.data_quality_report_path).is_file():
                dcols[2].download_button(
                    "Data Quality CSV",
                    data=Path(rp.data_quality_report_path).read_bytes(),
                    file_name=Path(rp.data_quality_report_path).name,
                    mime="text/csv",
                    use_container_width=True,
                )
            if final_res.log_file_path and Path(final_res.log_file_path).is_file():
                dcols[3].download_button(
                    "Execution Log (.log)",
                    data=Path(final_res.log_file_path).read_bytes(),
                    file_name=Path(final_res.log_file_path).name,
                    mime="text/plain",
                    use_container_width=True,
                )
            if rp.discom_report_paths:
                st.caption("DISCOM-wise reports: " + ", ".join(f"`{k}` → `{Path(v).name}`" for k, v in rp.discom_report_paths.items()))

        # E. Email Preview & Mandatory Human Approval Gate
        if cp_state.communication_result_json:
            cm = CommunicationResult.model_validate(cp_state.communication_result_json)
            if cm.status != StageStatus.SKIPPED:
                st.markdown("**Email Draft & Mandatory Human Approval Gate**")
                st.caption(
                    f"Recipients (source: `{cm.recipients_source}`): "
                    f"TO=`{', '.join(cm.recipients_to) or 'Unconfigured'}` | "
                    f"CC=`{', '.join(cm.recipients_cc) or '-'}` | "
                    f"Attachments=`{len(cm.attachments)}` ({cm.total_attachment_mb:.2f} MB)"
                )
                ed_subj = st.text_input("Email Subject:", value=cm.subject, key=f"wf_subj_{cp_state.task_id}")
                ed_body = st.text_area("Email Body (review before sending):", value=cm.body_text, height=180, key=f"wf_body_{cp_state.task_id}")
                if cm.sent:
                    st.success(f"Email sent at {cm.sent_at} (Message-ID: `{cm.message_id}`) — {cm.provider_response}")
                else:
                    ap1, ap2 = st.columns([1.2, 2.5])
                    approver_name = ap1.text_input("Approved By:", value="", placeholder="Your name / designation", key=f"wf_ap_{cp_state.task_id}")
                    if ap2.button(
                        "Approve & Send Email (Authorized SMTP)",
                        key=f"btn_send_wf_{cp_state.task_id}",
                        disabled=not cm.recipients_to,
                        use_container_width=True,
                    ):
                        with st.spinner("Sending approved email..."):
                            cp_new, final_new = resume_billing_workflow(
                                cp_state.task_id,
                                output_dir=config.output_dir,
                                overrides={
                                    "approve_send_email": True,
                                    "approved_by": approver_name or "authorized_user",
                                    "email_subject_override": ed_subj,
                                    "email_body_override": ed_body,
                                },
                                config=config,
                            )
                        st.session_state["wf_state"] = cp_new
                        st.session_state["wf_final"] = final_new
                        st.rerun()
                    if not cm.recipients_to:
                        st.info("Configure `UPPCL_EMAIL_TO` (or `UPPCL_RECIPIENTS_FILE`) and `SMTP_HOST`/`SMTP_FROM` to enable sending.")
