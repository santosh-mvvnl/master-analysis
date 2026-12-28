r"""
Stage 3 — Deterministic DuckDB Analytics & KPI Calculation (`AnalyticsResult`).

All KPI figures are computed strictly through logged, reproducible DuckDB SQL
driven by `config_modules/business_rules.py` — ZERO AI-estimated values.
"""

from __future__ import annotations

from typing import Any, Dict, List, Optional, Sequence, Tuple

import duckdb
import pandas as pd

from config import CONFIG, AppConfig
from config_modules.business_rules import BUSINESS_RULES, BillingBusinessRules
from duckdb_pivot_engine import (
    escape_sql_literal,
    format_in,
    quote_ident,
    verify_count_parity,
)
from models.result_models import AnalyticsResult, ProcessingResult, SourceInventory
from models.task_models import StageStatus
from pipeline.stage_processing import open_processed_duckdb_session
from pathlib import Path


def _build_kpi_expressions(
    cols_upper: Dict[str, str],
    period_token: str,
    rules: BillingBusinessRules,
) -> Dict[str, str]:
    """Constructs safe, parameterized SQL expressions using only columns present in schema."""
    acct = quote_ident(cols_upper[rules.account_id_column.upper()]) if rules.account_id_column.upper() in cols_upper else None
    opr = quote_ident(cols_upper["OPR_FLG"]) if "OPR_FLG" in cols_upper else None
    con_st = quote_ident(cols_upper["CON_STATUS"]) if "CON_STATUS" in cols_upper else None
    lbd = quote_ident(cols_upper[rules.last_bill_date_column.upper()]) if rules.last_bill_date_column.upper() in cols_upper else None
    units = quote_ident(cols_upper[rules.primary_units_column.upper()]) if rules.primary_units_column.upper() in cols_upper else None
    assess = quote_ident(cols_upper[rules.assessment_column.upper()]) if rules.assessment_column.upper() in cols_upper else None
    ca_ex = quote_ident(cols_upper[rules.ca_ex_subs_column.upper()]) if rules.ca_ex_subs_column.upper() in cols_upper else None
    billed_amt = quote_ident(cols_upper[rules.billed_amount_column.upper()]) if rules.billed_amount_column.upper() in cols_upper else None
    outst = quote_ident(cols_upper[rules.outstanding_column.upper()]) if rules.outstanding_column.upper() in cols_upper else None
    paid = quote_ident(cols_upper[rules.paid_amount_column.upper()]) if rules.paid_amount_column.upper() in cols_upper else None

    elig_parts: List[str] = []
    if opr and rules.eligible_opr_flags:
        vals = ", ".join(escape_sql_literal(v.upper()) for v in rules.eligible_opr_flags)
        elig_parts.append(f"UPPER(TRIM(CAST({opr} AS VARCHAR))) IN ({vals})")
    if con_st and rules.eligible_con_statuses:
        vals = ", ".join(escape_sql_literal(v.upper()) for v in rules.eligible_con_statuses)
        elig_parts.append(f"UPPER(TRIM(CAST({con_st} AS VARCHAR))) IN ({vals})")
    elig_cond = " AND ".join(elig_parts) if elig_parts else "TRUE"

    if lbd:
        if period_token:
            tok_lit = escape_sql_literal(f"%{period_token.upper()}%")
            billed_flag = f"(UPPER(TRIM(CAST({lbd} AS VARCHAR))) LIKE {tok_lit})"
        else:
            billed_flag = f"(NULLIF(TRIM(CAST({lbd} AS VARCHAR)), '') IS NOT NULL)"
    else:
        billed_flag = "FALSE"

    u_num = f"TRY_CAST(NULLIF(TRIM(CAST({units} AS VARCHAR)), '') AS DOUBLE)" if units else "NULL::DOUBLE"
    neg_thr = float(rules.negative_consumption_threshold)
    hi_thr = float(rules.abnormal_consumption_high_threshold)

    return {
        "total_rows": "COUNT(*)",
        "distinct_consumers": f"COUNT(DISTINCT NULLIF(TRIM(CAST({acct} AS VARCHAR)), ''))" if acct else "COUNT(*)",
        "eligible_consumers": f"SUM(CASE WHEN {elig_cond} THEN 1 ELSE 0 END)",
        "billed_consumers": f"SUM(CASE WHEN ({elig_cond}) AND ({billed_flag}) THEN 1 ELSE 0 END)",
        "units_sold": f"COALESCE(SUM({u_num}), 0)" if units else "0::DOUBLE",
        "zero_units": f"SUM(CASE WHEN {u_num} = 0 THEN 1 ELSE 0 END)" if units else "0",
        "null_units": f"SUM(CASE WHEN {u_num} IS NULL THEN 1 ELSE 0 END)" if units else "0",
        "neg_units": f"SUM(CASE WHEN {u_num} < {neg_thr:g} THEN 1 ELSE 0 END)" if units else "0",
        "abnormal_units": f"SUM(CASE WHEN {u_num} < {neg_thr:g} OR {u_num} > {hi_thr:g} THEN 1 ELSE 0 END)" if units else "0",
        "current_assessment": f"COALESCE(SUM(TRY_CAST({assess} AS DOUBLE)), 0)" if assess else "0::DOUBLE",
        "ca_ex_subs": f"COALESCE(SUM(TRY_CAST({ca_ex} AS DOUBLE)), 0)" if ca_ex else "0::DOUBLE",
        "billed_amount": f"COALESCE(SUM(TRY_CAST({billed_amt} AS DOUBLE)), 0)" if billed_amt else "0::DOUBLE",
        "total_outstanding": f"COALESCE(SUM(TRY_CAST({outst} AS DOUBLE)), 0)" if outst else "0::DOUBLE",
        "total_paid": f"COALESCE(SUM(TRY_CAST({paid} AS DOUBLE)), 0)" if paid else "0::DOUBLE",
    }


def _enrich_kpis(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return df
    out = df.copy()
    for col in ("Total Rows", "Total Consumers", "Eligible Consumers", "Billed Consumers", "Zero Units Count", "Null Units Count", "Negative Units Count", "Abnormal Units Count"):
        if col in out.columns:
            out[col] = pd.to_numeric(out[col], errors="coerce").fillna(0).astype("int64")
    if "Eligible Consumers" in out.columns and "Billed Consumers" in out.columns:
        out["Unbilled Consumers"] = (out["Eligible Consumers"] - out["Billed Consumers"]).astype("int64")
        out["Billing %"] = (
            out["Billed Consumers"] / out["Eligible Consumers"].replace(0, pd.NA) * 100.0
        ).astype("Float64").round(2)
    if "Units Sold" in out.columns and "Billed Consumers" in out.columns:
        out["Avg Units per Billed"] = (
            pd.to_numeric(out["Units Sold"], errors="coerce") / out["Billed Consumers"].replace(0, pd.NA)
        ).astype("Float64").round(2)
    if "Total Paid (INR)" in out.columns and "Billed Amount (INR)" in out.columns:
        out["Collection Efficiency (%)"] = (
            pd.to_numeric(out["Total Paid (INR)"], errors="coerce")
            / pd.to_numeric(out["Billed Amount (INR)"], errors="coerce").replace(0, pd.NA)
            * 100.0
        ).astype("Float64").round(2)
    if "Total Outstanding (INR)" in out.columns and "Total Consumers" in out.columns:
        out["Avg Dues per Consumer (INR)"] = (
            pd.to_numeric(out["Total Outstanding (INR)"], errors="coerce")
            / out["Total Consumers"].replace(0, pd.NA)
        ).astype("Float64").round(2)
    return out


def _group_summary_sql(
    dim_cols: Sequence[str],
    exprs: Dict[str, str],
    table_name: str = "master_data",
) -> str:
    dims_sql = ", ".join(quote_ident(c) for c in dim_cols)
    select_parts = [f"{quote_ident(c)}" for c in dim_cols] + [
        f'{exprs["total_rows"]} AS "Total Rows"',
        f'{exprs["distinct_consumers"]} AS "Total Consumers"',
        f'{exprs["eligible_consumers"]} AS "Eligible Consumers"',
        f'{exprs["billed_consumers"]} AS "Billed Consumers"',
        f'{exprs["units_sold"]} AS "Units Sold"',
        f'{exprs["zero_units"]} AS "Zero Units Count"',
        f'{exprs["null_units"]} AS "Null Units Count"',
        f'{exprs["neg_units"]} AS "Negative Units Count"',
        f'{exprs["abnormal_units"]} AS "Abnormal Units Count"',
        f'{exprs["current_assessment"]} AS "CURRENT_ASSESSMENT (INR)"',
        f'{exprs["ca_ex_subs"]} AS "CA_EX_SUBS (INR)"',
        f'{exprs["billed_amount"]} AS "Billed Amount (INR)"',
        f'{exprs["total_paid"]} AS "Total Paid (INR)"',
        f'{exprs["total_outstanding"]} AS "Total Outstanding (INR)"',
    ]
    return (
        f"SELECT {', '.join(select_parts)} FROM {table_name} "
        f"GROUP BY {dims_sql} ORDER BY {dims_sql}"
    )


def _df_records_clean(df: pd.DataFrame) -> List[Dict[str, Any]]:
    if df is None or df.empty:
        return []
    recs: List[Dict[str, Any]] = []
    for row in df.to_dict(orient="records"):
        clean: Dict[str, Any] = {}
        for k, v in row.items():
            if pd.isna(v):
                clean[str(k)] = "-"
            elif hasattr(v, "item"):
                clean[str(k)] = v.item()
            else:
                clean[str(k)] = v
        recs.append(clean)
    return recs


def _run_mom_expanded(
    con: duckdb.DuckDBPyConnection,
    prev_files: Sequence[str],
    cols_upper: Dict[str, str],
    period_token: str,
    prev_period_token: str,
    rules: BillingBusinessRules,
    config: AppConfig,
) -> Tuple[pd.DataFrame, pd.DataFrame, List[str]]:
    """Computes authentic MoM delta across Consumers, Billed, Billing %, Units, Assessment, Paid & Outstanding."""
    from duckdb_pivot_engine import _build_files_from_clause

    from_prev = _build_files_from_clause(prev_files, needs_admin_join=True, union_by_name=False)
    try:
        prev_desc = con.execute(f"DESCRIBE SELECT * {from_prev} LIMIT 0").fetchall()
    except Exception:
        from_prev = _build_files_from_clause(prev_files, needs_admin_join=True, union_by_name=True)
        prev_desc = con.execute(f"DESCRIBE SELECT * {from_prev} LIMIT 0").fetchall()
    prev_cols_up = {str(r[0]).upper(): str(r[0]) for r in prev_desc}
    div_expr_prev = (
        f'COALESCE(NULLIF(TRIM(m."DISCOM"), \'\'), {escape_sql_literal(config.missing_value_label)})'
    )
    con.execute(
        f'CREATE OR REPLACE VIEW prev_master_data AS '
        f'SELECT {div_expr_prev} AS "DISCOM", '
        f'COALESCE(NULLIF(TRIM(m."DIVISION_NAME"), \'\'), UPPER(TRIM(CAST(d."DIV_CODE" AS VARCHAR))), {escape_sql_literal(config.missing_value_label)}) AS "DIVISION_NAME", '
        f'd.* {from_prev}'
    )

    curr_exprs = _build_kpi_expressions(cols_upper, period_token, rules)
    prev_exprs = _build_kpi_expressions(prev_cols_up, prev_period_token, rules)

    def _agg(tbl: str, ex: Dict[str, str], dims: Sequence[str], sfx: str) -> pd.DataFrame:
        df = _enrich_kpis(con.execute(_group_summary_sql(dims, ex, table_name=tbl)).df())
        rename_map = {c: f"{c}_{sfx}" for c in df.columns if c not in dims}
        return df.rename(columns=rename_map)

    discom_m = pd.merge(
        _agg("master_data", curr_exprs, ["DISCOM"], "Curr"),
        _agg("prev_master_data", prev_exprs, ["DISCOM"], "Prev"),
        on="DISCOM",
        how="outer",
    )
    alerts: List[str] = []
    for base in ("Total Consumers", "Billed Consumers", "Billing %", "Units Sold", "CURRENT_ASSESSMENT (INR)", "Total Paid (INR)", "Total Outstanding (INR)"):
        cc, pc = f"{base}_Curr", f"{base}_Prev"
        if cc in discom_m.columns and pc in discom_m.columns:
            c_num = pd.to_numeric(discom_m[cc], errors="coerce").fillna(0.0)
            p_num = pd.to_numeric(discom_m[pc], errors="coerce").fillna(0.0)
            discom_m[f"{base}_Diff"] = (c_num - p_num).round(2)
            discom_m[f"{base}_Pct_Chg"] = (
                (c_num - p_num) / p_num.replace(0, pd.NA) * 100.0
            ).astype("Float64").round(2)
            big = discom_m[discom_m[f"{base}_Pct_Chg"].abs() >= rules.significant_mom_pct_threshold]
            for _, br in big.iterrows():
                alerts.append(
                    f"Significant MoM variation in {br['DISCOM']} for {base}: {br[f'{base}_Pct_Chg']}%"
                )

    div_m = pd.merge(
        _agg("master_data", curr_exprs, ["DISCOM", "DIVISION_NAME"], "Curr"),
        _agg("prev_master_data", prev_exprs, ["DISCOM", "DIVISION_NAME"], "Prev"),
        on=["DISCOM", "DIVISION_NAME"],
        how="outer",
    )
    declining = pd.DataFrame()
    if "Billing %_Curr" in div_m.columns and "Billing %_Prev" in div_m.columns:
        div_m["Billing %_Diff"] = (
            pd.to_numeric(div_m["Billing %_Curr"], errors="coerce")
            - pd.to_numeric(div_m["Billing %_Prev"], errors="coerce")
        ).round(2)
        declining = (
            div_m[div_m["Billing %_Diff"] < 0]
            .sort_values(by="Billing %_Diff", ascending=True)
            .reset_index(drop=True)
        )
    keep_cols = [c for c in (
        "DISCOM", "Total Consumers_Prev", "Total Consumers_Curr", "Total Consumers_Pct_Chg",
        "Billed Consumers_Prev", "Billed Consumers_Curr", "Billed Consumers_Pct_Chg",
        "Billing %_Prev", "Billing %_Curr", "Billing %_Diff",
        "Units Sold_Prev", "Units Sold_Curr", "Units Sold_Pct_Chg",
        "CURRENT_ASSESSMENT (INR)_Prev", "CURRENT_ASSESSMENT (INR)_Curr", "CURRENT_ASSESSMENT (INR)_Pct_Chg",
        "Total Outstanding (INR)_Prev", "Total Outstanding (INR)_Curr", "Total Outstanding (INR)_Pct_Chg",
    ) if c in discom_m.columns]
    decl_cols = [c for c in (
        "DISCOM", "DIVISION_NAME", "Eligible Consumers_Prev", "Eligible Consumers_Curr",
        "Billed Consumers_Prev", "Billed Consumers_Curr", "Billing %_Prev", "Billing %_Curr", "Billing %_Diff",
    ) if c in declining.columns]
    return discom_m[keep_cols] if keep_cols else discom_m, declining[decl_cols] if decl_cols else declining, alerts


def run_stage_analytics(
    inventory: SourceInventory,
    processing: ProcessingResult,
    staging_dir: Path,
    prev_period_token: str = "",
    config: AppConfig = CONFIG,
    rules: BillingBusinessRules = BUSINESS_RULES,
) -> AnalyticsResult:
    """Executes Stage 3 deterministic SQL analytics and parity verification."""
    res = AnalyticsResult(
        billing_period_label=inventory.billing_period_label,
        period_token=inventory.period_token,
        definitions=rules.definitions_summary(inventory.period_token),
    )
    con: Optional[duckdb.DuckDBPyConnection] = None
    try:
        con, _active, prev_active, _mapped, avail_cols, _skipped = open_processed_duckdb_session(
            inventory, staging_dir=staging_dir, config=config
        )
        cols_upper = {c.upper(): c for c in avail_cols}
        exprs = _build_kpi_expressions(cols_upper, inventory.period_token, rules)

        # Overall Executive KPIs
        exec_sql = (
            f'SELECT {exprs["total_rows"]} AS "Total Rows", '
            f'{exprs["distinct_consumers"]} AS "Total Consumers", '
            f'{exprs["eligible_consumers"]} AS "Eligible Consumers", '
            f'{exprs["billed_consumers"]} AS "Billed Consumers", '
            f'{exprs["units_sold"]} AS "Units Sold", '
            f'{exprs["zero_units"]} AS "Zero Units Count", '
            f'{exprs["null_units"]} AS "Null Units Count", '
            f'{exprs["neg_units"]} AS "Negative Units Count", '
            f'{exprs["abnormal_units"]} AS "Abnormal Units Count", '
            f'{exprs["current_assessment"]} AS "CURRENT_ASSESSMENT (INR)", '
            f'{exprs["ca_ex_subs"]} AS "CA_EX_SUBS (INR)", '
            f'{exprs["billed_amount"]} AS "Billed Amount (INR)", '
            f'{exprs["total_paid"]} AS "Total Paid (INR)", '
            f'{exprs["total_outstanding"]} AS "Total Outstanding (INR)" '
            f"FROM master_data"
        )
        res.sql_audit_log["executive_kpis"] = exec_sql
        exec_df = _enrich_kpis(con.execute(exec_sql).df())
        er = exec_df.iloc[0].to_dict() if not exec_df.empty else {}

        res.zero_consumption_count = int(er.get("Zero Units Count", 0) or 0)
        res.null_consumption_count = int(er.get("Null Units Count", 0) or 0)
        res.negative_consumption_count = int(er.get("Negative Units Count", 0) or 0)
        res.abnormal_consumption_count = int(er.get("Abnormal Units Count", 0) or 0)

        res.executive_kpis = {
            "Reporting Period": inventory.billing_period_label or "-",
            "Total Source Rows": format_in(er.get("Total Rows", 0)),
            "Total Distinct Consumers": format_in(er.get("Total Consumers", 0)),
            "Duplicate ACCT_ID Rows": format_in(processing.duplicate_acct_count),
            "Eligible Consumers": format_in(er.get("Eligible Consumers", 0)),
            "Billed Consumers": format_in(er.get("Billed Consumers", 0)),
            "Unbilled Consumers": format_in(er.get("Unbilled Consumers", 0)),
            "Billing %": "-" if pd.isna(er.get("Billing %")) else f"{float(er['Billing %']):.2f}%",
            "Total Units Sold": format_in(er.get("Units Sold", 0), 2),
            "Avg Units per Billed": "-" if pd.isna(er.get("Avg Units per Billed")) else format_in(er["Avg Units per Billed"], 2),
            "Zero Consumption Count": format_in(res.zero_consumption_count),
            "Null Consumption Count": format_in(res.null_consumption_count),
            "Negative Consumption Count": format_in(res.negative_consumption_count),
            "Abnormal Consumption Count": format_in(res.abnormal_consumption_count),
            "Total CURRENT_ASSESSMENT (INR)": format_in(er.get("CURRENT_ASSESSMENT (INR)", 0), 2),
            "Total CA_EX_SUBS (INR)": format_in(er.get("CA_EX_SUBS (INR)", 0), 2),
            "Total Billed Amount (INR)": format_in(er.get("Billed Amount (INR)", 0), 2),
            "Total Paid Amount (INR)": format_in(er.get("Total Paid (INR)", 0), 2),
            "Total Outstanding (INR)": format_in(er.get("Total Outstanding (INR)", 0), 2),
            "Collection Efficiency (%)": "-" if pd.isna(er.get("Collection Efficiency (%)")) else f"{float(er['Collection Efficiency (%)']):.2f}",
        }

        # DISCOM-wise Summary
        discom_sql = _group_summary_sql(["DISCOM"], exprs)
        res.sql_audit_log["discom_summary"] = discom_sql
        discom_df = _enrich_kpis(con.execute(discom_sql).df())
        res.discom_summary_records = _df_records_clean(discom_df)

        # Division-wise Summary
        div_dims = [c for c in ("DISCOM", "DIV_CODE", "DIVISION_NAME") if c in cols_upper or c in ("DISCOM", "DIVISION_NAME")]
        div_sql = _group_summary_sql(div_dims, exprs)
        res.sql_audit_log["division_summary"] = div_sql
        div_df = _enrich_kpis(con.execute(div_sql).df())
        res.division_summary_records = _df_records_clean(div_df)

        # Supply Type Analysis (LMV-1..11, HV-1..4 & any authentic values present)
        if "SUPPLY_TYPE" in cols_upper:
            st_sql = _group_summary_sql(["DISCOM", "SUPPLY_TYPE"], exprs)
            res.sql_audit_log["supply_type_summary"] = st_sql
            res.supply_type_records = _df_records_clean(_enrich_kpis(con.execute(st_sql).df()))

        # OPR_FLG breakdown
        if "OPR_FLG" in cols_upper:
            opr_sql = _group_summary_sql(["DISCOM", "OPR_FLG"], exprs)
            res.sql_audit_log["opr_flg_summary"] = opr_sql
            res.opr_flg_records = _df_records_clean(_enrich_kpis(con.execute(opr_sql).df()))

        # Focused thematic slices for dedicated Excel sheets
        cons_cols = [c for c in ("DISCOM", "Total Rows", "Total Consumers", "Eligible Consumers", "Billed Consumers", "Unbilled Consumers", "Billing %") if c in discom_df.columns]
        en_cols = [c for c in ("DISCOM", "Billed Consumers", "Units Sold", "Avg Units per Billed", "Zero Units Count", "Null Units Count", "Negative Units Count", "Abnormal Units Count") if c in discom_df.columns]
        rev_cols = [c for c in ("DISCOM", "CURRENT_ASSESSMENT (INR)", "CA_EX_SUBS (INR)", "Billed Amount (INR)", "Total Paid (INR)", "Total Outstanding (INR)", "Collection Efficiency (%)", "Avg Dues per Consumer (INR)") if c in discom_df.columns]
        res.consumer_stats_records = _df_records_clean(discom_df[cons_cols]) if cons_cols else []
        res.energy_stats_records = _df_records_clean(discom_df[en_cols]) if en_cols else []
        res.revenue_stats_records = _df_records_clean(discom_df[rev_cols]) if rev_cols else []

        # Strict Rule #6 parity: sum of DISCOM Total Rows == Stage 2 view_row_count
        sum_discom_rows = int(discom_df["Total Rows"].sum()) if "Total Rows" in discom_df.columns else 0
        p_ok, p_msg = verify_count_parity(processing.view_row_count, sum_discom_rows, label="DISCOM Summary vs master_data")
        if not p_ok:
            res.warnings.append(p_msg)

        # Optional MoM comparison
        if prev_active:
            mom_df, decl_df, mom_alerts = _run_mom_expanded(
                con=con,
                prev_files=prev_active,
                cols_upper=cols_upper,
                period_token=inventory.period_token,
                prev_period_token=prev_period_token,
                rules=rules,
                config=config,
            )
            res.has_mom_comparison = True
            res.mom_comparison_records = _df_records_clean(mom_df)
            res.declining_divisions_records = _df_records_clean(decl_df)
            res.warnings.extend(mom_alerts)

        # Key factual observations (always computed deterministically first; AI may polish prose in Stage 5)
        if res.negative_consumption_count > 0:
            res.warnings.append(f"Found {format_in(res.negative_consumption_count)} record(s) with negative consumption.")
        if res.abnormal_consumption_count > res.negative_consumption_count:
            res.warnings.append(
                f"Found {format_in(res.abnormal_consumption_count)} record(s) outside abnormal consumption thresholds."
            )
        res.observations = [
            f"Total distinct consumers: {res.executive_kpis['Total Distinct Consumers']} | Eligible: {res.executive_kpis['Eligible Consumers']} | Billed: {res.executive_kpis['Billed Consumers']} ({res.executive_kpis['Billing %']}).",
            f"Units sold ({rules.primary_units_column}): {res.executive_kpis['Total Units Sold']} | Zero: {res.executive_kpis['Zero Consumption Count']} | Null: {res.executive_kpis['Null Consumption Count']} | Negative: {res.executive_kpis['Negative Consumption Count']}.",
            f"CURRENT_ASSESSMENT: INR {res.executive_kpis['Total CURRENT_ASSESSMENT (INR)']} | CA_EX_SUBS: INR {res.executive_kpis['Total CA_EX_SUBS (INR)']} | Outstanding: INR {res.executive_kpis['Total Outstanding (INR)']}.",
        ]
        res.validation_results = {
            "discom_row_parity_ok": p_ok,
            "discom_row_parity_message": p_msg,
            "discom_count": len(res.discom_summary_records),
            "division_count": len(res.division_summary_records),
            "has_mom_comparison": res.has_mom_comparison,
            "declining_divisions_count": len(res.declining_divisions_records),
        }
        res.status = StageStatus.COMPLETED
        return res
    except Exception as exc:
        res.status = StageStatus.FAILED
        res.errors.append(f"Stage 3 Analytics failed: {exc}")
        return res
    finally:
        if con is not None:
            con.close()
