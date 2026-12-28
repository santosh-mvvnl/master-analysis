r"""
Configurable UPPCL Billing Business Rules (Rules #4 & #9).

All eligibility definitions, date-matching columns, energy/revenue columns,
abnormal consumption bounds, tariff grouping prefixes, and workflow retry
limits are centralized here and overridable via environment variables or JSON.
"""

from __future__ import annotations

import os
from dataclasses import dataclass, field
from typing import Tuple


def _env_str(name: str, default: str) -> str:
    raw = os.getenv(name)
    return raw.strip() if raw and raw.strip() else default


def _env_float(name: str, default: float) -> float:
    raw = os.getenv(name)
    if not raw or not raw.strip():
        return default
    try:
        return float(raw.strip())
    except ValueError:
        return default


def _env_int(name: str, default: int) -> int:
    raw = os.getenv(name)
    if not raw or not raw.strip():
        return default
    try:
        return int(raw.strip())
    except ValueError:
        return default


def _env_csv_tuple(name: str, default: Tuple[str, ...]) -> Tuple[str, ...]:
    raw = os.getenv(name)
    if raw is None or not raw.strip():
        return default
    items = tuple(p.strip() for p in raw.split(",") if p.strip())
    return items if items else default


@dataclass(frozen=True)
class BillingBusinessRules:
    """Authoritative, configurable billing KPI rules (zero hard-coded estimates)."""

    # Consumer eligibility filters (applied to compute Eligible Consumers)
    eligible_opr_flags: Tuple[str, ...] = field(
        default_factory=lambda: _env_csv_tuple("ELIGIBLE_OPR_FLAGS", ("Y",))
    )
    eligible_con_statuses: Tuple[str, ...] = field(
        default_factory=lambda: _env_csv_tuple("ELIGIBLE_CON_STATUSES", ())
    )

    # Core billing & consumption column mappings (verified against actual schema)
    account_id_column: str = field(
        default_factory=lambda: _env_str("ACCOUNT_ID_COLUMN", "ACCT_ID")
    )
    last_bill_date_column: str = field(
        default_factory=lambda: _env_str("LAST_BILL_DATE_COLUMN", "LAST_BILL_DATE")
    )
    primary_units_column: str = field(
        default_factory=lambda: _env_str("PRIMARY_UNITS_COLUMN", "CONSUMPTION_CURR_MNTH")
    )
    secondary_units_column: str = field(
        default_factory=lambda: _env_str("SECONDARY_UNITS_COLUMN", "CONSUMPTION_KWH")
    )
    assessment_column: str = field(
        default_factory=lambda: _env_str("ASSESSMENT_COLUMN", "CURRENT_ASSESSMENT")
    )
    ca_ex_subs_column: str = field(
        default_factory=lambda: _env_str("CA_EX_SUBS_COLUMN", "CA_EX_SUBS")
    )
    billed_amount_column: str = field(
        default_factory=lambda: _env_str("BILLED_AMOUNT_COLUMN", "BILLED_AMOUNT")
    )
    outstanding_column: str = field(
        default_factory=lambda: _env_str("OUTSTANDING_COLUMN", "TOTAL_OUTSTANDING")
    )
    paid_amount_column: str = field(
        default_factory=lambda: _env_str("PAID_AMOUNT_COLUMN", "TOTAL_PAY_AMT")
    )

    # Abnormal consumption bounds & MoM significance threshold
    negative_consumption_threshold: float = 0.0
    abnormal_consumption_high_threshold: float = field(
        default_factory=lambda: _env_float("ABNORMAL_UNITS_HIGH", 1_000_000.0)
    )
    significant_mom_pct_threshold: float = field(
        default_factory=lambda: _env_float("MOM_SIGNIFICANT_PCT", 10.0)
    )

    # Expected DISCOM coverage (all 5 UPPCL DISCOMs)
    expected_discoms: Tuple[str, ...] = field(
        default_factory=lambda: _env_csv_tuple(
            "EXPECTED_DISCOMS", ("DVVNL", "KESCO", "MVVNL", "PuVVNL", "PVVNL")
        )
    )

    # Supported source file extensions
    supported_source_extensions: Tuple[str, ...] = (".csv.gz", ".parquet", ".csv", ".xlsx")

    # Mandatory columns checked in Stage 2 validation
    mandatory_columns: Tuple[str, ...] = (
        "ACCT_ID",
        "DIV_CODE",
        "LAST_BILL_DATE",
        "OPR_FLG",
        "SUPPLY_TYPE",
        "CONSUMPTION_CURR_MNTH",
        "CURRENT_ASSESSMENT",
        "CA_EX_SUBS",
        "TOTAL_OUTSTANDING",
    )

    # Recommended classification columns (warned if absent, non-fatal)
    recommended_columns: Tuple[str, ...] = (
        "CMPRESYS_CODE",
        "BILLED_AMOUNT",
        "TOTAL_PAY_AMT",
        "CON_STATUS",
        "BILL_CYC_CD",
        "METER_STATUS",
    )

    # Tariff groupings referenced in UPPCL Supply Type analysis
    lmv_categories: Tuple[str, ...] = tuple(f"LMV-{i}" for i in range(1, 12))
    hv_categories: Tuple[str, ...] = tuple(f"HV-{i}" for i in range(1, 5))

    # Workflow retry & email attachment caps
    max_stage_retries: int = field(default_factory=lambda: _env_int("WORKFLOW_MAX_RETRIES", 1))
    max_email_attachment_mb: float = field(
        default_factory=lambda: _env_float("EMAIL_MAX_ATTACHMENT_MB", 20.0)
    )
    max_exception_export_rows: int = field(
        default_factory=lambda: _env_int("MAX_EXCEPTION_EXPORT_ROWS", 100_000)
    )

    def definitions_summary(self, period_token: str = "") -> dict:
        """Returns transparent calculation definitions embedded in Export Audit & Executive Summary."""
        return {
            "Total Consumers": f"COUNT(DISTINCT {self.account_id_column}) excluding blanks/nulls (duplicate rows reported separately)",
            "Eligible Consumers": (
                f"Records with UPPER(TRIM(OPR_FLG)) IN {list(self.eligible_opr_flags)}"
                + (f" AND UPPER(TRIM(CON_STATUS)) IN {list(self.eligible_con_statuses)}" if self.eligible_con_statuses else "")
            ),
            "Billed Consumers": (
                f"Eligible consumers whose {self.last_bill_date_column} matches active month token "
                f"'{period_token}'" if period_token else f"Eligible consumers with non-empty valid {self.last_bill_date_column}"
            ),
            "Unbilled Consumers": "Eligible Consumers minus Billed Consumers",
            "Billing %": "(Billed Consumers / Eligible Consumers) * 100",
            "Units Sold": f"SUM(TRY_CAST({self.primary_units_column} AS DOUBLE))",
            "Abnormal Consumption": f"Units < {self.negative_consumption_threshold:g} or Units > {self.abnormal_consumption_high_threshold:,.0f}",
            "Assessment / Revenue": f"{self.assessment_column}, {self.ca_ex_subs_column}, {self.billed_amount_column}, {self.outstanding_column}, {self.paid_amount_column}",
            "Collection Efficiency %": f"(SUM({self.paid_amount_column}) / SUM({self.billed_amount_column})) * 100",
            "MoM Significance Threshold %": self.significant_mom_pct_threshold,
        }


BUSINESS_RULES = BillingBusinessRules()
