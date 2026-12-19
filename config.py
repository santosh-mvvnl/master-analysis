r"""
Central Configuration Module for UPPCL Master Billing Analytics (Rule #9).

All paths, thresholds, database settings, mapping sheet names, and DISCOM prefix
rules are centralized here and can be overridden via environment variables or an
optional JSON config file (`MASTER_ANALYSIS_CONFIG`).
"""

from __future__ import annotations

import json
import os
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List


def _env_int(name: str, default: int) -> int:
    raw = os.getenv(name)
    if raw is None or not raw.strip():
        return default
    try:
        return int(raw.strip())
    except ValueError:
        return default


def _env_str(name: str, default: str) -> str:
    raw = os.getenv(name)
    return raw.strip() if raw and raw.strip() else default


def _default_threads() -> int:
    return max(1, os.cpu_count() or 4)


@dataclass(frozen=True)
class AppConfig:
    """Configuration container for paths, DuckDB tuning, and export thresholds."""

    base_dir: Path = field(default_factory=lambda: Path(__file__).resolve().parent)
    master_data_dir: str = field(
        default_factory=lambda: _env_str("MASTER_DATA_DIR", r"D:\Master Data\102026")
    )
    mapping_file_path: str = field(
        default_factory=lambda: _env_str(
            "MAPPING_FILE_PATH",
            r"D:\Division Name Mapping\UPPCL Division Code Mapping.xlsx",
        )
    )
    mapping_sheets: List[Dict[str, object]] = field(
        default_factory=lambda: [
            {
                "sheet_name": "Major Divisions",
                "code_col": "Div_Code",
                "division_col": "Division Name",
                "circle_col": "Circle Name",
                "zone_col": "Zone Name",
                "discom_col": "DISCOM",
                "district_col": "District",
            },
            {
                "sheet_name": "All Div as per Billed Oct-25",
                "code_col": "DIV_CODE",
                "division_col": "DIV_NAME",
                "circle_col": "CIRCLE_NAME",
                "zone_col": "ZONE_NAME",
                "discom_col": "DISCOM",
                "district_col": None,
            },
        ]
    )
    output_dir: str = field(
        default_factory=lambda: _env_str(
            "MASTER_OUTPUT_DIR",
            str(Path(__file__).resolve().parent / "output"),
        )
    )
    cache_dir: str = field(
        default_factory=lambda: _env_str(
            "MASTER_CACHE_DIR",
            str(Path(__file__).resolve().parent / "cache"),
        )
    )
    log_file_path: str = field(
        default_factory=lambda: _env_str(
            "MASTER_LOG_FILE",
            str(Path(__file__).resolve().parent / "output" / "master_analysis.log"),
        )
    )
    file_glob_pattern: str = field(
        default_factory=lambda: _env_str("MASTER_FILE_GLOB", "*/*.csv.gz")
    )
    billing_period_label: str = field(
        default_factory=lambda: _env_str("BILLING_PERIOD_LABEL", "October 2026")
    )

    # DuckDB settings (Rule #14)
    duckdb_threads: int = field(
        default_factory=lambda: _env_int("DUCKDB_THREADS", _default_threads())
    )
    duckdb_memory_limit: str = field(
        default_factory=lambda: _env_str("DUCKDB_MEMORY_LIMIT", "12GB")
    )
    duckdb_cache_filename: str = field(
        default_factory=lambda: _env_str("DUCKDB_CACHE_FILE", "master_cache.duckdb")
    )

    # Missing-value display token (Rule #4 — zero synthetic placeholders)
    missing_value_label: str = "-"

    # High-performance export thresholds (Rule #13.9)
    auto_excel_max_rows: int = field(
        default_factory=lambda: _env_int("AUTO_EXCEL_MAX_ROWS", 100_000)
    )
    auto_excel_max_cells: int = field(
        default_factory=lambda: _env_int("AUTO_EXCEL_MAX_CELLS", 5_000_000)
    )
    styled_excel_max_rows: int = field(
        default_factory=lambda: _env_int("STYLED_EXCEL_MAX_ROWS", 10_000)
    )
    excel_hard_max_rows: int = 1_048_575  # excluding header row
    stream_batch_size: int = field(
        default_factory=lambda: _env_int("STREAM_BATCH_SIZE", 10_000)
    )
    stream_progress_every: int = field(
        default_factory=lambda: _env_int("STREAM_PROGRESS_EVERY", 50_000)
    )

    # Portal UI limits & defaults
    preview_file_count: int = field(
        default_factory=lambda: _env_int("PREVIEW_FILE_COUNT", 5)
    )
    max_filter_distinct_values: int = field(
        default_factory=lambda: _env_int("MAX_FILTER_DISTINCT_VALUES", 1_000)
    )
    inline_detail_download_max_rows: int = field(
        default_factory=lambda: _env_int("INLINE_DETAIL_DOWNLOAD_MAX_ROWS", 200_000)
    )
    max_chart_groups: int = field(
        default_factory=lambda: _env_int("MAX_CHART_GROUPS", 20)
    )
    discom_prefix_map: Dict[str, str] = field(
        default_factory=lambda: {
            "DIV1": "PVVNL",
            "DIV2": "DVVNL",
            "DIV3": "MVVNL",
            "DIV4": "PuVVNL",
            "DIV5": "KESCO",
        }
    )

    @property
    def duckdb_cache_path(self) -> Path:
        return Path(self.cache_dir) / self.duckdb_cache_filename


def load_config(config_path: str | None = None) -> AppConfig:
    """Loads AppConfig with optional JSON override file (via arg or MASTER_ANALYSIS_CONFIG)."""
    base = AppConfig()
    json_path = config_path or os.getenv("MASTER_ANALYSIS_CONFIG")
    if not json_path or not os.path.exists(json_path):
        return base
    with open(json_path, "r", encoding="utf-8") as fh:
        overrides = json.load(fh)
    valid_fields = {f_name: overrides[f_name] for f_name in overrides if hasattr(base, f_name)}
    return AppConfig(**{**base.__dict__, **valid_fields})


CONFIG = load_config()
