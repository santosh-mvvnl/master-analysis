r"""
Central Configuration & Dynamic System Resource Sizing (Rule #9).

All paths, thresholds, database settings, mapping sheet names, and DISCOM prefix
rules are centralized here and can be overridden via environment variables or an
optional JSON config file (`MASTER_ANALYSIS_CONFIG`).

DuckDB memory limit, worker threads, temp spill cap, and file-batch target are
computed dynamically from the host machine's actual RAM, CPU cores, and free
disk space — never hard-coded to one computer's hardware.
"""

from __future__ import annotations

import ctypes
import json
import os
import shutil
import sys
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional, Tuple


def _env_int(name: str, default: int) -> int:
    raw = os.getenv(name)
    if raw is None or not raw.strip():
        return default
    try:
        return int(raw.strip())
    except ValueError:
        return default


def _env_bool(name: str, default: bool) -> bool:
    raw = os.getenv(name)
    if raw is None or not raw.strip():
        return default
    return raw.strip().lower() in {"1", "true", "yes", "y", "on"}


def _env_float_tuple(name: str, default: Tuple[float, ...]) -> Tuple[float, ...]:
    raw = os.getenv(name)
    if raw is None or not raw.strip():
        return default
    vals: List[float] = []
    for part in raw.split(","):
        p = part.strip()
        if not p:
            continue
        try:
            vals.append(float(p))
        except ValueError:
            return default
    return tuple(sorted(vals)) if vals else default


def _env_str(name: str, default: str) -> str:
    raw = os.getenv(name)
    return raw.strip() if raw and raw.strip() else default


def _detect_ram_bytes() -> Tuple[int, int]:
    """
    Returns `(total_bytes, available_bytes)` on Windows, Linux, or macOS.
    Uses `psutil` when installed; otherwise falls back to OS stdlib APIs.
    """
    try:
        import psutil  # type: ignore

        vm = psutil.virtual_memory()
        return int(vm.total), int(vm.available)
    except Exception:
        pass

    # Windows stdlib fallback via GlobalMemoryStatusEx
    if sys.platform == "win32":
        try:
            class _MEMORYSTATUSEX(ctypes.Structure):
                _fields_ = [
                    ("dwLength", ctypes.c_ulong),
                    ("dwMemoryLoad", ctypes.c_ulong),
                    ("ullTotalPhys", ctypes.c_ulonglong),
                    ("ullAvailPhys", ctypes.c_ulonglong),
                    ("ullTotalPageFile", ctypes.c_ulonglong),
                    ("ullAvailPageFile", ctypes.c_ulonglong),
                    ("ullTotalVirtual", ctypes.c_ulonglong),
                    ("ullAvailVirtual", ctypes.c_ulonglong),
                    ("ullAvailExtendedVirtual", ctypes.c_ulonglong),
                ]

            stat = _MEMORYSTATUSEX()
            stat.dwLength = ctypes.sizeof(_MEMORYSTATUSEX)
            if ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(stat)):
                return int(stat.ullTotalPhys), int(stat.ullAvailPhys)
        except Exception:
            pass

    # POSIX / Linux fallback via /proc/meminfo
    if os.path.exists("/proc/meminfo"):
        try:
            info: Dict[str, int] = {}
            with open("/proc/meminfo", "r", encoding="utf-8") as fh:
                for line in fh:
                    parts = line.split()
                    if len(parts) >= 2 and parts[1].isdigit():
                        info[parts[0].rstrip(":")] = int(parts[1]) * 1024
            total = info.get("MemTotal", 0)
            avail = info.get("MemAvailable", info.get("MemFree", 0))
            if total > 0:
                return total, max(0, avail or int(total * 0.5))
        except Exception:
            pass

    # POSIX sysconf fallback
    if hasattr(os, "sysconf"):
        try:
            page_size = os.sysconf("SC_PAGE_SIZE")
            phys_pages = os.sysconf("SC_PHYS_PAGES")
            avail_pages = os.sysconf("SC_AVPHYS_PAGES") if "SC_AVPHYS_PAGES" in os.sysconf_names else phys_pages // 2
            total = int(page_size * phys_pages)
            avail = int(page_size * avail_pages)
            if total > 0:
                return total, max(0, avail)
        except Exception:
            pass

    # Conservative last-resort fallback if OS introspection is unavailable
    fallback_total = 4 * 1024**3
    return fallback_total, fallback_total // 2


def _detect_free_disk_bytes(target_path: str) -> int:
    """Returns free bytes on the volume hosting `target_path` (walks up to existing parent)."""
    p = Path(target_path).resolve()
    while not p.exists() and p != p.parent:
        p = p.parent
    try:
        return int(shutil.disk_usage(p).free)
    except OSError:
        return 2 * 1024**3


@dataclass(frozen=True)
class SystemResources:
    """Dynamically computed host-specific DuckDB execution budget."""

    cpu_count: int
    total_ram_gib: float
    available_ram_gib: float
    free_disk_gib: float
    duckdb_threads: int
    duckdb_memory_limit: str
    duckdb_memory_gib: float
    duckdb_max_temp_size: str
    batch_target_mb: float
    temp_directory: str


def compute_dynamic_resources(
    temp_dir: Optional[str] = None,
    threads_override: Optional[int] = None,
    memory_limit_override: Optional[str] = None,
    max_temp_size_override: Optional[str] = None,
) -> SystemResources:
    """
    Dynamically computes safe DuckDB limits for the current computer system:
      - `memory_limit`: min(65% of currently available RAM, 50% of total RAM), floored at 512 MiB
      - `threads`:      bounded by both CPU headroom (cores // 2) and RAM-per-thread (~0.75 GiB)
      - `max_temp_size`: 50% of free disk space on the temp volume (floored at 1 GiB)
      - `batch_target_mb`: target compressed CSV batch size scaled from allocated RAM budget
    Any explicit env var (`DUCKDB_THREADS`, `DUCKDB_MEMORY_LIMIT`, `DUCKDB_MAX_TEMP_SIZE`)
    or argument overrides the computed default.
    """
    cpu_count = max(1, os.cpu_count() or 2)
    total_b, avail_b = _detect_ram_bytes()
    total_gib = total_b / (1024**3)
    avail_gib = avail_b / (1024**3)

    resolved_temp = temp_dir or _env_str(
        "DUCKDB_TEMP_DIR",
        str(Path(__file__).resolve().parent / "cache" / "duckdb_tmp"),
    )
    free_disk_b = _detect_free_disk_bytes(resolved_temp)
    free_disk_gib = free_disk_b / (1024**3)

    # Dynamic RAM budget (leaves headroom for OS, Streamlit, browser, and Pandas results)
    safe_mem_bytes = int(min(avail_b * 0.65, total_b * 0.50))
    min_mem_bytes = 512 * 1024**2
    safe_mem_bytes = max(min_mem_bytes, safe_mem_bytes)
    safe_mem_gib = safe_mem_bytes / (1024**3)
    safe_mem_mib = max(512, safe_mem_bytes // (1024**2))

    # Format nicely in GiB/MiB for DuckDB
    computed_mem_str = (
        f"{safe_mem_gib:.1f}GiB" if safe_mem_gib >= 1.0 else f"{safe_mem_mib}MiB"
    )
    env_mem = os.getenv("DUCKDB_MEMORY_LIMIT")
    final_mem_str = (
        memory_limit_override
        or (env_mem.strip() if env_mem and env_mem.strip() else computed_mem_str)
    )

    # Thread count scaled by both CPU count and memory-per-thread (~0.75 GiB per worker)
    cpu_budget_threads = max(1, cpu_count // 2) if cpu_count > 1 else 1
    mem_budget_threads = max(1, int(safe_mem_gib / 0.75))
    computed_threads = max(1, min(cpu_count, cpu_budget_threads, mem_budget_threads))
    env_threads = os.getenv("DUCKDB_THREADS")
    if threads_override is not None and threads_override > 0:
        final_threads = int(threads_override)
    elif env_threads and env_threads.strip().isdigit() and int(env_threads.strip()) > 0:
        final_threads = int(env_threads.strip())
    else:
        final_threads = computed_threads

    # Temp spill cap: 50% of free disk space on temp volume (at least 1 GiB)
    temp_cap_gib = max(1, int(free_disk_gib * 0.50))
    computed_temp_str = f"{temp_cap_gib}GiB"
    env_temp_cap = os.getenv("DUCKDB_MAX_TEMP_SIZE")
    final_temp_cap = (
        max_temp_size_override
        or (env_temp_cap.strip() if env_temp_cap and env_temp_cap.strip() else computed_temp_str)
    )

    # Dynamic compressed CSV batch budget (~45 MB compressed per GiB allocated)
    batch_target_mb = max(32.0, round(safe_mem_gib * 45.0, 1))

    return SystemResources(
        cpu_count=cpu_count,
        total_ram_gib=round(total_gib, 2),
        available_ram_gib=round(avail_gib, 2),
        free_disk_gib=round(free_disk_gib, 1),
        duckdb_threads=final_threads,
        duckdb_memory_limit=final_mem_str,
        duckdb_memory_gib=round(safe_mem_gib, 2),
        duckdb_max_temp_size=final_temp_cap,
        batch_target_mb=batch_target_mb,
        temp_directory=resolved_temp,
    )


@dataclass(frozen=True)
class AppConfig:
    """Configuration container for paths, dynamic DuckDB tuning, and export thresholds."""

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

    # DuckDB settings — dynamically calculated unless explicitly overridden (Rule #9 & #14)
    _initial_resources: SystemResources = field(
        default_factory=compute_dynamic_resources, repr=False
    )
    duckdb_threads: int = field(init=False)
    duckdb_memory_limit: str = field(init=False)
    duckdb_temp_dir: str = field(init=False)
    duckdb_max_temp_size: str = field(init=False)
    duckdb_batch_target_mb: float = field(init=False)
    duckdb_cache_filename: str = field(
        default_factory=lambda: _env_str("DUCKDB_CACHE_FILE", "master_cache.duckdb")
    )

    # Missing-value display token (Rule #4 — zero synthetic placeholders)
    missing_value_label: str = "-"

    # Case-insensitive text filter matching (opt-in toggle, configurable via env)
    case_insensitive_filters: bool = field(
        default_factory=lambda: _env_bool("CASE_INSENSITIVE_FILTERS", False)
    )

    # Configurable Arrear/Outstanding aging bucket thresholds (INR)
    arrear_bucket_thresholds: Tuple[float, ...] = field(
        default_factory=lambda: _env_float_tuple("ARREAR_BUCKET_THRESHOLDS", (10_000.0, 50_000.0, 100_000.0))
    )

    # Rule #15 optional Parquet cache settings (stored inside <source_dir>/Parquet/)
    parquet_compression: str = field(
        default_factory=lambda: _env_str("PARQUET_COMPRESSION", "ZSTD")
    )
    parquet_verify_sha256: bool = field(
        default_factory=lambda: _env_bool("PARQUET_VERIFY_SHA256", False)
    )

    # Saved queries / presets persistence path
    saved_queries_filename: str = field(
        default_factory=lambda: _env_str("SAVED_QUERIES_FILE", "saved_queries.json")
    )

    # Localhost/LAN download server bind host & optional public base URL
    download_bind_host: str = field(
        default_factory=lambda: _env_str("DOWNLOAD_BIND_HOST", "127.0.0.1")
    )
    download_base_url: str = field(
        default_factory=lambda: _env_str("DOWNLOAD_BASE_URL", "")
    )

    # Default columns checked in Data Quality & Completeness Audit
    key_audit_columns: List[str] = field(
        default_factory=lambda: [
            "ACCT_ID", "DIV_CODE", "SUPPLY_TYPE", "LOAD", "LOAD_UNIT",
            "OPR_FLG", "BILL_CYC_CD", "CON_STATUS", "METER_STATUS",
            "BILLED_AMOUNT", "TOTAL_PAY_AMT", "TOTAL_OUTSTANDING",
        ]
    )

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
    # Optional opt-in LLM settings for Conversational SQL Agent (zero raw PII sent; schema + small format samples only)
    nl_llm_provider: str = field(
        default_factory=lambda: _env_str("NL_LLM_PROVIDER", "gemini")
    )  # gemini | openai_compatible | ollama
    gemini_api_key: str = field(default_factory=lambda: _env_str("GEMINI_API_KEY", ""))
    # Rolling Google AI Studio alias that tracks the latest free-tier Flash model automatically
    gemini_model: str = field(default_factory=lambda: _env_str("GEMINI_MODEL", "gemini-flash-latest"))
    gemini_fallback_models: Tuple[str, ...] = field(
        default_factory=lambda: tuple(
            m.strip()
            for m in _env_str("GEMINI_FALLBACK_MODELS", "gemini-flash-lite-latest,gemini-3.8-flash").split(",")
            if m.strip()
        )
    )
    ollama_base_url: str = field(
        default_factory=lambda: _env_str("OLLAMA_BASE_URL", "http://localhost:11434/v1")
    )
    ollama_model: str = field(default_factory=lambda: _env_str("OLLAMA_MODEL", "qwen2.5-coder:7b"))
    nl_llm_api_key: str = field(
        default_factory=lambda: _env_str("NL_LLM_API_KEY", "") or _env_str("OPENAI_API_KEY", "")
    )
    nl_llm_base_url: str = field(
        default_factory=lambda: _env_str("NL_LLM_BASE_URL", "https://api.openai.com/v1")
    )
    nl_llm_model: str = field(default_factory=lambda: _env_str("NL_LLM_MODEL", "gpt-4o-mini"))
    nl_column_synonyms: Dict[str, str] = field(
        default_factory=lambda: {
            "discoms": "DISCOM",
            "discom": "DISCOM",
            "zones": "ZONE_NAME",
            "zone name": "ZONE_NAME",
            "zone": "ZONE_NAME",
            "circles": "CIRCLE_NAME",
            "circle name": "CIRCLE_NAME",
            "circle": "CIRCLE_NAME",
            "divisions": "DIVISION_NAME",
            "division name": "DIVISION_NAME",
            "division code": "DIV_CODE",
            "div code": "DIV_CODE",
            "division": "DIVISION_NAME",
            "districts": "DISTRICT",
            "district": "DISTRICT",
            "sdo code": "SDO_CODE",
            "sdo": "SDO_CODE",
            "subdivision": "SDO_CODE",
            "town": "TOWN",
            "village": "VILLAGE_NAME",
            "supply type": "SUPPLY_TYPE",
            "category": "SUPPLY_TYPE",
            "tariff": "SUPPLY_TYPE",
            "load unit": "LOAD_UNIT",
            "converted load": "LOAD_KW",
            "load in kw": "LOAD_KW",
            "load kw": "LOAD_KW",
            "kw load": "LOAD_KW",
            "sanctioned load": "LOAD",
            "contracted load": "LOAD",
            "load": "LOAD",
            "connection status": "CON_STATUS",
            "con status": "CON_STATUS",
            "status": "CON_STATUS",
            "connection type": "CONNECTION_TYPE",
            "operational flag": "OPR_FLG",
            "operational status": "OPR_FLG",
            "opr flag": "OPR_FLG",
            "opr flg": "OPR_FLG",
            "operational": "OPR_FLG",
            "billing cycle": "BILL_CYC_CD",
            "bill cycle": "BILL_CYC_CD",
            "bill cyc": "BILL_CYC_CD",
            "cycle": "BILL_CYC_CD",
            "meter status": "METER_STATUS",
            "meter type": "MTR_TYPE_CD",
            "meter make": "MTR_MAKE",
            "inf bill": "INF_BILL",
            "infructuous bill": "INF_BILL",
            "normal bill": "INF_BILL",
            "healthy consumer": "HEALTHY_CONSUMER",
            "consumers": "ACCT_ID",
            "consumer": "ACCT_ID",
            "accounts": "ACCT_ID",
            "account": "ACCT_ID",
            "acct id": "ACCT_ID",
            "connections": "ACCT_ID",
            "connection": "ACCT_ID",
            "records": "ACCT_ID",
            "record": "ACCT_ID",
            "total billed amount": "BILLED_AMOUNT",
            "billed amount": "BILLED_AMOUNT",
            "billed amt": "BILLED_AMOUNT",
            "billed": "BILLED_AMOUNT",
            "current assessment": "CURRENT_ASSESSMENT",
            "assessment": "CURRENT_ASSESSMENT",
            "total paid amount": "TOTAL_PAY_AMT",
            "paid amount": "TOTAL_PAY_AMT",
            "total paid": "TOTAL_PAY_AMT",
            "paid amt": "TOTAL_PAY_AMT",
            "payment amount": "TOTAL_PAY_AMT",
            "realization": "TOTAL_PAY_AMT",
            "paid": "TOTAL_PAY_AMT",
            "pay amt": "PAY_AMT",
            "total outstanding": "TOTAL_OUTSTANDING",
            "outstanding dues": "TOTAL_OUTSTANDING",
            "outstanding amount": "TOTAL_OUTSTANDING",
            "outstanding": "TOTAL_OUTSTANDING",
            "dues": "TOTAL_OUTSTANDING",
            "arrears": "ARREAR",
            "arrear": "ARREAR",
            "lpsc": "LPSC",
            "energy charges": "EC",
            "fixed charges": "FC",
            "rebates": "REBATES",
            "rebate": "REBATES",
            "subsidy": "TARIFF_SUBS",
            "consumption kwh": "CONSUMPTION_KWH",
            "consumption kvah": "CONSUMPTION_KVAH",
            "consumption": "CONSUMPTION_KWH",
            "units": "CONSUMPTION_KWH",
            "power factor": "POWER_FACTOR",
            "substation": "SS_NAME",
            "feeder": "FEEDER_NAME",
            "dt name": "DT_NAME",
            "dt": "DT",
            "payment mode": "PAYMENT_MODE",
            "project area": "PROJECT_AREA",
            "mobile": "MOBILE_NO",
            "advance": "ADVANCE",
            "mdi": "MDI",
        }
    )

    load_unit_to_kw_factors: Dict[str, float] = field(
        default_factory=lambda: {
            "KW": 1.0,
            "KVA": 0.9,
            "BHP": 0.746,
        }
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

    def __post_init__(self) -> None:
        res = compute_dynamic_resources(temp_dir=str(Path(self.cache_dir) / "duckdb_tmp"))
        object.__setattr__(self, "_initial_resources", res)
        object.__setattr__(self, "duckdb_threads", res.duckdb_threads)
        object.__setattr__(self, "duckdb_memory_limit", res.duckdb_memory_limit)
        object.__setattr__(self, "duckdb_temp_dir", res.temp_directory)
        object.__setattr__(self, "duckdb_max_temp_size", res.duckdb_max_temp_size)
        object.__setattr__(self, "duckdb_batch_target_mb", res.batch_target_mb)

    @property
    def duckdb_cache_path(self) -> Path:
        return Path(self.cache_dir) / self.duckdb_cache_filename

    @property
    def saved_queries_path(self) -> Path:
        return Path(self.cache_dir) / self.saved_queries_filename


def load_config(config_path: Optional[str] = None) -> AppConfig:
    """Loads AppConfig with optional JSON override file (via arg or MASTER_ANALYSIS_CONFIG)."""
    base = AppConfig()
    json_path = config_path or os.getenv("MASTER_ANALYSIS_CONFIG")
    if not json_path or not os.path.exists(json_path):
        return base
    with open(json_path, "r", encoding="utf-8") as fh:
        overrides = json.load(fh)
    init_fields = {
        k: v
        for k, v in overrides.items()
        if hasattr(base, k) and k not in {
            "_initial_resources", "duckdb_threads", "duckdb_memory_limit",
            "duckdb_temp_dir", "duckdb_max_temp_size", "duckdb_batch_target_mb",
        }
    }
    defaults = {
        k: v
        for k, v in base.__dict__.items()
        if k not in {
            "_initial_resources", "duckdb_threads", "duckdb_memory_limit",
            "duckdb_temp_dir", "duckdb_max_temp_size", "duckdb_batch_target_mb",
        }
    }
    return AppConfig(**{**defaults, **init_fields})


CONFIG = load_config()
