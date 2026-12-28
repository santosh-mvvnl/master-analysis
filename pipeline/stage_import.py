r"""
Stage 1 — Data Import & Source Validation (`SourceInventory`).

Reuses Rule #15 source/mapping validators and 3-option Parquet cache engine
without ever silently assuming a hard-coded folder or modifying source files.
Supports `.csv.gz`, `.parquet`, `.csv`, and `.xlsx` discovery.
"""

from __future__ import annotations

import gzip
import hashlib
import os
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Tuple

import duckdb
import pandas as pd

from config import CONFIG, AppConfig
from config_modules.business_rules import BUSINESS_RULES, BillingBusinessRules
from duckdb_pivot_engine import (
    derive_dataset_label,
    escape_sql_literal,
    validate_mapping_file,
)
from master_schema import normalize_discom
from models.result_models import SourceFileEntry, SourceInventory
from models.task_models import ParsedTaskIntent, StageStatus, TaskRequest
from parquet_cache import (
    MODE_BUILD,
    MODE_NONE,
    MODE_USE,
    build_or_refresh_parquet_cache,
    inspect_cache_status,
)
from sql_agent import derive_period_pattern


def _ext_of(filename: str) -> str:
    low = filename.lower()
    if low.endswith(".csv.gz"):
        return ".csv.gz"
    return Path(low).suffix


def _infer_discom_hint(path: Path, config: AppConfig) -> str:
    upper_parts = " ".join(p.upper() for p in path.parts)
    for canon in ("DVVNL", "KESCO", "MVVNL", "PUVVNL", "PVVNL"):
        if canon in upper_parts:
            return normalize_discom(canon, config.missing_value_label)
    if "PUVNL" in upper_parts:
        return "PuVVNL"
    name_up = path.name.upper()
    for prefix, d_name in config.discom_prefix_map.items():
        if name_up.startswith(prefix.upper()):
            return d_name
    return config.missing_value_label


def _is_empty_file(fp: str, ext: str) -> bool:
    try:
        sz = os.path.getsize(fp)
        if sz == 0:
            return True
        if ext == ".csv.gz" and sz <= 1024:
            with gzip.open(fp, "rb") as fh:
                return len(fh.read(1)) == 0
        return False
    except OSError:
        return True


def _quick_fingerprint(fp: str, size_bytes: int) -> str:
    """Fast SHA-256 fingerprint for duplicate-file detection (first/last 64 KiB + size)."""
    h = hashlib.sha256()
    h.update(str(size_bytes).encode("utf-8"))
    with open(fp, "rb") as fh:
        h.update(fh.read(65536))
        if size_bytes > 131072:
            fh.seek(-65536, os.SEEK_END)
            h.update(fh.read(65536))
    return h.hexdigest()


def _discover_files_recursive(
    root_dir: Path,
    allowed_exts: Sequence[str],
) -> List[Path]:
    """Discovers source files while skipping any `Parquet/` cache subfolder."""
    ext_set = {e.lower() for e in allowed_exts}
    found: List[Path] = []
    for cur, dirs, files in os.walk(root_dir):
        # Skip generated Parquet cache subfolder so sources are never double-counted
        dirs[:] = sorted(d for d in dirs if d.lower() not in {"parquet", "__pycache__", ".git"})
        for fn in sorted(files):
            ext = _ext_of(fn)
            if ext in ext_set:
                found.append(Path(cur) / fn)
    return found


def _inspect_file_schema(
    con: duckdb.DuckDBPyConnection,
    filepath: str,
    ext: str,
) -> Tuple[List[str], Dict[str, str], str]:
    """Returns `(columns, {col: dtype}, error)` without modifying the source file."""
    fp_norm = filepath.replace("\\", "/")
    try:
        if ext == ".parquet":
            rows = con.execute(f"DESCRIBE SELECT * FROM read_parquet({escape_sql_literal(fp_norm)}) LIMIT 0").fetchall()
        elif ext in (".csv", ".csv.gz"):
            rows = con.execute(
                f"DESCRIBE SELECT * FROM read_csv_auto({escape_sql_literal(fp_norm)}, all_varchar=true, quote='\"', escape='\"') LIMIT 0"
            ).fetchall()
        elif ext == ".xlsx":
            df = pd.read_excel(filepath, nrows=5)
            return [str(c).strip() for c in df.columns], {str(c).strip(): str(dt) for c, dt in df.dtypes.items()}, ""
        else:
            return [], {}, f"Unsupported extension: {ext}"
        cols = [str(r[0]).strip() for r in rows if r and r[0]]
        dtypes = {str(r[0]).strip(): str(r[1]) for r in rows if r and r[0]}
        return cols, dtypes, ""
    except Exception as exc:
        return [], {}, str(exc)


def run_stage_import(
    request: TaskRequest,
    intent: ParsedTaskIntent,
    config: AppConfig = CONFIG,
    rules: BillingBusinessRules = BUSINESS_RULES,
) -> SourceInventory:
    """Executes Stage 1 with strict Rule #15 interactive/explicit path checks."""
    inv = SourceInventory(
        billing_period_label=intent.billing_period_label,
        period_token=intent.period_token,
        source_dir=request.source_dir.strip(),
        prev_source_dir=request.prev_source_dir.strip(),
        mapping_path=request.mapping_path.strip() if request.use_mapping else "",
        parquet_mode=request.parquet_mode.strip(),
    )

    # Rule #15: Never silently assume a hard-coded source folder
    if not inv.source_dir:
        inv.status = StageStatus.WAITING_INPUT
        inv.warnings.append("Master Data source folder is required (Rule #15). Select or provide `source_dir`.")
        return inv

    src_root = Path(inv.source_dir).expanduser().resolve()
    if not src_root.is_dir():
        inv.status = StageStatus.FAILED
        inv.errors.append(f"Master Data folder does not exist: {src_root}")
        return inv
    inv.source_dir = str(src_root)

    # Optional mismatch check: warn if user asked for November 2026 but selected folder looks like 102026
    derived_lbl = derive_dataset_label(str(src_root))
    derived_tok = derive_period_pattern(derived_lbl)
    if intent.period_token and derived_tok and intent.period_token != derived_tok:
        inv.warnings.append(
            f"Requested period '{intent.billing_period_label}' ({intent.period_token}) differs from "
            f"selected folder label '{derived_lbl}' ({derived_tok}). Verify correct month folder."
        )
    if not inv.billing_period_label:
        inv.billing_period_label = derived_lbl
        inv.period_token = derived_tok

    # Validate optional mapping workbook
    if request.use_mapping and inv.mapping_path:
        ok_m, err_m = validate_mapping_file(inv.mapping_path)
        if not ok_m:
            inv.status = StageStatus.FAILED
            inv.errors.append(err_m)
            return inv

    # Rule #15 3-Option Parquet Processing Mode gate
    if inv.parquet_mode not in {MODE_NONE, MODE_BUILD, MODE_USE}:
        inv.status = StageStatus.WAITING_INPUT
        inv.warnings.append(
            "Select Rule #15 Parquet processing mode: Option 1 `no_cache` (default), Option 2 `build_cache`, or Option 3 `use_cache`."
        )
        return inv

    raw_paths = _discover_files_recursive(src_root, rules.supported_source_extensions)
    if not raw_paths:
        inv.status = StageStatus.FAILED
        inv.errors.append(f"No supported source files ({', '.join(rules.supported_source_extensions)}) found in: {src_root}")
        return inv

    # Filter by requested DISCOMs if explicitly supplied
    requested_discoms = {normalize_discom(d, "") for d in (request.discoms or intent.discom_filter) if str(d).strip()}
    requested_discoms.discard("")

    seen_fps: Dict[str, str] = {}
    discom_counts: Dict[str, int] = {}
    con = duckdb.connect(database=":memory:")
    try:
        for p in raw_paths:
            fp_str = str(p)
            ext = _ext_of(p.name)
            try:
                st = p.stat()
                sz, mt = int(st.st_size), float(st.st_mtime)
            except OSError as exc:
                inv.corrupted_files.append(fp_str)
                inv.file_entries.append(
                    SourceFileEntry(filepath=fp_str, filename=p.name, extension=ext, is_corrupted=True, error=str(exc))
                )
                continue

            d_hint = _infer_discom_hint(p, config)
            if requested_discoms and d_hint != config.missing_value_label and d_hint not in requested_discoms:
                continue

            empty = _is_empty_file(fp_str, ext)
            is_dup = False
            if not empty and sz > 0:
                sig = _quick_fingerprint(fp_str, sz)
                if sig in seen_fps:
                    is_dup = True
                    inv.duplicate_files.append(fp_str)
                    inv.warnings.append(f"Possible duplicate source file detected: {p.name} (matches {Path(seen_fps[sig]).name})")
                else:
                    seen_fps[sig] = fp_str

            entry = SourceFileEntry(
                filepath=fp_str,
                filename=p.name,
                extension=ext,
                size_bytes=sz,
                size_mb=round(sz / (1024 * 1024), 3),
                mtime=mt,
                discom_hint=d_hint,
                is_empty=empty,
                is_duplicate=is_dup,
            )

            if empty:
                inv.empty_files.append(fp_str)
            else:
                cols, dtypes, err = _inspect_file_schema(con, fp_str, ext) if not inv.discovered_columns else (inv.discovered_columns, inv.column_types, "")
                if err:
                    entry.is_corrupted = True
                    entry.error = err
                    inv.corrupted_files.append(fp_str)
                    inv.warnings.append(f"Unreadable/corrupted file skipped: {p.name} ({err})")
                else:
                    if not inv.discovered_columns and cols:
                        inv.discovered_columns = cols
                        inv.column_types = dtypes
                    inv.valid_files.append(fp_str)
                    inv.total_source_bytes += sz
                    discom_counts[d_hint] = discom_counts.get(d_hint, 0) + 1

            inv.file_entries.append(entry)

        inv.total_files_found = len(inv.file_entries)
        inv.discom_file_counts = dict(sorted(discom_counts.items()))

        if not inv.valid_files:
            inv.status = StageStatus.FAILED
            inv.errors.append("No valid non-empty source files remain after validation.")
            return inv

        # Handle Rule #15 Parquet cache modes strictly (never silently fall back from use_cache)
        # Only convert CSV/CSV.GZ sources through parquet_cache.py
        csv_like = [f for f in inv.valid_files if _ext_of(f) in {".csv.gz", ".csv"}]
        if inv.parquet_mode == MODE_BUILD and csv_like:
            pq_rep, _stats = build_or_refresh_parquet_cache(
                con=con,
                source_dir=str(src_root),
                source_files=csv_like,
                compression=config.parquet_compression,
                verify_sha256=config.parquet_verify_sha256,
            )
            inv.parquet_dir = pq_rep.parquet_dir
            inv.valid_files = [pq_rep.source_to_parquet.get(f, f) for f in inv.valid_files]
        elif inv.parquet_mode == MODE_USE and csv_like:
            pq_rep = inspect_cache_status(
                source_dir=str(src_root),
                source_files=csv_like,
                con=con,
                verify_sha256=config.parquet_verify_sha256,
                deep_validate_parquet=True,
            )
            inv.parquet_dir = pq_rep.parquet_dir
            if not pq_rep.is_ready_for_use:
                inv.status = StageStatus.FAILED
                inv.errors.append(
                    f"Existing Parquet cache at {pq_rep.parquet_dir} is incomplete/outdated/invalid "
                    f"(new={len(pq_rep.new_files)}, modified={len(pq_rep.modified_files)}, "
                    f"missing={len(pq_rep.missing_parquet_files)}, corrupted={len(pq_rep.corrupted_files)}). "
                    "Choose Option 2 (`build_cache`) or Option 1 (`no_cache`)."
                )
                return inv
            inv.valid_files = [pq_rep.source_to_parquet.get(f, f) for f in inv.valid_files]

        # Optional previous-month discovery for MoM comparison
        if inv.prev_source_dir:
            prev_root = Path(inv.prev_source_dir).expanduser().resolve()
            if prev_root.is_dir():
                inv.prev_source_dir = str(prev_root)
                prev_raw = _discover_files_recursive(prev_root, rules.supported_source_extensions)
                inv.prev_valid_files = [
                    str(p) for p in prev_raw if not _is_empty_file(str(p), _ext_of(p.name))
                ]
            else:
                inv.warnings.append(f"Previous-month folder not found (MoM skipped): {inv.prev_source_dir}")

        # Missing DISCOM hint report (only when folder/filename hints identify DISCOMs)
        named_discoms = {k for k in discom_counts if k != config.missing_value_label}
        expected_set = set(requested_discoms or rules.expected_discoms)
        if named_discoms:
            inv.missing_discoms = sorted(expected_set - named_discoms)
            if inv.missing_discoms:
                inv.warnings.append(
                    f"DISCOM(s) not detected from file/folder hints: {', '.join(inv.missing_discoms)} "
                    "(exact DISCOM coverage will be verified via mapping join in Stage 2)."
                )

        inv.validation_results = {
            "total_files_found": inv.total_files_found,
            "valid_files": len(inv.valid_files),
            "empty_files_skipped": len(inv.empty_files),
            "corrupted_files_skipped": len(inv.corrupted_files),
            "duplicate_files_flagged": len(inv.duplicate_files),
            "prev_valid_files": len(inv.prev_valid_files),
            "parquet_mode": inv.parquet_mode,
        }
        inv.status = StageStatus.COMPLETED
        return inv
    finally:
        con.close()
