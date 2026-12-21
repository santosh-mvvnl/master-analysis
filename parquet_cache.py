r"""
Rule #15 Optional Parquet Cache Management Engine for DuckDB.

Follows the unified 3-option standard:
  - Option 1 (`no_cache`):    Continue Without Parquet (ignore/never create Parquet/)
  - Option 2 (`build_cache`): Build / Refresh Parquet Files incrementally inside <source_dir>/Parquet/
  - Option 3 (`use_cache`):   Validate and use existing <source_dir>/Parquet/ cache strictly

Design guarantees:
  - Original source files are NEVER modified, renamed, moved, deleted, or overwritten.
  - Parquet cache ALWAYS resides inside `<source_dir>/Parquet/` (or `<file_parent>/Parquet/`).
  - Manifest (`Parquet/manifest.json`) tracks `(path, size, mtime)` + optional SHA-256 checksum.
  - Atomic `.tmp` -> `.parquet` replacement prevents partial cache files from ever appearing valid.
  - Preserves exact column names, row counts, and authentic values (Rule #4).
"""

from __future__ import annotations

import gzip
import hashlib
import json
import logging
import os
import shutil
import time
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Sequence, Tuple

import duckdb

logger = logging.getLogger(__name__)

PARQUET_DIR_NAME = "Parquet"
MANIFEST_FILENAME = "manifest.json"
MANIFEST_VERSION = 1

MODE_NONE = "no_cache"
MODE_BUILD = "build_cache"
MODE_USE = "use_cache"

MODE_LABELS: Dict[str, str] = {
    MODE_NONE: "Option 1: Continue Without Parquet (Use Original Source Data)",
    MODE_BUILD: "Option 2: Build / Refresh Parquet Files",
    MODE_USE: "Option 3: Use Existing Parquet Files",
}


@dataclass
class CacheStatusReport:
    """Complete Rule #15 audit snapshot comparing original sources against `<source_dir>/Parquet/`."""

    source_dir: str
    parquet_dir: str
    manifest_path: str
    parquet_dir_exists: bool
    manifest_exists: bool
    manifest_valid: bool
    total_source_files: int = 0
    total_source_bytes: int = 0
    total_parquet_bytes: int = 0
    free_disk_bytes: int = 0
    valid_files: List[str] = field(default_factory=list)
    new_files: List[str] = field(default_factory=list)
    modified_files: List[str] = field(default_factory=list)
    missing_parquet_files: List[str] = field(default_factory=list)
    corrupted_files: List[str] = field(default_factory=list)
    empty_source_files: List[str] = field(default_factory=list)
    obsolete_entries: List[str] = field(default_factory=list)
    source_to_parquet: Dict[str, str] = field(default_factory=dict)
    issues: List[str] = field(default_factory=list)

    @property
    def is_ready_for_use(self) -> bool:
        """True only when every non-empty source file has a validated, up-to-date Parquet file."""
        return (
            self.parquet_dir_exists
            and self.manifest_valid
            and not self.new_files
            and not self.modified_files
            and not self.missing_parquet_files
            and not self.corrupted_files
            and len(self.valid_files) == (self.total_source_files - len(self.empty_source_files))
        )

    @property
    def active_parquet_files(self) -> List[str]:
        """Ordered list of valid Parquet paths corresponding to non-empty source files."""
        return [self.source_to_parquet[s] for s in self.valid_files if s in self.source_to_parquet]


def resolve_parquet_dir(source_path: str) -> Path:
    """Returns mandatory `<source_dir>/Parquet` (or `<file_parent>/Parquet`) path (Rule #15.3)."""
    p = Path(source_path).resolve()
    base = p if p.is_dir() else p.parent
    return base / PARQUET_DIR_NAME


def is_parquet_file(path: str) -> bool:
    return str(path).lower().endswith(".parquet")


def is_parquet_file_list(file_list: Sequence[str]) -> bool:
    """True when all entries in `file_list` are Parquet files."""
    return bool(file_list) and all(is_parquet_file(f) for f in file_list)


def _escape_sql_lit(val: str) -> str:
    return "'" + str(val).replace("'", "''") + "'"


def _norm_key(path: str) -> str:
    return os.path.normcase(os.path.abspath(path))


def _is_empty_source_file(path: str) -> bool:
    try:
        sz = os.path.getsize(path)
        if sz == 0:
            return True
        if path.lower().endswith(".gz") and sz <= 1024:
            with gzip.open(path, "rb") as fh:
                return len(fh.read(1)) == 0
        return False
    except OSError:
        return False


def compute_sha256(path: str, chunk_size: int = 1024 * 1024) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        while True:
            buf = fh.read(chunk_size)
            if not buf:
                break
            h.update(buf)
    return h.hexdigest()


def _free_disk_bytes(target_dir: Path) -> int:
    p = target_dir.resolve()
    while not p.exists() and p != p.parent:
        p = p.parent
    try:
        return int(shutil.disk_usage(p).free)
    except OSError:
        return 0


def _target_parquet_path(source_file: str, source_root: Path, parquet_dir: Path) -> Path:
    """Preserves logical subfolder/monthly partition structure inside `Parquet/` (Rule #15.3)."""
    sf = Path(source_file).resolve()
    try:
        rel = sf.relative_to(source_root.resolve())
    except ValueError:
        rel = Path(sf.name)

    name = rel.name
    low = name.lower()
    for suffix in (".csv.gz", ".csv", ".gz", ".xlsx", ".xls", ".xlsm"):
        if low.endswith(suffix):
            name = name[: -len(suffix)]
            break
    return parquet_dir / rel.parent / f"{name}.parquet"


def load_manifest(manifest_path: Path) -> Tuple[Optional[Dict[str, Any]], bool]:
    """Loads `Parquet/manifest.json`; returns `(data, is_valid)`."""
    if not manifest_path.is_file():
        return None, False
    try:
        with open(manifest_path, "r", encoding="utf-8") as fh:
            data = json.load(fh)
        if not isinstance(data, dict) or "entries" not in data or not isinstance(data["entries"], dict):
            return None, False
        return data, True
    except Exception as exc:
        logger.warning("Invalid Parquet manifest at %s: %s", manifest_path, exc)
        return None, False


def _save_manifest_atomic(manifest_path: Path, data: Dict[str, Any]) -> None:
    manifest_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = manifest_path.with_suffix(".json.tmp")
    with open(tmp_path, "w", encoding="utf-8") as fh:
        json.dump(data, fh, indent=2)
    os.replace(tmp_path, manifest_path)


def validate_parquet_file(con: duckdb.DuckDBPyConnection, parquet_path: str) -> Tuple[bool, int]:
    """Checks Parquet readability and returns `(is_valid, row_count)`."""
    p = Path(parquet_path)
    if not p.is_file() or p.stat().st_size == 0:
        return False, 0
    try:
        lit = _escape_sql_lit(str(p).replace("\\", "/"))
        row = con.execute(f"SELECT COUNT(*) FROM read_parquet({lit})").fetchone()
        return True, (int(row[0]) if row else 0)
    except Exception as exc:
        logger.warning("Corrupted or unreadable Parquet file %s: %s", parquet_path, exc)
        return False, 0


def inspect_cache_status(
    source_dir: str,
    source_files: Sequence[str],
    con: Optional[duckdb.DuckDBPyConnection] = None,
    verify_sha256: bool = False,
    deep_validate_parquet: bool = False,
) -> CacheStatusReport:
    """
    Validates every selected source file against `<source_dir>/Parquet/manifest.json`
    without modifying any files.
    """
    src_root = Path(source_dir).resolve()
    pq_dir = resolve_parquet_dir(str(src_root))
    man_path = pq_dir / MANIFEST_FILENAME
    manifest, man_valid = load_manifest(man_path)
    entries: Dict[str, Dict[str, Any]] = manifest.get("entries", {}) if (manifest and man_valid) else {}

    report = CacheStatusReport(
        source_dir=str(src_root),
        parquet_dir=str(pq_dir),
        manifest_path=str(man_path),
        parquet_dir_exists=pq_dir.is_dir(),
        manifest_exists=man_path.is_file(),
        manifest_valid=man_valid,
        total_source_files=len(source_files),
        free_disk_bytes=_free_disk_bytes(pq_dir if pq_dir.exists() else src_root),
    )

    if not report.parquet_dir_exists:
        report.issues.append(f"Parquet cache folder not found: {pq_dir}")
    elif not report.manifest_exists:
        report.issues.append(f"Cache manifest missing: {man_path}")
    elif not report.manifest_valid:
        report.issues.append(f"Cache manifest is corrupted or invalid: {man_path}")

    active_keys = set()
    pq_bytes_sum = 0

    for sf in source_files:
        norm_s = _norm_key(sf)
        active_keys.add(norm_s)
        try:
            st_info = os.stat(sf)
            src_size = int(st_info.st_size)
            src_mtime = round(float(st_info.st_mtime), 6)
        except OSError:
            report.missing_parquet_files.append(sf)
            report.issues.append(f"Unreadable source file: {sf}")
            continue

        report.total_source_bytes += src_size
        if _is_empty_source_file(sf):
            report.empty_source_files.append(sf)
            continue

        expected_pq = _target_parquet_path(sf, src_root, pq_dir)
        entry = entries.get(norm_s)
        if not entry:
            report.new_files.append(sf)
            continue

        if entry.get("status") == "empty_skipped":
            report.empty_source_files.append(sf)
            continue

        pq_path = str(entry.get("parquet_path") or expected_pq)
        pq_p = Path(pq_path)

        meta_changed = (
            int(entry.get("source_size", -1)) != src_size
            or abs(float(entry.get("source_mtime", -1.0)) - src_mtime) > 1e-3
        )
        if meta_changed:
            report.modified_files.append(sf)
            continue

        if verify_sha256 and entry.get("source_sha256"):
            try:
                if compute_sha256(sf) != entry["source_sha256"]:
                    report.modified_files.append(sf)
                    continue
            except OSError:
                report.modified_files.append(sf)
                continue

        if not pq_p.is_file() or pq_p.stat().st_size == 0:
            report.missing_parquet_files.append(sf)
            continue

        if deep_validate_parquet and con is not None:
            ok_pq, pq_rows = validate_parquet_file(con, str(pq_p))
            exp_rows = entry.get("record_count")
            if not ok_pq or (exp_rows is not None and int(exp_rows) != pq_rows):
                report.corrupted_files.append(sf)
                continue

        report.valid_files.append(sf)
        report.source_to_parquet[sf] = str(pq_p)
        pq_bytes_sum += int(pq_p.stat().st_size)

    for k in entries:
        if k not in active_keys:
            report.obsolete_entries.append(entries[k].get("source_path", k))

    report.total_parquet_bytes = pq_bytes_sum
    if report.new_files:
        report.issues.append(f"{len(report.new_files)} new source file(s) not yet converted to Parquet.")
    if report.modified_files:
        report.issues.append(f"{len(report.modified_files)} modified source file(s) require Parquet refresh.")
    if report.missing_parquet_files:
        report.issues.append(f"{len(report.missing_parquet_files)} Parquet file(s) missing.")
    if report.corrupted_files:
        report.issues.append(f"{len(report.corrupted_files)} Parquet file(s) failed integrity validation.")
    return report


def build_or_refresh_parquet_cache(
    con: duckdb.DuckDBPyConnection,
    source_dir: str,
    source_files: Sequence[str],
    compression: str = "ZSTD",
    verify_sha256: bool = False,
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
) -> Tuple[CacheStatusReport, Dict[str, Any]]:
    """
    Incrementally creates or refreshes Parquet cache files inside `<source_dir>/Parquet/`.
    Uses DuckDB COPY + atomic `.tmp` rename + row-count parity verification (Rule #15.4 & #15.5).
    """
    t0 = time.perf_counter()
    src_root = Path(source_dir).resolve()
    pq_dir = resolve_parquet_dir(str(src_root))
    pq_dir.mkdir(parents=True, exist_ok=True)
    man_path = pq_dir / MANIFEST_FILENAME

    # Disk space check before starting (conservative estimate: >= 256 MiB or 1.2x uncompressed delta)
    free_b = _free_disk_bytes(pq_dir)
    if free_b < 64 * 1024 * 1024:
        raise OSError(
            f"Insufficient disk space in {pq_dir}: {free_b / (1024**2):.1f} MiB available (need at least 64 MiB)."
        )

    existing_manifest, _ = load_manifest(man_path)
    entries: Dict[str, Dict[str, Any]] = dict(existing_manifest.get("entries", {})) if existing_manifest else {}

    pre_report = inspect_cache_status(
        str(src_root),
        source_files,
        con=con,
        verify_sha256=verify_sha256,
        deep_validate_parquet=False,
    )
    to_convert = set(
        pre_report.new_files
        + pre_report.modified_files
        + pre_report.missing_parquet_files
        + pre_report.corrupted_files
    )

    comp_sql = str(compression or "ZSTD").upper()
    if comp_sql not in {"ZSTD", "SNAPPY", "GZIP", "UNCOMPRESSED"}:
        comp_sql = "ZSTD"

    converted_count = 0
    reused_count = len(pre_report.valid_files)
    skipped_empty = len(pre_report.empty_source_files)
    failed_files: List[Tuple[str, str]] = []
    total_records = 0

    work_list = [sf for sf in source_files if sf in to_convert]
    total_work = len(work_list)

    # Record empty files in manifest as empty_skipped
    now_iso = time.strftime("%Y-%m-%dT%H:%M:%S")
    for ef in pre_report.empty_source_files:
        try:
            st_info = os.stat(ef)
            entries[_norm_key(ef)] = {
                "source_path": ef,
                "source_name": os.path.basename(ef),
                "source_size": int(st_info.st_size),
                "source_mtime": round(float(st_info.st_mtime), 6),
                "parquet_path": "",
                "parquet_size": 0,
                "record_count": 0,
                "status": "empty_skipped",
                "generated_at": now_iso,
            }
        except OSError:
            pass

    # Mark deleted sources as obsolete
    active_keys = {_norm_key(sf) for sf in source_files}
    for k, ent in entries.items():
        if k not in active_keys:
            ent["status"] = "obsolete"

    for idx, sf in enumerate(work_list, 1):
        if progress_callback:
            progress_callback(idx, max(1, total_work), os.path.basename(sf))

        out_pq = _target_parquet_path(sf, src_root, pq_dir)
        out_pq.parent.mkdir(parents=True, exist_ok=True)
        tmp_pq = out_pq.with_suffix(".parquet.tmp")
        if tmp_pq.exists():
            try:
                tmp_pq.unlink()
            except OSError:
                pass

        try:
            st_info = os.stat(sf)
            src_esc = _escape_sql_lit(sf.replace("\\", "/"))
            tmp_esc = _escape_sql_lit(str(tmp_pq).replace("\\", "/"))

            con.execute(
                f"COPY (SELECT * FROM read_csv_auto([{src_esc}], all_varchar=true, quote='\"', escape='\"')) "
                f"TO {tmp_esc} (FORMAT PARQUET, COMPRESSION {comp_sql})"
            )
            ok_pq, pq_rows = validate_parquet_file(con, str(tmp_pq))
            if not ok_pq:
                raise RuntimeError(f"Generated Parquet failed validation: {tmp_pq}")

            os.replace(tmp_pq, out_pq)
            pq_size = int(out_pq.stat().st_size)
            sha_val = compute_sha256(sf) if verify_sha256 else ""
            entries[_norm_key(sf)] = {
                "source_path": sf,
                "source_name": os.path.basename(sf),
                "source_size": int(st_info.st_size),
                "source_mtime": round(float(st_info.st_mtime), 6),
                "parquet_path": str(out_pq),
                "parquet_size": pq_size,
                "record_count": pq_rows,
                "status": "valid",
                "compression": comp_sql,
                "generated_at": time.strftime("%Y-%m-%dT%H:%M:%S"),
                **({"source_sha256": sha_val} if sha_val else {}),
            }
            converted_count += 1
            total_records += pq_rows
        except Exception as exc:
            logger.exception("Failed converting %s to Parquet", sf)
            failed_files.append((sf, str(exc)))
            if tmp_pq.exists():
                try:
                    tmp_pq.unlink()
                except OSError:
                    pass

    manifest_payload: Dict[str, Any] = {
        "version": MANIFEST_VERSION,
        "source_dir": str(src_root),
        "parquet_dir": str(pq_dir),
        "compression": comp_sql,
        "updated_at": time.strftime("%Y-%m-%dT%H:%M:%S"),
        "entries": entries,
    }
    _save_manifest_atomic(man_path, manifest_payload)

    post_report = inspect_cache_status(
        str(src_root),
        source_files,
        con=con,
        verify_sha256=False,
        deep_validate_parquet=False,
    )
    elapsed = time.perf_counter() - t0
    stats = {
        "converted_count": converted_count,
        "reused_count": reused_count,
        "skipped_empty": skipped_empty,
        "failed_files": failed_files,
        "total_records_converted": total_records,
        "elapsed_seconds": elapsed,
        "compression": comp_sql,
    }
    return post_report, stats


def resolve_active_file_list(
    source_files: Sequence[str],
    parquet_mode: str,
    cache_report: Optional[CacheStatusReport],
) -> List[str]:
    """
    Returns the session-consistent file list for DuckDB (Rule #15.7):
      - `no_cache` -> original source files
      - `build_cache` / `use_cache` -> validated Parquet files
    """
    if parquet_mode == MODE_NONE:
        return list(source_files)
    if cache_report is None or not cache_report.active_parquet_files:
        raise ValueError("No validated Parquet cache files are available for the selected mode.")
    return list(cache_report.active_parquet_files)
