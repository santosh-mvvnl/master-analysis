r"""
Localhost-Bound On-Demand Hyperlink Download Server (Rules #6 & #13.9).

Serves genuine clickable `<a href>` download links inside Streamlit summary tables
without pre-generating gigabytes of static files. Each hyperlink carries an opaque
UUID token mapped server-side to immutable filter criteria — zero SQL or filesystem
paths are ever accepted from the URL.

On click:
  1. Executes DuckDB export (native COPY CSV/CSV.GZ or streaming write_only .xlsx)
  2. Verifies strict 1:1 row count parity (`verify_count_parity`)
  3. Streams file straight to the browser and cleans up temporary disk artifacts
"""

from __future__ import annotations

import logging
import re
import tempfile
import threading
import uuid
from collections import OrderedDict
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence
from urllib.parse import urlparse

from dataclasses import replace as dc_replace
from config import CONFIG
from duckdb_pivot_engine import (
    build_detail_sql,
    count_matching_rows,
    export_query_to_csv_native,
    export_query_to_excel_streaming,
    get_duckdb_connection,
    register_division_mapping,
    select_export_format,
    verify_count_parity,
)

logger = logging.getLogger(__name__)

_MAX_TOKENS = 4000
_REGISTRY_LOCK = threading.Lock()
_TOKEN_REGISTRY: "OrderedDict[str, Dict[str, Any]]" = OrderedDict()

_SERVER_LOCK = threading.Lock()
_SERVER: Optional[ThreadingHTTPServer] = None
_SERVER_PORT: Optional[int] = None


def _safe_filename(raw: str, fallback: str = "uppcl_detail_list") -> str:
    clean = re.sub(r"[^a-zA-Z0-9._-]+", "_", str(raw or "")).strip("._-")
    return (clean[:110] if clean else fallback)


class _DownloadHandler(BaseHTTPRequestHandler):
    def log_message(self, format: str, *args: Any) -> None:  # noqa: A002
        logger.debug("download_server: " + format, *args)

    def do_GET(self) -> None:  # noqa: N802
        parsed = urlparse(self.path)
        if parsed.path == "/health":
            self.send_response(200)
            self.send_header("Content-Type", "text/plain")
            self.end_headers()
            self.wfile.write(b"ok")
            return

        if not parsed.path.startswith("/download/"):
            self.send_error(404, "Not found")
            return

        token = parsed.path[len("/download/") :].strip()
        with _REGISTRY_LOCK:
            payload = _TOKEN_REGISTRY.get(token)
        if not payload:
            self.send_error(404, "Download link expired or invalid. Please re-run the query.")
            return

        file_list: List[str] = payload["file_list"]
        filters: List[Dict[str, Any]] = payload["filters"]
        custom_pred: str = payload["custom_predicate"]
        mapping_path: str = payload["mapping_path"]
        requested_fmt: str = payload["requested_format"]
        filename_stem: str = payload["filename_stem"]
        expected_override: Optional[int] = payload.get("expected_count")
        case_ins: bool = bool(payload.get("case_insensitive", CONFIG.case_insensitive_filters))
        eff_cfg = dc_replace(CONFIG, case_insensitive_filters=case_ins)

        con = get_duckdb_connection(db_path=":memory:")
        tmp_path: Optional[Path] = None
        try:
            if mapping_path:
                register_division_mapping(con, mapping_path, config=eff_cfg)
            else:
                con.execute(
                    "CREATE OR REPLACE TABLE div_map "
                    "(DIV_CODE VARCHAR, DIVISION_NAME VARCHAR, CIRCLE_NAME VARCHAR, "
                    "ZONE_NAME VARCHAR, DISCOM VARCHAR, DISTRICT VARCHAR)"
                )

            detail_sql, detail_params = build_detail_sql(
                file_list=file_list,
                filters=filters,
                custom_predicate=custom_pred,
                config=eff_cfg,
            )

            req_norm = str(requested_fmt or "csv").lower().strip()
            if req_norm in ("csv", "csv.gz"):
                resolved_fmt = req_norm
                expected_cnt = int(expected_override) if expected_override is not None else None
            else:
                expected_cnt = (
                    int(expected_override)
                    if expected_override is not None
                    else count_matching_rows(
                        con,
                        file_list=file_list,
                        filters=filters,
                        custom_predicate=custom_pred,
                        config=eff_cfg,
                    )
                )
                col_desc = con.execute(f"DESCRIBE {detail_sql} LIMIT 0", detail_params).fetchall()
                col_count = len(col_desc)
                resolved_fmt, _notice = select_export_format(expected_cnt, col_count, requested_fmt, config=eff_cfg)

            with tempfile.NamedTemporaryFile(
                prefix="uppcl_dl_",
                suffix=f".{resolved_fmt}",
                delete=False,
            ) as tmp:
                tmp_path = Path(tmp.name)

            if resolved_fmt == "csv":
                actual_cnt, elapsed = export_query_to_csv_native(con, detail_sql, detail_params, tmp_path, compress_gzip=False)
                mime = "text/csv; charset=utf-8"
            elif resolved_fmt == "csv.gz":
                actual_cnt, elapsed = export_query_to_csv_native(con, detail_sql, detail_params, tmp_path, compress_gzip=True)
                mime = "application/gzip"
            else:
                actual_cnt, elapsed = export_query_to_excel_streaming(con, detail_sql, detail_params, tmp_path, config=CONFIG)
                mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

            if expected_cnt is None:
                expected_cnt = actual_cnt
            parity_ok, parity_msg = verify_count_parity(expected_cnt, actual_cnt, label=filename_stem)
            dl_name = f"{_safe_filename(filename_stem)}_{actual_cnt}_consumers.{resolved_fmt}"
            file_size = tmp_path.stat().st_size

            self.send_response(200)
            self.send_header("Content-Type", mime)
            self.send_header("Content-Disposition", f'attachment; filename="{dl_name}"')
            self.send_header("Content-Length", str(file_size))
            self.send_header("X-Row-Count", str(actual_cnt))
            self.send_header("X-Parity-Status", "OK" if parity_ok else "MISMATCH")
            self.send_header("X-Export-Elapsed-Sec", f"{elapsed:.2f}")
            self.send_header("X-Parity-Message", parity_msg)
            self.end_headers()

            with open(tmp_path, "rb") as fh:
                while True:
                    chunk = fh.read(64 * 1024)
                    if not chunk:
                        break
                    self.wfile.write(chunk)
        except (BrokenPipeError, ConnectionResetError):
            logger.debug("Client closed download stream early.")
        except Exception as exc:
            logger.exception("Hyperlink download failed for token %s", token)
            try:
                self.send_error(500, f"Export failed: {exc}")
            except Exception:
                pass
        finally:
            con.close()
            if tmp_path and tmp_path.exists():
                try:
                    tmp_path.unlink()
                except OSError:
                    pass


def ensure_download_server() -> int:
    """Starts the configurable localhost/LAN ephemeral HTTP server once per process and returns its port."""
    global _SERVER, _SERVER_PORT
    with _SERVER_LOCK:
        if _SERVER is not None and _SERVER_PORT is not None:
            return _SERVER_PORT
        bind_host = CONFIG.download_bind_host or "127.0.0.1"
        srv = ThreadingHTTPServer((bind_host, 0), _DownloadHandler)
        srv.daemon_threads = True
        port = int(srv.server_address[1])
        t = threading.Thread(target=srv.serve_forever, daemon=True, name="uppcl-download-server")
        t.start()
        _SERVER = srv
        _SERVER_PORT = port
        logger.info("On-demand hyperlink download server listening on http://%s:%d", bind_host, port)
        return port


def _public_base_url(port: int) -> str:
    if CONFIG.download_base_url:
        return CONFIG.download_base_url.rstrip("/")
    host = CONFIG.download_bind_host or "127.0.0.1"
    if host == "0.0.0.0":
        host = "127.0.0.1"
    return f"http://{host}:{port}"


def register_download_link(
    file_list: Sequence[str],
    filters: Sequence[Dict[str, Any]],
    custom_predicate: str = "",
    mapping_path: str = "",
    requested_format: str = "csv",
    filename_stem: str = "uppcl_detail_list",
    expected_count: Optional[int] = None,
    case_insensitive: Optional[bool] = None,
) -> str:
    """Registers an immutable filter slice and returns its clickable download URL."""
    port = ensure_download_server()
    token = uuid.uuid4().hex
    payload = {
        "file_list": list(file_list),
        "filters": list(filters),
        "custom_predicate": str(custom_predicate or ""),
        "mapping_path": str(mapping_path or ""),
        "requested_format": str(requested_format or "csv"),
        "filename_stem": _safe_filename(filename_stem),
        "expected_count": int(expected_count) if expected_count is not None else None,
        "case_insensitive": CONFIG.case_insensitive_filters if case_insensitive is None else bool(case_insensitive),
    }
    with _REGISTRY_LOCK:
        _TOKEN_REGISTRY[token] = payload
        while len(_TOKEN_REGISTRY) > _MAX_TOKENS:
            _TOKEN_REGISTRY.popitem(last=False)
    return f"{_public_base_url(port)}/download/{token}"
