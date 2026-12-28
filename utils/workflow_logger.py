r"""
Stage-Wise Structured Audit Logger & Atomic Checkpoint Store.

Writes both readable `.log` files and structured `.jsonl` execution traces
under `<base_dir>/logs/`, and stores resumable task checkpoints atomically
under `<output_dir>/checkpoints/<task_id>/checkpoint.json`.
"""

from __future__ import annotations

import json
import logging
import os
import time
from logging.handlers import RotatingFileHandler
from pathlib import Path
from typing import Any, Dict, List, Optional

from models.task_models import CheckpointState


class WorkflowLogger:
    """Task-scoped structured logger writing text log + JSONL audit trail."""

    def __init__(self, task_id: str, logs_dir: Path) -> None:
        self.task_id = task_id
        self.logs_dir = Path(logs_dir)
        self.logs_dir.mkdir(parents=True, exist_ok=True)
        self.text_log_path = self.logs_dir / f"{task_id}.log"
        self.jsonl_log_path = self.logs_dir / f"{task_id}.jsonl"

        self._logger = logging.getLogger(f"uppcl.workflow.{task_id}")
        self._logger.setLevel(logging.INFO)
        if not self._logger.handlers:
            fh = RotatingFileHandler(
                self.text_log_path, maxBytes=5 * 1024 * 1024, backupCount=3, encoding="utf-8"
            )
            fh.setFormatter(logging.Formatter("%(asctime)s | %(levelname)s | %(message)s"))
            self._logger.addHandler(fh)
            self._logger.propagate = False

    def log(
        self,
        stage: str,
        message: str,
        level: str = "INFO",
        extra: Optional[Dict[str, Any]] = None,
    ) -> None:
        lvl = level.upper()
        formatted = f"[{stage}] {message}"
        getattr(self._logger, lvl.lower(), self._logger.info)(formatted)
        rec: Dict[str, Any] = {
            "timestamp": time.strftime("%Y-%m-%d %H:%M:%S"),
            "task_id": self.task_id,
            "stage": stage,
            "level": lvl,
            "message": message,
        }
        if extra:
            rec["extra"] = extra
        try:
            with open(self.jsonl_log_path, "a", encoding="utf-8") as fh:
                fh.write(json.dumps(rec, default=str) + "\n")
        except OSError:
            pass

    def close(self) -> None:
        for h in list(self._logger.handlers):
            try:
                h.flush()
                h.close()
            except Exception:
                pass
            self._logger.removeHandler(h)


def checkpoint_dir(output_dir: Path, task_id: str) -> Path:
    return Path(output_dir) / "checkpoints" / task_id


def checkpoint_file_path(output_dir: Path, task_id: str) -> Path:
    return checkpoint_dir(output_dir, task_id) / "checkpoint.json"


def save_checkpoint(output_dir: Path, state: CheckpointState) -> Path:
    """Atomically persists `CheckpointState` to JSON (`.tmp` -> replace)."""
    state.last_updated_at = time.strftime("%Y-%m-%d %H:%M:%S")
    cp_path = checkpoint_file_path(output_dir, state.task_id)
    cp_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = cp_path.with_suffix(".json.tmp")
    tmp_path.write_text(state.model_dump_json(indent=2), encoding="utf-8")
    os.replace(tmp_path, cp_path)
    return cp_path


def load_checkpoint(output_dir: Path, task_id: str) -> Optional[CheckpointState]:
    """Loads persisted `CheckpointState` by `task_id`."""
    cp_path = checkpoint_file_path(output_dir, task_id)
    if not cp_path.is_file():
        return None
    raw = cp_path.read_text(encoding="utf-8")
    return CheckpointState.model_validate_json(raw)


def list_checkpoints(output_dir: Path) -> List[Dict[str, Any]]:
    """Lists persisted task checkpoints sorted newest first."""
    base = Path(output_dir) / "checkpoints"
    if not base.is_dir():
        return []
    items: List[Dict[str, Any]] = []
    for p in base.glob("*/checkpoint.json"):
        try:
            data = json.loads(p.read_text(encoding="utf-8"))
            items.append(
                {
                    "task_id": data.get("task_id", p.parent.name),
                    "overall_status": data.get("overall_status", ""),
                    "last_updated_at": data.get("last_updated_at", ""),
                    "completed_stages": data.get("completed_stages", []),
                    "prompt": (data.get("request") or {}).get("prompt", ""),
                    "path": str(p),
                }
            )
        except Exception:
            continue
    return sorted(items, key=lambda x: x["last_updated_at"], reverse=True)
