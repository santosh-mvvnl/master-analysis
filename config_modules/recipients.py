r"""
Authorized Email Recipient Registry (Rule #4 — Zero Invented Email Addresses).

Loads recipient lists strictly from environment variables (`UPPCL_EMAIL_TO`,
`UPPCL_EMAIL_CC`) or an authorized JSON file (`UPPCL_RECIPIENTS_FILE`).
Never invents, guesses, or hard-codes real/dummy recipient email addresses.
"""

from __future__ import annotations

import json
import logging
import os
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import List, Optional

logger = logging.getLogger(__name__)

_EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")


@dataclass(frozen=True)
class RecipientConfig:
    """Authorized recipients for official billing performance circulation."""

    to: List[str] = field(default_factory=list)
    cc: List[str] = field(default_factory=list)
    source: str = "unconfigured"

    @property
    def is_configured(self) -> bool:
        return bool(self.to)


def _filter_valid_emails(items: List[str]) -> List[str]:
    valid: List[str] = []
    seen = set()
    for raw in items:
        addr = str(raw or "").strip()
        low = addr.lower()
        if addr and _EMAIL_RE.match(addr) and low not in seen:
            seen.add(low)
            valid.append(addr)
    return valid


def _parse_csv_emails(raw: str) -> List[str]:
    if not raw or not raw.strip():
        return []
    return _filter_valid_emails(re.split(r"[,;\s]+", raw.strip()))


def load_authorized_recipients(recipients_file: Optional[str] = None) -> RecipientConfig:
    """Loads authorized TO/CC lists from optional JSON file or env vars."""
    path_str = (recipients_file or os.getenv("UPPCL_RECIPIENTS_FILE", "")).strip()
    if path_str:
        p = Path(path_str)
        if p.is_file():
            try:
                data = json.loads(p.read_text(encoding="utf-8"))
                if isinstance(data, dict):
                    to_list = _filter_valid_emails(list(data.get("to") or []))
                    cc_list = _filter_valid_emails(list(data.get("cc") or []))
                    return RecipientConfig(to=to_list, cc=cc_list, source=str(p))
            except Exception as exc:
                logger.warning("Failed to read authorized recipients file %s: %s", p, exc)
        else:
            logger.warning("Configured recipients file not found: %s", p)

    env_to = _parse_csv_emails(os.getenv("UPPCL_EMAIL_TO", ""))
    env_cc = _parse_csv_emails(os.getenv("UPPCL_EMAIL_CC", ""))
    if env_to or env_cc:
        return RecipientConfig(to=env_to, cc=env_cc, source="environment")
    return RecipientConfig(to=[], cc=[], source="unconfigured")
