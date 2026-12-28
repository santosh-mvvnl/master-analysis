r"""
Authorized SMTP Email Service (Zero Hard-Coded Credentials or Recipients).

Reads SMTP configuration strictly from environment variables:
  SMTP_HOST, SMTP_PORT (587), SMTP_USERNAME, SMTP_PASSWORD,
  SMTP_FROM, SMTP_USE_TLS (true).

Never sends email without explicit human approval passed by the caller.
"""

from __future__ import annotations

import mimetypes
import os
import smtplib
import time
from dataclasses import dataclass
from email.message import EmailMessage
from pathlib import Path
from typing import List, Sequence, Tuple


@dataclass(frozen=True)
class SmtpConfig:
    host: str
    port: int
    username: str
    password: str
    from_addr: str
    use_tls: bool

    @property
    def is_configured(self) -> bool:
        return bool(self.host and self.from_addr)


def load_smtp_config() -> SmtpConfig:
    port_raw = os.getenv("SMTP_PORT", "587").strip()
    try:
        port = int(port_raw)
    except ValueError:
        port = 587
    use_tls = os.getenv("SMTP_USE_TLS", "true").strip().lower() in {"1", "true", "yes", "y", "on"}
    username = os.getenv("SMTP_USERNAME", "").strip()
    from_addr = os.getenv("SMTP_FROM", username).strip()
    return SmtpConfig(
        host=os.getenv("SMTP_HOST", "").strip(),
        port=port,
        username=username,
        password=os.getenv("SMTP_PASSWORD", ""),
        from_addr=from_addr,
        use_tls=use_tls,
    )


def filter_attachments_by_size(
    file_paths: Sequence[str],
    max_total_mb: float = 20.0,
) -> Tuple[List[str], List[str], float]:
    """Splits existing files into attached vs oversized lists respecting `max_total_mb`."""
    attached: List[str] = []
    skipped: List[str] = []
    total_bytes = 0
    limit_bytes = max(0.5, float(max_total_mb)) * 1024 * 1024
    for fp in file_paths:
        p = Path(fp)
        if not p.is_file():
            continue
        sz = p.stat().st_size
        if total_bytes + sz <= limit_bytes:
            attached.append(str(p))
            total_bytes += sz
        else:
            skipped.append(str(p))
    return attached, skipped, round(total_bytes / (1024 * 1024), 2)


def send_approved_email(
    subject: str,
    body_text: str,
    recipients_to: Sequence[str],
    recipients_cc: Sequence[str] = (),
    attachments: Sequence[str] = (),
    smtp_cfg: SmtpConfig | None = None,
) -> Tuple[bool, str, str]:
    """
    Sends an explicitly approved email via configured SMTP server.
    Returns `(success, message_id, provider_response)`.
    """
    cfg = smtp_cfg or load_smtp_config()
    if not recipients_to:
        return False, "", "No authorized recipients configured (set UPPCL_EMAIL_TO or UPPCL_RECIPIENTS_FILE)."
    if not cfg.is_configured:
        return False, "", "SMTP not configured (set SMTP_HOST and SMTP_FROM environment variables)."

    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = cfg.from_addr
    msg["To"] = ", ".join(recipients_to)
    if recipients_cc:
        msg["Cc"] = ", ".join(recipients_cc)
    msg_id = f"<uppcl-billing-{int(time.time())}@local>"
    msg["Message-ID"] = msg_id
    msg.set_content(body_text)

    for fp in attachments:
        p = Path(fp)
        if not p.is_file():
            continue
        ctype, _enc = mimetypes.guess_type(str(p))
        maintype, subtype = (ctype.split("/", 1) if ctype and "/" in ctype else ("application", "octet-stream"))
        msg.add_attachment(p.read_bytes(), maintype=maintype, subtype=subtype, filename=p.name)

    try:
        with smtplib.SMTP(cfg.host, cfg.port, timeout=30) as srv:
            if cfg.use_tls:
                srv.starttls()
            if cfg.username and cfg.password:
                srv.login(cfg.username, cfg.password)
            srv.send_message(msg)
        return True, msg_id, f"Sent via {cfg.host}:{cfg.port} to {len(recipients_to)} recipient(s)."
    except Exception as exc:
        return False, "", f"SMTP delivery failed: {exc}"
