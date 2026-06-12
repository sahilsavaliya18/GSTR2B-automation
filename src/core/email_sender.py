# =============================================================
#  email_sender.py  —  Send GSTR-2B file to client via Gmail
# =============================================================

import yagmail
from pathlib import Path
from typing import Any

from run_log import get_logger

log = get_logger("email_sender")


def create_smtp_connection(gmail_user: str, gmail_app_password: str):
    """
    Create a reusable yagmail SMTP connection.
    Call this once before the batch loop, then pass the
    connection to send_gstr2b_email() for each client.

    Returns: yagmail.SMTP instance or None on failure.
    """
    try:
        yag = yagmail.SMTP(gmail_user, gmail_app_password)
        log.info(f"SMTP connection established for {gmail_user}")
        return yag
    except Exception as e:
        log.error(f"Failed to create SMTP connection: {e}")
        return None


def send_gstr2b_email(
    to_email: str,
    attachment_path: Path,
    month_name: str,       # e.g. "APRIL"
    year: int,             # e.g. 2026
    client_id: str = "",   # GSTIN / Registration Number
    client_name: str = "", # Client display name
    smtp: Any = None,      # Pre-created yagmail.SMTP instance
    gmail_user: str = "",  # Only needed if smtp is None
    gmail_app_password: str = "",  # Only needed if smtp is None
    custom_subject: str | None = None,
    custom_body: str | None = None,
) -> bool:
    """
    Sends GSTR-2B file to client.

    Subject : YOUR GSTR2B DATA FOR APRIL_2026 - CLIENT_ID
    Body    : Dear CLIENT_NAME,
              PFA
              GSTR_2B excel

    Uses a pre-created SMTP connection if provided,
    otherwise creates a new one.

    Returns True on success, False on failure (never crashes the batch).
    """
    # ── Validate attachment exists ─────────────────────────────
    attachment = Path(attachment_path)
    if not attachment.exists():
        log.error(
            f"[{client_id}] {client_name} — Attachment not found: {attachment}"
        )
        return False

    # ── Build email ────────────────────────────────────────────
    if custom_subject:
        subject = custom_subject.replace("{CLIENT_NAME}", client_name).replace("{MONTH_NAME}", month_name).replace("{YEAR}", str(year)).replace("{CLIENT_ID}", client_id)
    else:
        subject = f"YOUR GSTR2B DATA FOR {month_name}_{year} - {client_id}"
        
    if custom_body:
        body = custom_body.replace("{CLIENT_NAME}", client_name).replace("{MONTH_NAME}", month_name).replace("{YEAR}", str(year)).replace("{CLIENT_ID}", client_id)
    else:
        body = (
            f"Dear {client_name},\n\n"
            f"PFA\n"
            f"GSTR_2B excel\n\n"
            f"Regards"
        )

    # ── Get or create SMTP connection ──────────────────────────
    yag = smtp
    if yag is None:
        if not gmail_user or not gmail_app_password:
            log.error(
                f"[{client_id}] {client_name} — No SMTP connection and no "
                f"Gmail credentials provided"
            )
            return False
        yag = create_smtp_connection(gmail_user, gmail_app_password)
        if yag is None:
            return False

    # ── Send ───────────────────────────────────────────────────
    try:
        yag.send(
            to          = to_email,
            subject     = subject,
            contents    = body,
            attachments = str(attachment),
        )
        log.info(
            f"[{client_id}] {client_name} — Email sent to {to_email}"
        )
        return True

    except Exception as e:
        log.error(
            f"[{client_id}] {client_name} — Email FAILED to {to_email}: {e}"
        )
        return False