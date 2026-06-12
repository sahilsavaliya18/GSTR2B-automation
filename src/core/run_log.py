# =============================================================
#  run_log.py  —  Centralized logging + per-client CSV run log
# =============================================================

import csv
import logging
import os
from datetime import datetime
from logging.handlers import RotatingFileHandler
from pathlib import Path

import config

# ── Logger Setup ──────────────────────────────────────────────

_logger = logging.getLogger("gst_automation")
_logger.setLevel(logging.DEBUG)

# Console handler — INFO and above
_console = logging.StreamHandler()
_console.setLevel(logging.INFO)
_console.setFormatter(logging.Formatter(
    "%(asctime)s │ %(levelname)-7s │ %(message)s",
    datefmt="%H:%M:%S",
))
_logger.addHandler(_console)

# File handler — DEBUG and above, rotating 5 MB × 3 backups
_file_handler = RotatingFileHandler(
    config.LOG_FILE,
    maxBytes=5 * 1024 * 1024,
    backupCount=3,
    encoding="utf-8",
)
_file_handler.setLevel(logging.DEBUG)
_file_handler.setFormatter(logging.Formatter(
    "%(asctime)s │ %(levelname)-7s │ %(name)s │ %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
))
_logger.addHandler(_file_handler)


def get_logger(name: str = "gst_automation") -> logging.Logger:
    """Returns a child logger under the main gst_automation logger."""
    return _logger.getChild(name)


# ── CSV Run Log ───────────────────────────────────────────────

_CSV_HEADERS = [
    "timestamp",
    "client_id",
    "client_name",
    "status",          # SUCCESS / DOWNLOAD_FAIL / EMAIL_FAIL / LOGIN_FAIL / ERROR
    "download_path",
    "email_sent",      # True / False
    "error_message",
]


def _ensure_csv_header():
    """Create CSV file with headers if it doesn't exist."""
    csv_path = Path(config.CSV_LOG)
    if not csv_path.exists():
        with open(csv_path, "w", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)
            writer.writerow(_CSV_HEADERS)


def log_client_result(
    client_id: str,
    client_name: str,
    status: str,
    download_path: str = "",
    email_sent: bool = False,
    error_message: str = "",
):
    """Append one row to the CSV run log."""
    _ensure_csv_header()
    with open(config.CSV_LOG, "a", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow([
            datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            client_id,
            client_name,
            status,
            download_path,
            str(email_sent),
            error_message,
        ])


# ── Summary Printer ──────────────────────────────────────────

def print_summary(results: list[dict]):
    """
    Pretty-print a summary table after the batch run.
    Each dict: {client_id, client_name, status, error}
    """
    log = get_logger("summary")
    total       = len(results)
    success     = sum(1 for r in results if r["status"] == "SUCCESS")
    ims_req     = sum(1 for r in results if r["status"] == "IMS_REQUIRED")
    failed      = total - success - ims_req

    print("\n")
    print("=" * 72)
    print(f"  BATCH RUN COMPLETE — {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print("=" * 72)
    print(f"  {'CLIENT_ID':<20} {'CLIENT_NAME':<25} {'STATUS':<16}")
    print("-" * 72)

    for r in results:
        status = r["status"]
        if status == "SUCCESS":
            icon = "✅"
        elif status == "IMS_REQUIRED":
            icon = "⚠️ "
        else:
            icon = "❌"
        print(f"  {r['client_id']:<20} {r['client_name']:<25} {icon} {status}")
        if r.get("error"):
            print(f"  {'':>20} {'':>25}    └─ {r['error'][:50]}")

    print("-" * 72)
    print(
        f"  TOTAL: {total}  │  "
        f"✅ SUCCESS: {success}  │  "
        f"⚠️  IMS REQUIRED: {ims_req}  │  "
        f"❌ FAILED: {failed}"
    )
    if ims_req > 0:
        print()
        print("  ⚠️  IMS REQUIRED clients need manual portal action:")
        print("      Services > Returns > Invoice Management System (IMS)")
        print("      → Review invoices → Click 'Compute GSTR-2B' → Re-run script")
    print("=" * 72)
    print(f"  Detailed log: {config.CSV_LOG}")
    print()

    log.info(
        f"Batch complete: {success}/{total} succeeded, "
        f"{ims_req} IMS required, {failed} failed"
    )

