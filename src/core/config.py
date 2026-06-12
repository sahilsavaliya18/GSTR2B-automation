# =============================================================
#  config.py  —  All settings in one place. Edit this file only.
# =============================================================

import os
import sys
from pathlib import Path

try:
    from dotenv import load_dotenv
    # Load .env file from the root directory
    env_path = Path(__file__).parent.parent / '.env'
    if env_path.exists():
        load_dotenv(dotenv_path=env_path)
    else:
        load_dotenv()
except ImportError:
    pass  # python-dotenv not installed, fallback to environment variables

# ── Excel File ────────────────────────────────────────────────
# Default to data/working/GST_REGISTER.xlsx if not provided
EXCEL_PATH = os.getenv("EXCEL_PATH", str(Path(__file__).parent.parent / "data" / "working" / "GST_REGISTER.xlsx"))

# ── Expected Excel Column Names (must match exactly) ──────────
COL_CLIENT_NAME = "CLIENT_NAME"
COL_CLIENT_ID   = "CLIENT_ID"     # GSTIN / Registration Number
COL_USERNAME    = "USERNAME"
COL_PASSWORD    = "PASSWORD"
COL_MAIL_ID     = "MAIL_ID"
COL_RUN         = "RUN"           # Y = process this client, N = skip

import tempfile

# ── Folder Paths ──────────────────────────────────────────────
BASE_CLIENTS_PATH  = os.getenv("BASE_CLIENTS_PATH", str(Path(__file__).parent.parent / "data" / "clients"))
DOWNLOAD_TEMP_DIR  = os.path.join(tempfile.gettempdir(), "GSTR2B_Downloads_Temp")

# ── Gmail Settings ────────────────────────────────────────────
# Generate App Password at: https://myaccount.google.com/apppasswords
GMAIL_USER         = os.getenv("GMAIL_USER", "")
GMAIL_APP_PASSWORD = os.getenv("GMAIL_APP_PASSWORD", "")

# ── Timing ────────────────────────────────────────────────────
DELAY_BETWEEN_CLIENTS = 3      # seconds — prevents rate limiting on GST portal
PAGE_LOAD_TIMEOUT     = 30000  # ms — Playwright wait timeout

# ── Excel Download (Browser) ───────────────────────────────────
EXCEL_DOWNLOAD_TIMEOUT    = 180  # seconds — max wait for portal to generate Excel file
DOWNLOAD_PAGE_POLL_INTERVAL = 5  # seconds — how often to check if download link appeared

# ── Retry Settings ────────────────────────────────────────────
MAX_CAPTCHA_RETRIES = 3        # How many times to retry CAPTCHA per client
AUTO_FILL_CREDENTIALS = False  # False = type user/pass manually in browser

# -- Download Period Configuration ----------------------------------
# Set these to download a SPECIFIC period instead of auto-detecting.
# Leave as None/empty to auto-detect (previous month).
#
# Option 1: Specific month
#   DOWNLOAD_MONTH = 1         # January
#   DOWNLOAD_YEAR  = 2026
#
# Option 2: Entire quarter (downloads all 3 months)
#   DOWNLOAD_QUARTER = "Q4"    # Q1=Apr-Jun, Q2=Jul-Sep, Q3=Oct-Dec, Q4=Jan-Mar
#   DOWNLOAD_FY      = "2025-26"
#
# Option 3: Entire financial year (downloads all 12 months)
#   DOWNLOAD_ALL_MONTHS_FY = "2025-26"
#
# Priority: specific month > quarter > full FY > auto-detect
DOWNLOAD_MONTH = 4          # 1-12 or None for auto
DOWNLOAD_YEAR  = None          # e.g. 2026 or None for auto
DOWNLOAD_QUARTER = None        # "Q1", "Q2", "Q3", "Q4" or None
DOWNLOAD_FY = None             # "2025-26" or None
DOWNLOAD_ALL_MONTHS_FY = None  # "2025-26" or None (downloads all 12 months)

# -- GST Portal ------------------------------------------------
GST_LOGIN_URL = "https://services.gst.gov.in/services/login"

# ── Logging ───────────────────────────────────────────────────
APP_DIR     = getattr(sys, '_MEIPASS', os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
LOG_DIR     = os.path.join(APP_DIR, "logs")
SESSIONS_DIR = os.path.join(LOG_DIR, "sessions")
LOG_FILE    = os.path.join(LOG_DIR, "run_log.txt")
CSV_LOG     = os.path.join(LOG_DIR, "run_log.csv")
RUN_REPORT_DIR = LOG_DIR  # Excel run report saved here alongside other logs

# Auto-create log directory
Path(LOG_DIR).mkdir(parents=True, exist_ok=True)
Path(SESSIONS_DIR).mkdir(parents=True, exist_ok=True)
