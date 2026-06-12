# =============================================================
#  main.py  --  GST GSTR-2B Automation Orchestrator (Hybrid v2)
#
#  Architecture:
#    - Browser (Playwright) for login + CAPTCHA + Excel download
#    - API (curl_cffi) for session verification + IMS pre-check
#
#  What's new vs v1:
#    - Downloads the real Excel file (.xlsx) from the portal UI
#      instead of converting from JSON
#    - IMS pre-check: if GSTR-2B isn't ready because CA hasn't
#      completed IMS portal action, client is flagged as
#      IMS_REQUIRED with a clear message (no crash)
#    - Post-run Excel report in logs/ with color-coded status
#      for every client
#
#  Usage:
#    python main.py                        # Run all clients RUN=Y
#    python main.py --skip-email           # Download only, no email
#    python main.py --client "BAJARANG"    # One client only
#    python main.py --month 3 --year 2026  # Override month/year
#    python main.py --skip-ims-check       # Skip API pre-check
#    python main.py --help
# =============================================================

import argparse
import sys
import os
import json
import traceback

from loguru import logger as log  # type: ignore
import time
import concurrent.futures
from datetime import datetime
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent))

from core import config
from core.run_log import get_logger, log_client_result, print_summary
from core.file_manager import (
    get_download_month_year,
    get_client_save_dir,
    move_to_client_folder,
    cleanup_temp_dir,
)
from core.email_sender import create_smtp_connection, send_gstr2b_email
from core.gst_portal import (
    BrowserManager,
    check_portal_online,
    login_and_get_page,
    download_gstr2b_excel,
    IMSRequiredError,
)
from core.gst_api import GSTApiClient
from core.json_to_excel import convert_gstr2b_json_to_excel
from core.run_report import generate_run_report

log = get_logger("main")


# ── CLI Argument Parser ───────────────────────────────────────

def parse_args():
    parser = argparse.ArgumentParser(
        description="GST GSTR-2B Automation -- Download Excel & Email",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "Examples:\n"
            "  python main.py                         # All clients RUN=Y\n"
            "  python main.py --skip-email             # Download only\n"
            '  python main.py --client "BAJARANG"      # One client\n'
            "  python main.py --month 3 --year 2026    # Override month/year\n"
            "  python main.py --skip-ims-check         # No API pre-check\n"
        ),
    )
    parser.add_argument(
        "--month", type=int, default=None,
        help="Override download month (1-12). Default: previous month.",
    )
    parser.add_argument(
        "--year", type=int, default=None,
        help="Override download year. Default: auto-detect.",
    )
    parser.add_argument(
        "--client", type=str, default=None,
        help="Process only a specific client by CLIENT_NAME.",
    )
    parser.add_argument(
        "--skip-email", action="store_true",
        help="Download and save files, but do not send emails.",
    )
    parser.add_argument(
        "--skip-ims-check", action="store_true",
        help=(
            "Skip the API-level IMS pre-check. "
            "The browser download page will still detect IMS issues."
        ),
    )
    parser.add_argument(
        "--excel-path", type=str, default=None,
        help="Override the client register excel path.",
    )
    parser.add_argument(
        "--payload-file", type=str, default=None,
        help="Path to a JSON payload file for mailing automation configs.",
    )
    return parser.parse_args()


# ── Session Caching ──────────────────────────────────────────

def save_session(client_id: str, cookies: dict, auth_token: str, user_agent: str):
    """Save session data to a local file."""
    if not client_id or client_id == "N/A":
        return
    safe_id = client_id.replace("/", "_").replace("\\", "_")
    session_file = Path(config.SESSIONS_DIR) / f"{safe_id}.json"
    data = {
        "cookies": cookies,
        "auth_token": auth_token,
        "user_agent": user_agent,
        "timestamp": time.time()
    }
    try:
        with open(session_file, "w", encoding="utf-8") as f:
            json.dump(data, f)
        log.debug(f"[{client_id}] Session saved to cache.")
    except Exception as e:
        log.warning(f"[{client_id}] Failed to save session: {e}")

def load_session(client_id: str) -> dict | None:
    """Load session data if it exists and is less than 2 hours old."""
    if not client_id or client_id == "N/A":
        return None
    safe_id = client_id.replace("/", "_").replace("\\", "_")
    session_file = Path(config.SESSIONS_DIR) / f"{safe_id}.json"
    
    if not session_file.exists():
        return None
        
    try:
        with open(session_file, "r", encoding="utf-8") as f:
            data = json.load(f)
            
        # GST portal sessions expire in 2-3 hours. Invalidate cache if > 2 hours old (7200s)
        if time.time() - data.get("timestamp", 0) > 7200:
            log.debug(f"[{client_id}] Cached session expired.")
            session_file.unlink(missing_ok=True)
            return None
            
        log.info(f"[{client_id}] Loaded cached session.")
        return data
    except Exception as e:
        log.warning(f"[{client_id}] Failed to load session: {e}")
        return None


# ── Client Loader ─────────────────────────────────────────────

def load_clients(excel_path: str, single_client: str = "") -> pd.DataFrame:
    """Read client list from Excel and filter for RUN=Y."""
    log.info(f"Reading client list from: {excel_path}")

    try:
        df = pd.read_excel(excel_path, engine="openpyxl")
    except Exception as e:
        log.error(f"Error reading Excel: {e}")
        sys.exit(1)

    required_cols = [
        config.COL_CLIENT_NAME,
        config.COL_USERNAME,
        config.COL_PASSWORD,
        config.COL_MAIL_ID,
        config.COL_RUN,
    ]
    missing = [c for c in required_cols if c not in df.columns]
    if missing:
        log.error(f"Missing columns in Excel: {missing}")
        log.error(f"Available columns: {list(df.columns)}")
        sys.exit(1)

    for col in required_cols:
        df[col] = df[col].astype(str).str.strip()  # type: ignore

    df = df[df[config.COL_RUN].astype(str).str.upper() == "Y"]  # type: ignore

    if df.empty:  # type: ignore
        log.warning("No clients marked with RUN=Y in the Excel file.")
        sys.exit(0)

    if single_client:
        df = df[df[config.COL_CLIENT_NAME].astype(str).str.upper() == single_client.upper()]  # type: ignore
        if df.empty:  # type: ignore
            log.error(f"Client '{single_client}' not found or not marked RUN=Y")
            sys.exit(1)

    log.info(f"Found {len(df)} client(s) to process")
    return df.reset_index(drop=True)  # type: ignore


# ── Period Resolver ───────────────────────────────────────────

def get_download_periods(args) -> list[tuple[int, int, str]]:
    """
    Resolve which (month, year, month_name) periods to download.
    Priority: CLI args > config quarter > config FY > config month > auto-detect.
    Returns list of (month, year, month_name) tuples.
    """
    from datetime import datetime as _dt

    QUARTER_MONTHS = {
        "Q1": [4, 5, 6],
        "Q2": [7, 8, 9],
        "Q3": [10, 11, 12],
        "Q4": [1, 2, 3],
    }

    if args.month and args.year:
        m, y = args.month, args.year
        name = _dt(y, m, 1).strftime("%B").upper()
        return [(m, y, name)]

    if config.DOWNLOAD_MONTH and config.DOWNLOAD_YEAR:
        m, y = config.DOWNLOAD_MONTH, config.DOWNLOAD_YEAR
        name = _dt(y, m, 1).strftime("%B").upper()
        return [(m, y, name)]

    if config.DOWNLOAD_QUARTER and config.DOWNLOAD_FY:
        q = config.DOWNLOAD_QUARTER.upper()
        fy = config.DOWNLOAD_FY
        fy_start = int(fy.split("-")[0])
        months = QUARTER_MONTHS.get(q, [])
        if not months:
            log.error(f"Invalid quarter: {q}. Use Q1, Q2, Q3, or Q4.")
            sys.exit(1)
        periods = []
        for m in months:
            y = fy_start if m >= 4 else fy_start + 1
            name = _dt(y, m, 1).strftime("%B").upper()
            periods.append((m, y, name))
        return periods

    if config.DOWNLOAD_ALL_MONTHS_FY:
        fy = config.DOWNLOAD_ALL_MONTHS_FY
        fy_start = int(fy.split("-")[0])
        periods = []
        for m in [4, 5, 6, 7, 8, 9, 10, 11, 12, 1, 2, 3]:
            y = fy_start if m >= 4 else fy_start + 1
            name = _dt(y, m, 1).strftime("%B").upper()
            periods.append((m, y, name))
        return periods

    dl_month, dl_year, month_name, _ = get_download_month_year()
    return [(dl_month, dl_year, month_name)]


# ── IMS Pre-check (API Level) ─────────────────────────────────

def api_ims_precheck(
    cookies: dict,
    auth_token: str,
    user_agent: str,
    periods: list[tuple[int, int, str]],
    client_id: str,
    client_name: str,
) -> tuple[str, str]:
    """
    Use GSTApiClient to check readiness for all requested periods.
    Returns ('READY' | 'IMS_REQUIRED' | 'NOT_AVAILABLE', detail_message).
    """
    api = GSTApiClient(cookies, auth_token, user_agent)

    if not api.verify_session():
        return "SESSION_FAIL", "Session verification failed after login"

    for month, year, month_name in periods:
        status = api.check_gstr2b_ready(month, year)
        log.info(
            f"[{client_id}] IMS pre-check for {month_name} {year}: {status}"
        )
        if status == "IMS_REQUIRED":
            return "IMS_REQUIRED", (
                f"GSTR-2B for {month_name} {year} requires IMS portal action. "
                f"Please visit IMS portal for {client_name} ({client_id}), "
                f"review invoices, and click 'Compute GSTR-2B'."
            )
        if status == "NOT_AVAILABLE":
            return "NOT_AVAILABLE", (
                f"GSTR-2B for {month_name} {year} is not yet available. "
                f"It may not have been generated yet (generated on 14th of month)."
            )

    api.logout()
    return "READY", ""


# ── Main Orchestration ────────────────────────────────────────

def main():
    args = parse_args()

    # Load Payload
    payload = {}
    if args.payload_file and Path(args.payload_file).exists():
        import json
        with open(args.payload_file, "r", encoding="utf-8") as f:
            payload = json.load(f)
        
        # Override skip-email based on payload toggle
        automate_mailing = payload.get("automate_mailing", False)
        if automate_mailing:
            args.skip_email = False
        else:
            args.skip_email = True

    periods = get_download_periods(args)
    period_str = ", ".join(f"{name} {yr}" for _, yr, name in periods)
    log.info(f"Download period(s): {period_str}")

    excel_path = args.excel_path or config.EXCEL_PATH
    clients_df = load_clients(excel_path, args.client or "")

    if not check_portal_online():
        log.error("GST portal appears to be offline or unreachable.")
        raise Exception("The Government GST portal is currently offline or unreachable. Please try again later.")

    smtp = None
    if not args.skip_email:
        gmail_user = payload.get("gmail_address") or config.GMAIL_USER
        gmail_pass = payload.get("gmail_app_password") or config.GMAIL_APP_PASSWORD
        
        if not gmail_user or not gmail_pass:
            log.error("Gmail credentials missing.")
            raise Exception("Automate Mailing is enabled, but no Gmail Address or App Password was provided!")

        smtp = create_smtp_connection(gmail_user, gmail_pass)
        if smtp is None:
            log.error("Could not connect to Gmail SMTP.")
            raise Exception("Failed to connect to Gmail SMTP. Please check your App Password and email address.")

    # ── Results tracker (used for run report) ────────────────
    results = []
    
    # ── Background Task Executor for Emails ──────────────────
    # We use a ThreadPoolExecutor so that email dispatching doesn't
    # pause the main loop, allowing the next CAPTCHA to spawn instantly.
    email_executor = concurrent.futures.ThreadPoolExecutor(max_workers=5)
    
    def background_email_task(res_dict, email_kwargs):
        """Task that runs in the background to send the email."""
        client_id = email_kwargs.get("client_id")
        try:
            log.info(f"[{client_id}] Starting background email dispatch...")
            success = send_gstr2b_email(**email_kwargs)
            res_dict["email_sent"] = success
            if not success:
                res_dict["status"] = "EMAIL_FAIL"
                res_dict["error"] = "Email sending failed"
            else:
                res_dict["status"] = "SUCCESS"
        except Exception as e:
            log.error(f"[{client_id}] Background email error: {e}")
            res_dict["status"] = "EMAIL_FAIL"
            res_dict["error"] = f"Background email error: {e}"

    print(f"\n{'=' * 65}")
    print(f"  GSTR-2B Download  —  Browser Login + Browser Excel Download")
    print(f"  Clients: {len(clients_df)}  |  Period(s): {period_str}")
    print(f"  Email  : {'SKIP' if args.skip_email else 'ENABLED'}")
    print(f"  IMS check: {'SKIP (--skip-ims-check)' if args.skip_ims_check else 'ENABLED'}")
    print(f"{'=' * 65}\n")

    with BrowserManager() as bm:
        for client_num, (idx, row) in enumerate(clients_df.iterrows(), start=1):
            client_name = str(row[config.COL_CLIENT_NAME])
            client_id   = str(row[config.COL_CLIENT_ID]) if config.COL_CLIENT_ID in clients_df.columns else "N/A"
            if client_id.lower() == "nan":
                client_id = "N/A"
            username = str(row[config.COL_USERNAME])
            password = str(row[config.COL_PASSWORD])
            mail_id  = str(row[config.COL_MAIL_ID])
            total    = len(clients_df)
            ts_now   = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

            print(f"\n{'-' * 65}")
            log.info(
                f"[{client_num}/{total}] Processing: "
                f"{client_name} ({client_id})"
            )

            result: dict = {
                "client_id":   client_id,
                "client_name": client_name,
                "periods":     [f"{name} {yr}" for _, yr, name in periods],
                "status":      "ERROR",
                "file_paths":  [],
                "email_sent":  False,
                "error":       "",
                "timestamp":   ts_now,
            }

            page = None
            context = None

            try:
                # == PHASE 0: Check Cached Session ==
                cached_session = load_session(client_id)
                api = None
                cookies = {}
                auth_token = ""
                user_agent = ""
                
                if cached_session:
                    log.info(f"[{client_id}] Found cached session. Verifying...")
                    api = GSTApiClient(
                        cached_session["cookies"], 
                        cached_session["auth_token"], 
                        cached_session["user_agent"]
                    )
                    if api.verify_session():
                        log.info(f"[{client_id}] Cached session is VALID! Skipping CAPTCHA.")
                        cookies = cached_session["cookies"]
                        auth_token = cached_session["auth_token"]
                        user_agent = cached_session["user_agent"]
                    else:
                        log.info(f"[{client_id}] Cached session expired. Proceeding to login.")
                        cached_session = None
                        api = None

                # == PHASE 1: Browser Login ==
                if not cached_session:
                    login_result = login_and_get_page(
                        browser     = bm.browser,
                        client_id   = client_id,
                        client_name = client_name,
                        username    = username,
                        password    = password,
                    )

                    if login_result is None:
                        result["status"] = "LOGIN_FAIL"
                        result["error"]  = "Login failed or timed out"
                        log_client_result(
                            client_id, client_name, "LOGIN_FAIL",
                            error_message="Login failed or timed out",
                        )
                        results.append(result)
                        time.sleep(config.DELAY_BETWEEN_CLIENTS)
                        continue

                    page, context = login_result
                    log.info(f"[{client_id}] Login successful — extracting session...")

                    # == PHASE 2: Extract session from browser + close browser context ==
                    raw_cookies = context.cookies()
                    cookies    = {c.get("name", ""): c.get("value", "") for c in raw_cookies if c.get("name")}
                    user_agent = page.evaluate("navigator.userAgent")

                    # Extract auth token
                    auth_token = ""
                    try:
                        resp_at = page.request.get(
                            "https://services.gst.gov.in/services/api/ustatus"
                        )
                        auth_token = resp_at.headers.get("at", "")
                    except Exception as e:
                        log.warning(f"[{client_id}] ustatus call failed: {e}")

                    # Save session for next time
                    save_session(client_id, cookies, auth_token, user_agent)

                    # Browser context is no longer needed — close it
                    context.close()
                    context = None
                    page    = None
                    log.info(f"[{client_id}] Browser context closed — using API session")

                    # Build API client with extracted session
                    api = GSTApiClient(cookies, auth_token, user_agent)

                    if not api.verify_session():
                        result["status"] = "SESSION_FAIL"
                        result["error"]  = "Session verification failed after login"
                        log_client_result(
                            client_id, client_name, "SESSION_FAIL",
                            error_message=result["error"],
                        )
                        results.append(result)
                        api.logout()
                        time.sleep(config.DELAY_BETWEEN_CLIENTS)
                        continue

                # By this point, api is fully instantiated either via cache or fresh login
                assert api is not None

                # == IMS Pre-check (API level, unless skipped) ==
                if not args.skip_ims_check:
                    log.info(f"[{client_id}] Running IMS pre-check...")
                    precheck_status, precheck_msg = api_ims_precheck(
                        cookies, auth_token, user_agent,
                        periods, client_id, client_name,
                    )

                    if precheck_status == "SESSION_FAIL":
                        result["status"] = "SESSION_FAIL"
                        result["error"]  = precheck_msg
                        log_client_result(client_id, client_name, "SESSION_FAIL", error_message=precheck_msg)
                        results.append(result)
                        if api: api.logout()
                        time.sleep(config.DELAY_BETWEEN_CLIENTS)
                        continue

                    if precheck_status == "IMS_REQUIRED":
                        print(
                            f"\n  ⚠️  IMS ACTION REQUIRED\n"
                            f"  Client  : {client_name} ({client_id})\n"
                            f"  Action  : Visit GST IMS portal for this client\n"
                            f"  Steps   : Services > Returns > Invoice Management System (IMS)\n"
                            f"            → Review invoices → Click 'Compute GSTR-2B'\n"
                            f"  Then re-run this script for this client.\n"
                        )
                        result["status"] = "IMS_REQUIRED"
                        result["error"]  = precheck_msg
                        log_client_result(client_id, client_name, "IMS_REQUIRED", error_message=precheck_msg)
                        results.append(result)
                        api.logout()
                        time.sleep(config.DELAY_BETWEEN_CLIENTS)
                        continue

                    if precheck_status == "NOT_AVAILABLE":
                        # Could not confirm GSTR-2B is ready via API pre-check,
                        # but this does NOT mean it's unavailable — the API may
                        # simply have returned an unrecognised status code.
                        # Proceed to the actual download (getdata) which is the
                        # definitive test. Only IMS_REQUIRED is a hard blocker.
                        log.warning(
                            f"[{client_id}] IMS pre-check returned NOT_AVAILABLE "
                            f"— proceeding to download attempt anyway "
                            f"({precheck_msg[:80]})"
                        )

                    if precheck_status == "READY":
                        log.info(f"[{client_id}] IMS pre-check passed — READY")

                # == PHASE 3: API Excel Download (getdata endpoint) ==
                # Uses the exact API sequence captured from DevTools:
                #   ustatus → getuserdtls → getdata → save .xlsx
                all_excel_paths: list[tuple[str, str, int]] = []

                for dl_month, dl_year, month_name in periods:
                    log.info(
                        f"[{client_id}] Downloading Excel via API — "
                        f"{month_name} {dl_year}..."
                    )

                    excel_path = api.download_gstr2b_excel_api(
                        month       = dl_month,
                        year        = dl_year,
                        save_dir    = config.DOWNLOAD_TEMP_DIR,
                        client_id   = client_id,
                        client_name = client_name,
                    )

                    if excel_path:
                        # Move to permanent client folder
                        root_folder = payload.get("root_folder")
                        if not root_folder:
                            root_folder = config.BASE_CLIENTS_PATH

                        dest_dir = get_client_save_dir(
                            root_folder,
                            client_name,
                            dl_month,
                            dl_year,
                        )
                        final_path = move_to_client_folder(
                            excel_path, dest_dir,
                            client_id=client_id,
                            client_name=client_name,
                        )
                        all_excel_paths.append((str(final_path), month_name, dl_year))
                        log.info(f"[{client_id}] Saved: {final_path}")
                    else:
                        log.error(
                            f"[{client_id}] download_gstr2b_excel_api returned None "
                            f"for {month_name} {dl_year}"
                        )
                        result["error"] = (
                            result.get("error") or
                            f"getdata API returned no data for {month_name} {dl_year}"
                        )

                    if len(periods) > 1:
                        time.sleep(2)

                api.logout()

                if not all_excel_paths:
                    result["status"] = "DOWNLOAD_FAIL"
                    if not result["error"]:
                        result["error"] = "getdata API returned no data for any requested period"
                    log_client_result(
                        client_id, client_name, "DOWNLOAD_FAIL",
                        error_message=result["error"],
                    )
                    results.append(result)
                    time.sleep(config.DELAY_BETWEEN_CLIENTS)
                    continue

                # Record saved file paths
                result["file_paths"] = [p for p, _, _ in all_excel_paths]


                # == PHASE 4: Send Email ==
                email_sent = False
                if (
                    not args.skip_email
                    and mail_id
                    and str(mail_id).lower() not in ("nan", "none", "")
                ):
                    latest_path, latest_month, latest_year = all_excel_paths[-1]
                    email_kwargs = {
                        "to_email": mail_id,
                        "attachment_path": Path(latest_path),
                        "month_name": latest_month,
                        "year": latest_year,
                        "client_id": client_id,
                        "client_name": client_name,
                        "smtp": smtp,
                        "custom_subject": payload.get("email_subject"),
                        "custom_body": payload.get("email_body"),
                    }
                    
                    # Dispatch to background thread!
                    log.info(f"[{client_id}] Dispatching email to background thread...")
                    result["status"] = "SENDING_EMAIL"
                    email_executor.submit(background_email_task, result, email_kwargs)
                    results.append(result)
                    time.sleep(config.DELAY_BETWEEN_CLIENTS)
                    continue

                # If we get here, no email was sent, but download was successful
                result["status"] = "SUCCESS"
                log_client_result(
                    client_id, client_name, "SUCCESS",
                    download_path=result["file_paths"][-1] if result["file_paths"] else "",
                    email_sent=False,
                )
                results.append(result)
                log.info(
                    f"[{client_id}] {client_name} — "
                    f"{len(all_excel_paths)} period(s) done ✅"
                )
                time.sleep(config.DELAY_BETWEEN_CLIENTS)

            except Exception as e:
                result["status"] = "ERROR"
                result["error"]  = f"{type(e).__name__}: {e}"
                log.error(
                    f"[{client_id}] {client_name} — "
                    f"Unexpected error: {type(e).__name__}: {e}"
                )
                log_client_result(
                    client_id, client_name, "ERROR",
                    error_message=str(e),
                )
            finally:
                # Always close the browser context for this client
                if context is not None:
                    try:
                        context.close()
                    except Exception:
                        pass

            results.append(result)

            if client_num < total:
                log.debug(
                    f"Waiting {config.DELAY_BETWEEN_CLIENTS}s before next client..."
                )
                time.sleep(config.DELAY_BETWEEN_CLIENTS)

    # ── Cleanup temp dir ──────────────────────────────────────
    cleanup_temp_dir(config.DOWNLOAD_TEMP_DIR)

    # ── Console Summary ───────────────────────────────────────
    print_summary(results)

    # ── Excel Run Report ──────────────────────────────────────
    try:
        report_path = generate_run_report(results)
        print(f"\n  📊 Run report saved: {report_path}\n")
    except Exception as e:
        log.error(f"Failed to generate run report: {e}")


# ── Entry Point ───────────────────────────────────────────────

if __name__ == "__main__":
    main()
