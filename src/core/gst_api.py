# =============================================================
#  gst_api.py  —  Direct API client for GST portal
#
#  Roles (after refactor):
#    - Session verification (ustatus check)
#    - GSTR-2B readiness check via getuserdtls API
#      (detects IMS_REQUIRED before browser download attempt)
#
#  NOTE: Excel download has moved to gst_portal.py (browser-based).
#  The JSON download methods are retained as fallback references
#  but are no longer called in the main flow.
# =============================================================

import json
import time
from pathlib import Path
from datetime import datetime

from curl_cffi import requests as cffi_requests

import config
from run_log import get_logger

log = get_logger("gst_api")


# ── Period Formatting Helpers ─────────────────────────────────

def format_rtn_period(month: int, year: int) -> str:
    """Convert month/year to GST portal period format: MMYYYY"""
    return f"{month:02d}{year}"


def format_fy(month: int, year: int) -> str:
    """Convert month/year to FY label: '2025-26'"""
    if month >= 4:
        return f"{year}-{str(year + 1)[2:]}"
    else:
        return f"{year - 1}-{str(year)[2:]}"


# ── GST API Client ───────────────────────────────────────────

class GSTApiClient:
    """
    Authenticated HTTP client for the GST portal.
    Initialized with cookies + auth token from browser login.

    Usage:
        client = GSTApiClient(cookies, auth_token, user_agent)
        filepath = client.download_gstr2b(month=4, year=2026, save_dir="./temp")
    """

    # Base URLs for different GST subdomains
    SERVICES_BASE = "https://services.gst.gov.in"
    RETURNS_BASE  = "https://return.gst.gov.in"
    GSTR2B_BASE   = "https://gstr2b.gst.gov.in"

    def __init__(self, cookies: dict, auth_token: str, user_agent: str):
        self.auth_token = auth_token
        self.user_agent = user_agent

        # Create curl_cffi session with Chrome TLS fingerprint
        self.session = cffi_requests.Session(impersonate="chrome124")

        # Load cookies into session
        self.session.cookies.update(cookies)

        # Standard headers that mimic the real browser
        self.session.headers.update({
            "User-Agent": user_agent,
            "Accept": "application/json, text/plain, */*",
            "Accept-Language": "en-US,en;q=0.9",
            "sec-ch-ua": '"Chromium";v="147", "Not.A/Brand";v="8"',
            "sec-ch-ua-mobile": "?0",
            "sec-ch-ua-platform": '"Windows"',
        })

        log.info("GSTApiClient initialized with session cookies")

    def _get_json(self, url: str, referer: str = "", **kwargs) -> dict | None:
        """Make authenticated GET request, return parsed JSON."""
        headers = {}
        if referer:
            headers["Referer"] = referer
        if self.auth_token:
            headers["at"] = self.auth_token

        try:
            resp = self.session.get(url, headers=headers, timeout=30, **kwargs)

            # Check if session expired (redirect to login)
            if "login" in resp.url.lower():
                log.error("Session expired -- redirected to login page")
                return None

            # Update auth token if returned in response
            new_at = resp.headers.get("at", "")
            if new_at and new_at != self.auth_token:
                self.auth_token = new_at
                log.debug(f"Auth token refreshed: {new_at[:16]}...")

            if resp.status_code == 200:
                return resp.json()
            else:
                log.error(f"API returned HTTP {resp.status_code}: {url}")
                return None

        except Exception as e:
            log.error(f"API request failed: {url} -- {e}")
            return None

    def _post_form(self, url: str, data: dict, referer: str = ""):
        """Make authenticated POST request with form data, return response."""
        headers = {
            "Content-Type": "application/x-www-form-urlencoded",
            "Upgrade-Insecure-Requests": "1",
        }
        if referer:
            headers["Referer"] = referer
            headers["Origin"] = referer.rstrip("/").rsplit("/", 1)[0]

        try:
            resp = self.session.post(
                url, data=data, headers=headers, timeout=30
            )

            if "login" in resp.url.lower():
                log.error("Session expired -- redirected to login page")
                return None

            # Update auth token if returned in response
            new_at = resp.headers.get("at", "")
            if new_at and new_at != self.auth_token:
                self.auth_token = new_at

            return resp

        except Exception as e:
            log.error(f"API POST failed: {url} -- {e}")
            return None

    # ── Public API Methods ────────────────────────────────────

    def verify_session(self) -> bool:
        """Check if the session is still active."""
        data = self._get_json(
            f"{self.SERVICES_BASE}/services/api/ustatus",
            referer=f"{self.SERVICES_BASE}/services/auth/fowelcome",
        )
        if data is not None:
            log.info("Session is active")
            return True
        else:
            log.error("Session verification failed")
            return False

    def get_dropdown_options(self) -> dict | None:
        """Get available FY and period dropdown options."""
        return self._get_json(
            f"{self.RETURNS_BASE}/returns/auth/api/dropdown",
            referer=f"{self.RETURNS_BASE}/returns/auth/dashboard",
        )

    def get_role_status(self, rtn_prd: str) -> dict | None:
        """Get return filing status for a given period."""
        return self._get_json(
            f"{self.RETURNS_BASE}/returns/auth/api/rolestatus?rtn_prd={rtn_prd}",
            referer=f"{self.RETURNS_BASE}/returns/auth/dashboard",
        )

    def navigate_to_gstr2b(self, fy: str, rtn_prd: str) -> bool:
        """
        POST to the GSTR-2B page (mimics the form submission
        from the Returns Dashboard). Required before calling
        getuserdtls to establish portal context.
        """
        resp = self._post_form(
            f"{self.GSTR2B_BASE}/gstr2b/auth/gstr2bdwld",
            data={
                "finyr": fy,
                "rtnprd": rtn_prd,
                "form": "GSTR2B",
                "gstin": "",
            },
            referer=f"{self.RETURNS_BASE}/",
        )
        if resp and resp.status_code == 200:
            log.debug(f"Navigated to GSTR-2B page for {fy} / {rtn_prd}")
            return True
        return False

    def get_gstr2b_user_details(self, rtn_prd: str, fy: str) -> dict | None:
        """Get user details for GSTR-2B (includes generation status)."""
        return self._get_json(
            f"{self.GSTR2B_BASE}/gstr2b/auth/api/gstr2b/getuserdtls"
            f"?rtnprd={rtn_prd}&fy={fy}",
            referer=f"{self.GSTR2B_BASE}/gstr2b/auth/gstr2bdwld",
        )

    def check_gstr2b_ready(self, month: int, year: int) -> str:
        """
        Check whether GSTR-2B is ready to download for the given period.

        Returns one of:
          'READY'         -- GSTR-2B is generated and can be downloaded
          'IMS_REQUIRED'  -- IMS 'Compute GSTR-2B' must be done first
          'NOT_AVAILABLE' -- Data not available (not yet generated, or other)

        This API-level pre-check avoids opening the browser download page
        for clients that will definitely fail, giving a cleaner early signal.
        """
        rtn_prd = format_rtn_period(month, year)
        fy      = format_fy(month, year)

        # Navigate to GSTR-2B page first (portal requires this)
        self.navigate_to_gstr2b(fy, rtn_prd)
        time.sleep(1)

        user_dtls = self.get_gstr2b_user_details(rtn_prd, fy)
        if user_dtls is None:
            log.warning(
                f"check_gstr2b_ready: getuserdtls returned None "
                f"for {rtn_prd}/{fy} — treating as NOT_AVAILABLE"
            )
            return "NOT_AVAILABLE"

        log.debug(
            f"check_gstr2b_ready response: "
            f"{json.dumps(user_dtls)[:300]}"
        )

        # Parse known status fields from the portal response
        # Field names vary across portal versions — we check all known ones.
        status_cd  = str(user_dtls.get("status_cd",  "")).upper()
        gen_status = str(user_dtls.get("gen_status", "")).upper()
        ims_status = str(user_dtls.get("ims_req",    "")).upper()
        error_cd   = str(user_dtls.get("error_cd",   "")).upper()

        # Known IMS-related codes / messages from the portal
        ims_indicators = {
            "IMS", "COMPUTE", "RECOMPUTE", "PENDING", "IMS_REQ",
            "ACTION_PENDING", "NOTGENERATED", "NOT_GENERATED",
        }

        for field_val in (status_cd, gen_status, ims_status, error_cd):
            if any(ind in field_val for ind in ims_indicators):
                log.warning(
                    f"check_gstr2b_ready: IMS indicator in response field "
                    f"'{field_val}' for {rtn_prd}/{fy}"
                )
                return "IMS_REQUIRED"

        # Positive signals
        ready_indicators = {"SUCCESS", "GENERATED", "GEN", "READY", "ACT"}
        for field_val in (status_cd, gen_status):
            if any(ind in field_val for ind in ready_indicators):
                return "READY"

        # If we got a valid response with data but no clear status, assume READY
        # (some portal versions don't return explicit status codes)
        if user_dtls and status_cd not in ("", "ERROR", "FAIL"):
            return "READY"

        return "NOT_AVAILABLE"

    def get_gstr2b_json(self, rtn_prd: str) -> dict | None:
        """
        Fetch the actual GSTR-2B data as JSON.
        This is the key endpoint that returns all invoice data.
        """
        headers = {
            "Content-Type": "application/json",
            "Referer": f"{self.GSTR2B_BASE}/gstr2b/auth/gstr2bdwld",
        }
        if self.auth_token:
            headers["at"] = self.auth_token

        try:
            resp = self.session.get(
                f"{self.GSTR2B_BASE}/gstr2b/auth/api/gstr2b/getjson"
                f"?rtnprd={rtn_prd}",
                headers=headers,
                timeout=60,
            )

            if "login" in resp.url.lower():
                log.error("Session expired during GSTR-2B data fetch")
                return None

            new_at = resp.headers.get("at", "")
            if new_at:
                self.auth_token = new_at

            if resp.status_code == 200:
                return resp.json()
            else:
                log.error(f"GSTR-2B JSON fetch failed: HTTP {resp.status_code}")
                return None

        except Exception as e:
            log.error(f"GSTR-2B JSON fetch error: {e}")
            return None

    def logout(self) -> None:
        """Logout from the GST portal to release the session."""
        try:
            self.session.get(
                f"{self.SERVICES_BASE}/services/logout",
                timeout=10,
            )
            log.debug("Logged out from GST portal")
        except Exception:
            pass  # Non-critical

    def _get_bytes(self, url: str, referer: str = "", timeout: int = 60) -> bytes | None:
        """Make authenticated GET request, return raw bytes (for binary downloads)."""
        headers: dict[str, str] = {}
        if referer:
            headers["Referer"] = referer
        if self.auth_token:
            headers["at"] = self.auth_token
        # Accept any content type including Excel binary
        headers["Accept"] = (
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,"
            "application/octet-stream,*/*"
        )

        try:
            resp = self.session.get(url, headers=headers, timeout=timeout)

            if "login" in resp.url.lower():
                log.error("Session expired — redirected to login page")
                return None

            # Refresh auth token if returned
            new_at = resp.headers.get("at", "")
            if new_at and new_at != self.auth_token:
                self.auth_token = new_at

            if resp.status_code == 200:
                return resp.content
            else:
                log.error(f"Binary GET returned HTTP {resp.status_code}: {url}")
                return None

        except Exception as e:
            log.error(f"Binary GET failed: {url} — {e}")
            return None

    # ── Excel Download via getdata API (from DevTools capture) ─

    def download_gstr2b_excel_api(
        self,
        month: int,
        year: int,
        save_dir: str,
        client_id: str = "N/A",
        client_name: str = "",
    ) -> str | None:
        """
        Download GSTR-2B as Excel (.xlsx) using the portal's own
        API endpoints — no browser navigation required.

        API sequence captured from DevTools during manual download:
          1. ustatus?adhrflag=N        → session alive check
          2. getuserdtls               → period validation + IMS status
          3. getdata?rtnprd=MMYYYY     → actual Excel binary download

        The getdata endpoint returns the same Excel file the portal
        UI button downloads — this is the real portal Excel, not a
        converted JSON file.

        Returns:
            str  — path to saved .xlsx file  (on success)
            None — on any failure (caller should check IMS status first
                   via check_gstr2b_ready() for better error messages)
        """
        rtn_prd = format_rtn_period(month, year)
        fy      = format_fy(month, year)

        from datetime import datetime as _dt
        month_name = _dt(year, month, 1).strftime("%B").upper()

        log.info(
            f"[{client_id}] Downloading GSTR-2B Excel via API — "
            f"{month_name} {year} (rtnprd={rtn_prd}, fy={fy})"
        )

        # ── Step 1: Session alive check (mirrors portal's adhrflag call) ──
        self._get_json(
            f"{self.SERVICES_BASE}/services/api/ustatus?adhrflag=N",
            referer=f"{self.SERVICES_BASE}/services/auth/fowelcome",
        )
        time.sleep(0.5)

        # ── Step 2: Navigate context to GSTR-2B subdomain ─────────────────
        if not self.navigate_to_gstr2b(fy, rtn_prd):
            log.warning(
                f"[{client_id}] navigate_to_gstr2b returned False — "
                f"proceeding anyway (may still work)"
            )
        time.sleep(0.5)

        # ── Step 3: getuserdtls — period validation ────────────────────────
        user_dtls = self.get_gstr2b_user_details(rtn_prd, fy)
        if user_dtls is None:
            # Not a hard failure — getdata may still work even if getuserdtls
            # didn't respond (subdomain context may not be strictly required)
            log.warning(
                f"[{client_id}] getuserdtls returned None for {rtn_prd}/{fy} "
                f"— proceeding to getdata anyway"
            )
        else:
            log.info(f"[{client_id}] getuserdtls OK: {json.dumps(user_dtls)[:200]}")
        time.sleep(0.5)

        # ── Step 4: getdata — download the Excel binary ────────────────────
        log.info(f"[{client_id}] Calling getdata endpoint for {rtn_prd}...")
        excel_bytes = self._get_bytes(
            f"{self.GSTR2B_BASE}/gstr2b/auth/api/gstr2b/getdata"
            f"?rtnprd={rtn_prd}",
            referer=f"{self.GSTR2B_BASE}/gstr2b/auth/gstr2bdwld",
            timeout=120,
        )

        if not excel_bytes:
            log.error(f"[{client_id}] getdata returned empty response for {rtn_prd}")
            return None

        log.info(
            f"[{client_id}] getdata response: "
            f"{len(excel_bytes)} bytes, "
            f"first 120 chars: {excel_bytes[:120].decode('utf-8', errors='replace')!r}"
        )

        # ── Step 5: Detect response type and save ─────────────────────────
        Path(save_dir).mkdir(parents=True, exist_ok=True)
        safe_name = client_name.replace(" ", "_").replace("/", "_")
        base_name = f"GSTR2B_{safe_name}_{fy}_{rtn_prd}"

        # Check if we got an Excel binary or a JSON wrapper
        content_str_start = excel_bytes[:200].decode("utf-8", errors="ignore").strip()

        if content_str_start.startswith("{") or content_str_start.startswith("["):
            # Response is JSON — could be a URL pointer or error
            try:
                resp_json = json.loads(excel_bytes.decode("utf-8"))
                log.debug(
                    f"[{client_id}] getdata returned JSON: "
                    f"{json.dumps(resp_json)[:300]}"
                )

                # Some portal versions return a download URL in the JSON
                dl_url = (
                    resp_json.get("url")
                    or resp_json.get("download_url")
                    or resp_json.get("fileUrl")
                    or resp_json.get("signedUrl")
                )
                if dl_url:
                    log.info(f"[{client_id}] Following download URL from getdata JSON...")
                    excel_bytes = self._get_bytes(dl_url, timeout=120)
                    if not excel_bytes:
                        log.error(f"[{client_id}] Failed to download from URL: {dl_url}")
                        return None
                else:
                    # getdata returns the GSTR-2B data as JSON —
                    # the portal converts this to Excel client-side in the browser.
                    # We do the same: save the JSON then convert to Excel.
                    log.info(
                        f"[{client_id}] getdata returned JSON data "
                        f"({len(excel_bytes)} bytes) — converting to Excel..."
                    )
                    from json_to_excel import convert_gstr2b_json_to_excel

                    Path(save_dir).mkdir(parents=True, exist_ok=True)
                    json_path = str(Path(save_dir) / f"{base_name}.json")
                    with open(json_path, "w", encoding="utf-8") as f:
                        json.dump(resp_json, f, indent=2, ensure_ascii=False)

                    excel_path = str(Path(save_dir) / f"{base_name}.xlsx")
                    convert_gstr2b_json_to_excel(
                        json_path,
                        excel_path,
                        lgnm=(user_dtls or {}).get("lgnm", ""),
                        trdnm=(user_dtls or {}).get("trdnm", ""),
                    )

                    # Clean up intermediate JSON
                    try:
                        Path(json_path).unlink()
                    except Exception:
                        pass

                    log.info(f"[{client_id}] Excel ready: {excel_path}")
                    return excel_path


            except json.JSONDecodeError:
                pass  # Not JSON — treat as binary below

        # Save as Excel file
        assert excel_bytes is not None  # guaranteed: None cases already returned above
        excel_path = str(Path(save_dir) / f"{base_name}.xlsx")
        with open(excel_path, "wb") as f:
            f.write(excel_bytes)

        size_kb = len(excel_bytes) / 1024
        log.info(
            f"[{client_id}] Excel saved: {excel_path} "
            f"({size_kb:.1f} KB)"
        )
        return excel_path

    # ── Legacy: JSON download + convert (kept as fallback) ────────────────

    def download_gstr2b(
        self,
        month: int,
        year: int,
        save_dir: str,
        client_id: str = "N/A",
        client_name: str = "",
    ) -> str | None:
        """
        [LEGACY / FALLBACK] Download GSTR-2B as JSON and save.
        Use download_gstr2b_excel_api() instead — it downloads the
        real Excel file from the getdata endpoint.

        Returns path to saved JSON file, or None on failure.
        """
        rtn_prd = format_rtn_period(month, year)
        fy = format_fy(month, year)

        log.info(
            f"[{client_id}] {client_name} -- Downloading GSTR-2B JSON "
            f"for {fy} / period {rtn_prd} (legacy fallback)..."
        )

        if not self.navigate_to_gstr2b(fy, rtn_prd):
            log.error(f"[{client_id}] Failed to navigate to GSTR-2B page")
            return None
        time.sleep(1)

        user_dtls = self.get_gstr2b_user_details(rtn_prd, fy)
        if user_dtls is None:
            log.error(f"[{client_id}] Failed to get GSTR-2B user details")
            return None
        log.debug(f"[{client_id}] User details: {json.dumps(user_dtls)[:200]}")

        gstr2b_data = self.get_gstr2b_json(rtn_prd)
        if gstr2b_data is None:
            log.error(f"[{client_id}] Failed to fetch GSTR-2B JSON data")
            return None

        Path(save_dir).mkdir(parents=True, exist_ok=True)
        safe_name = client_name.replace(" ", "_").replace("/", "_")
        filename = f"GSTR2B_{safe_name}_{fy}_{rtn_prd}.json"
        filepath = Path(save_dir) / filename

        with open(filepath, "w", encoding="utf-8") as f:
            json.dump(gstr2b_data, f, indent=2, ensure_ascii=False)

        log.info(
            f"[{client_id}] {client_name} -- GSTR-2B JSON saved: {filepath}"
        )
        return str(filepath)

