# =============================================================
#  gst_portal.py  —  Browser login + Excel download via Playwright
#
#  Responsibilities:
#    1. Login: open GST portal, fill credentials, wait for user
#       to solve CAPTCHA, return live authenticated page object
#    2. Download: navigate to GSTR-2B Download page, click
#       "Generate Excel File", wait for file, save to temp dir
#    3. IMS Detection: if GSTR-2B is not ready because IMS
#       action was not completed, raise IMSRequiredError so
#       main.py can flag the client and move on cleanly
# =============================================================

import time
from pathlib import Path
from datetime import datetime
from playwright.sync_api import (
    sync_playwright,
    Browser,
    BrowserContext,
    Page,
    Playwright,
    TimeoutError as PWTimeout,
)

import config
from run_log import get_logger

log = get_logger("gst_portal")


# ── Custom Exceptions ─────────────────────────────────────────

class IMSRequiredError(Exception):
    """
    Raised when the GSTR-2B download page indicates that the
    IMS (Invoice Management System) 'Compute GSTR-2B' step
    has not been completed for this client/period.

    The CA must manually visit the IMS portal for this client
    and click 'Compute GSTR-2B' before the download is possible.
    """
    pass


class DownloadPageError(Exception):
    """Raised when the GSTR-2B download page cannot be reached or parsed."""
    pass


# ── Browser Lifecycle Management ─────────────────────────────

class BrowserManager:
    """
    Manages a single Playwright browser instance reused across
    all clients. Each client gets a fresh browser context
    (clean cookies, no shared state).

    Usage:
        with BrowserManager() as bm:
            for client in clients:
                page, context = login_and_get_page(bm.browser, ...)
                download_gstr2b_excel(page, context, ...)
    """

    def __init__(self):
        self._pw: Playwright | None = None
        self._browser: Browser | None = None

    def __enter__(self):
        log.info("Launching Chromium browser (reused for all clients)...")
        self._pw = sync_playwright().start()
        self._browser = self._pw.chromium.launch(
            headless=False,      # Must be False — user sees CAPTCHA
        )
        log.info("Browser launched successfully")
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        if self._browser:
            self._browser.close()
            log.info("Browser closed")
        if self._pw:
            self._pw.stop()
        return False

    @property
    def browser(self) -> Browser:
        if self._browser is None:
            raise RuntimeError("BrowserManager not started. Use 'with' statement.")
        return self._browser


# ── Portal Health Check ───────────────────────────────────────

def check_portal_online() -> bool:
    """
    Quick HTTP check to see if the GST portal is reachable.
    Uses curl_cffi for speed and browser TLS impersonation.
    """
    try:
        from curl_cffi import requests as cffi_requests
        resp = cffi_requests.get(
            config.GST_LOGIN_URL,
            impersonate="chrome124",
            timeout=15,
        )
        if resp.status_code == 200:
            log.info(f"GST portal is ONLINE (HTTP {resp.status_code})")
            return True
        else:
            log.warning(f"GST portal returned HTTP {resp.status_code}")
            return False
    except ImportError:
        log.warning("curl_cffi not installed — skipping portal health check")
        return True
    except Exception as e:
        log.error(f"GST portal health check FAILED: {e}")
        return False


# ── Screenshot Helper ─────────────────────────────────────────

def _save_debug_screenshot(page: Page, client_id: str, step: str):
    """Save a screenshot to logs/ for debugging failed steps."""
    try:
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        safe_id = client_id.replace("/", "_").replace("\\", "_")
        filename = f"debug_{safe_id}_{step}_{ts}.png"
        filepath = Path(config.LOG_DIR) / filename
        page.screenshot(path=str(filepath), full_page=True)
        log.debug(f"Debug screenshot saved: {filepath}")
    except Exception as e:
        log.warning(f"Could not save screenshot: {e}")


# ── IMS Detection Helpers ─────────────────────────────────────

# Text patterns on the GST portal download page that indicate
# IMS action is required before download is possible.
_IMS_ERROR_PHRASES = [
    "compute gstr-2b",
    "ims dashboard",
    "invoice management system",
    "recompute",
    "gstr-2b has not been generated",
    "gstr2b not generated",
    "please compute",
    "action is pending",
    "compute your gstr-2b",
]


def _page_indicates_ims_required(page: Page) -> bool:
    """
    Inspect the current page text to check if the portal is
    showing an IMS-related message that blocks download.
    Returns True if IMS intervention is needed.
    """
    try:
        body_text = page.inner_text("body").lower()
        for phrase in _IMS_ERROR_PHRASES:
            if phrase in body_text:
                log.warning(f"IMS indicator found on page: '{phrase}'")
                return True
    except Exception:
        pass
    return False


def _is_generate_button_disabled(page: Page) -> bool:
    """
    Check if the 'Generate Excel File to Download' button is
    visible but disabled — another IMS signal.
    """
    try:
        # Try common selectors the GST portal uses for this button
        for selector in [
            "button:has-text('Generate Excel')",
            "button:has-text('GENERATE EXCEL')",
            "a:has-text('Generate Excel')",
            "[class*='gen-excel']",
            "[id*='genExcel']",
            "[id*='gen_excel']",
        ]:
            btn = page.query_selector(selector)
            if btn:
                disabled = btn.get_attribute("disabled")
                classes  = btn.get_attribute("class") or ""
                if disabled is not None or "disabled" in classes.lower():
                    log.warning(
                        f"Generate Excel button found but disabled: {selector}"
                    )
                    return True
    except Exception:
        pass
    return False


# ── Login + Return Live Page ──────────────────────────────────

def login_and_get_page(
    browser: Browser,
    client_id: str,
    client_name: str,
    username: str,
    password: str,
) -> tuple[Page, BrowserContext] | None:
    """
    Opens login page, fills username/password, waits for user to
    solve CAPTCHA and click Login. After successful login returns
    the live authenticated (page, context) tuple.

    The caller is responsible for closing the context after use.

    Returns (page, context) or None on failure.
    """
    context = browser.new_context(
        viewport={"width": 1280, "height": 900},
        accept_downloads=True,   # REQUIRED for Excel file download
    )
    page = context.new_page()
    page.set_default_timeout(config.PAGE_LOAD_TIMEOUT)

    try:
        # -- STEP 1: Open Login Page --
        log.info(f"[{client_id}] {client_name} — Opening GST portal...")
        page.goto(config.GST_LOGIN_URL, wait_until="domcontentloaded")
        time.sleep(0.5)

        # -- STEP 2: Fill Username --
        log.debug(f"[{client_id}] Filling username...")
        page.locator('#username').fill(username)

        # -- STEP 3: Fill Password --
        log.debug(f"[{client_id}] Filling password...")
        page.locator('#user_pass').fill(password)

        # -- STEP 4: Prompt User for CAPTCHA --
        print(f"\n  +---------------------------------------------+")
        print(f"  |  CLIENT : {client_name:<30}      |")
        print(f"  |  ACTION REQUIRED:                           |")
        print(f"  |  1. Look at the browser window              |")
        print(f"  |  2. Type the CAPTCHA in the browser         |")
        print(f"  |  3. Click 'Login' in the browser            |")
        print(f"  |  Script will auto-resume after login...     |")
        print(f"  +---------------------------------------------+")

        # Wait for redirect to dashboard (max 2 minutes)
        page.wait_for_url(
            "**/fowelcome**",
            timeout=120_000,
        )
        log.info(f"[{client_id}] {client_name} — Login successful!")
        time.sleep(2)  # Let session cookies settle

        return page, context

    except PWTimeout:
        log.error(
            f"[{client_id}] {client_name} — Login FAILED or timed out "
            f"(user took > 2 minutes)"
        )
        _save_debug_screenshot(page, client_id, "login_timeout")
        context.close()
        return None
    except Exception as e:
        log.error(
            f"[{client_id}] {client_name} — {type(e).__name__}: {e}"
        )
        _save_debug_screenshot(page, client_id, "login_error")
        context.close()
        return None


# ── GSTR-2B Excel Download (Browser) ─────────────────────────

def download_gstr2b_excel(
    page: Page,
    context: BrowserContext,
    month: int,
    year: int,
    save_dir: str,
    client_id: str = "N/A",
    client_name: str = "",
) -> str:
    """
    Navigate to the GSTR-2B Download page and download the
    official Excel file from the GST portal.

    Portal flow:
      1. Returns Dashboard → select FY + month → Search
      2. Click GSTR-2B tile → Download section
      3. Detect IMS issues (raise IMSRequiredError if blocked)
      4. Click 'Generate Excel File to Download'
      5. Wait for portal to prepare the file (polls up to EXCEL_DOWNLOAD_TIMEOUT)
      6. Click download link → intercept with Playwright download event
      7. Save to save_dir

    Returns:
        str — absolute path to the saved .xlsx file

    Raises:
        IMSRequiredError — if IMS portal action is needed first
        DownloadPageError — if download page cannot be reached/used
    """
    from datetime import datetime as _dt

    # Build period strings
    fy_start = year if month >= 4 else year - 1
    fy_end   = fy_start + 1
    fy_label = f"{fy_start}-{str(fy_end)[2:]}"   # e.g. "2025-26"
    rtn_prd  = f"{month:02d}{year}"               # e.g. "042026"
    month_name = _dt(year, month, 1).strftime("%B").upper()  # e.g. "APRIL"

    log.info(
        f"[{client_id}] Navigating to GSTR-2B Download page "
        f"({month_name} {year} / FY {fy_label})..."
    )

    RETURNS_BASE = "https://return.gst.gov.in"
    GSTR2B_BASE  = "https://gstr2b.gst.gov.in"

    try:
        # ── Step 1: Go to Returns Dashboard ──────────────────
        log.debug(f"[{client_id}] Going to Returns Dashboard...")
        page.goto(
            f"{RETURNS_BASE}/returns/auth/dashboard",
            wait_until="networkidle",
            timeout=config.PAGE_LOAD_TIMEOUT,
        )
        time.sleep(2)

        # ── Step 2: Select Financial Year ─────────────────────
        log.debug(f"[{client_id}] Selecting FY: {fy_label}...")
        _select_dropdown(page, fy_label, client_id, "FY")
        time.sleep(1)

        # ── Step 3: Select Return Period (Month) ──────────────
        month_val = f"{month:02d}"
        month_label = month_name.capitalize() # "April"
        log.debug(f"[{client_id}] Selecting period: {month_val} / {month_label}...")
        _select_dropdown(page, month_val, client_id, "period", alt_text=month_label)
        time.sleep(1)

        # ── Step 4: Click Search ──────────────────────────────
        log.debug(f"[{client_id}] Clicking Search...")
        _click_search(page, client_id)
        time.sleep(2)

        # ── Step 5: Navigate to GSTR-2B Download Page ─────────
        log.debug(f"[{client_id}] Navigating to GSTR-2B download section...")
        _navigate_to_gstr2b_download(page, context, client_id, fy_label, rtn_prd)
        time.sleep(2)

        # ── Step 6: Check for IMS Required ────────────────────
        if _page_indicates_ims_required(page):
            _save_debug_screenshot(page, client_id, "ims_required")
            raise IMSRequiredError(
                f"GSTR-2B for {month_name} {year} is not ready. "
                f"Please complete IMS 'Compute GSTR-2B' on the portal "
                f"for client {client_name} ({client_id}) then re-run."
            )

        if _is_generate_button_disabled(page):
            _save_debug_screenshot(page, client_id, "ims_button_disabled")
            raise IMSRequiredError(
                f"'Generate Excel' button is disabled for {client_name} "
                f"({client_id}) — {month_name} {year}. "
                f"IMS 'Compute GSTR-2B' may be required."
            )

        # ── Step 7: Click 'Generate Excel File to Download' ───
        log.info(f"[{client_id}] Clicking 'Generate Excel File to Download'...")
        _click_generate_excel(page, client_id)
        time.sleep(1)

        # ── Step 8: Poll until download link appears ───────────
        log.info(
            f"[{client_id}] Waiting for portal to prepare Excel file "
            f"(up to {config.EXCEL_DOWNLOAD_TIMEOUT}s)..."
        )
        _wait_for_download_link(page, client_id, month_name, year)

        # ── Step 9: Intercept the download ────────────────────
        log.info(f"[{client_id}] Downloading Excel file...")
        file_path = _do_download(page, context, save_dir, client_id, client_name, month_name, year)

        log.info(f"[{client_id}] Excel saved: {file_path}")
        return file_path

    except IMSRequiredError:
        raise  # Re-raise as-is for main.py to catch
    except PWTimeout as e:
        _save_debug_screenshot(page, client_id, "download_timeout")
        raise DownloadPageError(
            f"[{client_id}] Timed out during GSTR-2B download: {e}"
        ) from e
    except Exception as e:
        _save_debug_screenshot(page, client_id, "download_error")
        raise DownloadPageError(
            f"[{client_id}] Download failed: {type(e).__name__}: {e}"
        ) from e


# ── Navigation Helpers ────────────────────────────────────────

def _select_dropdown(page: Page, value: str, client_id: str, label: str, alt_text: str = ""):
    """
    Select a value from a GST portal dropdown.
    Tries multiple common selector patterns used by the portal.
    """
    selectors = [
        f"option[value='{value}']",
        f"option:has-text('{value}')",
    ]
    if alt_text:
        selectors.append(f"option:has-text('{alt_text}')")

    # Find the <select> that contains this option and set its value
    for sel in selectors:
        try:
            option = page.query_selector(sel)
            if option:
                # Get the actual value attribute from the matched option
                opt_val = option.get_attribute("value")
                
                # Get the parent <select>
                select_el = page.evaluate_handle(
                    "(opt) => opt.closest('select')", option
                )
                if select_el and opt_val is not None:
                    page.select_option(
                        select_el.as_element(),   # type: ignore
                        value=opt_val,
                    )
                    log.debug(
                        f"[{client_id}] Dropdown '{label}' set to '{opt_val}' (using selector: {sel})"
                    )
                    return
        except Exception:
            pass

    # Fallback: try clicking an option link (portal sometimes uses <a> tags)
    try:
        page.locator(f"text={alt_text or value}").first.click()
        log.debug(f"[{client_id}] Dropdown '{label}' clicked text '{alt_text or value}'")
    except Exception:
        log.warning(
            f"[{client_id}] Could not select '{value}' in '{label}' dropdown — "
            f"proceeding anyway"
        )


def _click_search(page: Page, client_id: str):
    """Click the Search button on the Returns Dashboard."""
    search_selectors = [
        "button:has-text('Search')",
        "button:has-text('SEARCH')",
        "input[value='Search']",
        "input[value='SEARCH']",
        "[id*='search']",
        "[class*='search-btn']",
    ]
    for sel in search_selectors:
        try:
            btn = page.query_selector(sel)
            if btn and btn.is_visible():
                btn.click()
                page.wait_for_load_state("networkidle", timeout=15000)
                return
        except Exception:
            pass
    log.warning(f"[{client_id}] Could not find Search button — proceeding")


def _navigate_to_gstr2b_download(
    page: Page,
    context: BrowserContext,
    client_id: str,
    fy_label: str,
    rtn_prd: str,
):
    """
    Click the GSTR-2B Download button on the Returns Dashboard.
    This typically opens the gstr2b.gst.gov.in download page.
    We try both clicking the button and a direct URL navigation.
    """
    GSTR2B_BASE = "https://gstr2b.gst.gov.in"

    # Method 1: Click the GSTR-2B tile's Download/View button
    gstr2b_selectors = [
        "button:has-text('Download')",
        "a:has-text('Download')",
        "[id*='gstr2b'] button",
        "button:has-text('GSTR2B')",
        "button:has-text('GSTR-2B')",
        # Tile-based layout
        "//div[contains(text(),'GSTR-2B')]//following::button[1]",
        "//div[contains(text(),'GSTR-2B')]//following::a[1]",
    ]

    for sel in gstr2b_selectors:
        try:
            if sel.startswith("//"):
                btn = page.locator(f"xpath={sel}").first
            else:
                btn = page.locator(sel).first
            if btn.is_visible(timeout=2000):
                # Handle possible new page/tab
                with context.expect_page(timeout=5000) as new_page_info:
                    btn.click()
                new_page = new_page_info.value
                new_page.wait_for_load_state("networkidle", timeout=30000)
                # Replace our page reference — can't return, so we navigate
                # the current page instead via direct URL
                new_page.close()
                break
        except Exception:
            pass

    # Method 2 (reliable): Direct POST/navigate to download page
    try:
        page.goto(
            f"{GSTR2B_BASE}/gstr2b/auth/gstr2bdwld",
            wait_until="networkidle",
            timeout=30000,
        )
        time.sleep(1)
        # Check we're not back on login
        if "login" in page.url.lower():
            raise DownloadPageError(
                f"[{client_id}] Session expired — redirected to login"
            )
        log.debug(f"[{client_id}] On GSTR-2B download page: {page.url}")
    except DownloadPageError:
        raise
    except Exception as e:
        log.warning(
            f"[{client_id}] Could not navigate to download page directly: {e}"
        )


def _click_generate_excel(page: Page, client_id: str):
    """
    Click the 'Generate Excel File to Download' button on the
    GSTR-2B download page.
    """
    generate_selectors = [
        "button:has-text('Generate Excel')",
        "button:has-text('GENERATE EXCEL')",
        "a:has-text('Generate Excel')",
        "button:has-text('Generate File')",
        "button:has-text('GENERATE FILE')",
        "[id*='genExcel']",
        "[id*='gen-excel']",
        "[class*='gen-excel']",
    ]

    for sel in generate_selectors:
        try:
            btn = page.locator(sel).first
            if btn.is_visible(timeout=3000):
                btn.click()
                log.debug(f"[{client_id}] Clicked Generate Excel: {sel}")
                return
        except Exception:
            pass

    # If none found, check IMS message one more time
    if _page_indicates_ims_required(page):
        raise IMSRequiredError(
            f"[{client_id}] 'Generate Excel' button not found — "
            f"IMS intervention likely required."
        )

    raise DownloadPageError(
        f"[{client_id}] Could not find 'Generate Excel File' button on page."
    )


def _wait_for_download_link(page: Page, client_id: str, month_name: str, year: int):
    """
    Poll the download page until the Excel download link appears.
    Raises DownloadPageError on timeout.
    Also re-checks for IMS messages that may appear after generation starts.
    """
    deadline = time.time() + config.EXCEL_DOWNLOAD_TIMEOUT
    poll_interval = config.DOWNLOAD_PAGE_POLL_INTERVAL

    download_link_selectors = [
        "a:has-text('Download')",
        "a:has-text('DOWNLOAD')",
        "a[href*='.xlsx']",
        "a[href*='download']",
        "button:has-text('Click here to download')",
        "[id*='downloadLink']",
        "[class*='download-link']",
    ]

    while time.time() < deadline:
        # Check if IMS error appeared after clicking generate
        if _page_indicates_ims_required(page):
            raise IMSRequiredError(
                f"[{client_id}] IMS intervention required for "
                f"{month_name} {year}."
            )

        for sel in download_link_selectors:
            try:
                link = page.locator(sel).first
                if link.is_visible(timeout=1000):
                    log.info(f"[{client_id}] Download link is ready.")
                    return
            except Exception:
                pass

        remaining = int(deadline - time.time())
        log.debug(
            f"[{client_id}] Waiting for download link... "
            f"({remaining}s remaining)"
        )
        time.sleep(poll_interval)

        # Try refreshing to check if file is ready (some portal versions)
        try:
            page.reload(wait_until="networkidle", timeout=15000)
            time.sleep(1)
        except Exception:
            pass

    raise DownloadPageError(
        f"[{client_id}] Download link did not appear within "
        f"{config.EXCEL_DOWNLOAD_TIMEOUT}s for {month_name} {year}."
    )


def _do_download(
    page: Page,
    context: BrowserContext,
    save_dir: str,
    client_id: str,
    client_name: str,
    month_name: str,
    year: int,
) -> str:
    """
    Click the final download link and intercept the file via
    Playwright's download event. Saves to save_dir.
    Returns absolute path to saved file.
    """
    Path(save_dir).mkdir(parents=True, exist_ok=True)

    download_link_selectors = [
        "a:has-text('Download')",
        "a:has-text('DOWNLOAD')",
        "a[href*='.xlsx']",
        "a[href*='download']",
        "button:has-text('Click here to download')",
        "[id*='downloadLink']",
        "[class*='download-link']",
    ]

    for sel in download_link_selectors:
        try:
            link = page.locator(sel).first
            if link.is_visible(timeout=2000):
                # Intercept the download before clicking
                with page.expect_download(timeout=120_000) as dl_info:
                    link.click()
                download = dl_info.value

                # Build save path — suggested_filename is a property, not a method
                suggested = download.suggested_filename
                if not suggested.endswith(".xlsx"):
                    safe_name = client_name.replace(" ", "_").replace("/", "_")
                    suggested = f"GSTR2B_{safe_name}_{month_name}_{year}.xlsx"

                save_path = str(Path(save_dir) / suggested)
                download.save_as(save_path)
                log.info(
                    f"[{client_id}] Download complete: {suggested}"
                )
                return save_path
        except Exception as e:
            log.debug(f"[{client_id}] Download attempt with '{sel}' failed: {e}")
            continue

    raise DownloadPageError(
        f"[{client_id}] Could not click download link for {month_name} {year}."
    )
