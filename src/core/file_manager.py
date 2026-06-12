# =============================================================
#  file_manager.py  —  FY logic + save downloaded file to
#                       correct client/FY/GSTR_2B folder
# =============================================================

import hashlib
import shutil
from pathlib import Path
from datetime import date, datetime

from run_log import get_logger

log = get_logger("file_manager")


# ── Financial Year Helpers ────────────────────────────────────

def get_download_month_year():
    """
    GSTR-2B is always for the PREVIOUS month.
    Running on 12 May 2026  →  returns (4, 2026, 'APRIL', 'APR')
    """
    today = date.today()
    if today.month == 1:
        m, y = 12, today.year - 1
    else:
        m, y = today.month - 1, today.year

    dt = datetime(y, m, 1)
    return m, y, dt.strftime("%B").upper(), dt.strftime("%b").upper()


def get_fy_for_month(month: int, year: int) -> str:
    """
    Indian FY: April (4) → March (3)
    April 2025 – March 2026  →  FY_2025_26
    """
    if month >= 4:
        fy_start, fy_end = year, year + 1
    else:
        fy_start, fy_end = year - 1, year
    return f"FY_{fy_start}_{str(fy_end)[2:]}"


# ── Folder + File Operations ──────────────────────────────────

def get_client_save_dir(
    base_path: str,
    client_name: str,
    month: int,
    year: int,
) -> Path:
    """
    Returns (and creates if needed):
    base_path / CLIENT_NAME / GST_RETURNS / FY_YYYY_YY / GSTR_2B
    """
    fy   = get_fy_for_month(month, year)
    path = Path(base_path) / client_name / "GST_RETURNS" / fy / "GSTR_2B"
    path.mkdir(parents=True, exist_ok=True)
    log.debug(f"Save dir ready: {path}")
    return path


def _file_hash(filepath: Path) -> str:
    """Compute SHA-256 hash of a file for duplicate detection."""
    h = hashlib.sha256()
    with open(filepath, "rb") as f:
        for chunk in iter(lambda: f.read(8192), b""):
            h.update(chunk)
    return h.hexdigest()


def move_to_client_folder(
    temp_file_path: str,
    save_dir: Path,
    client_id: str = "",
    client_name: str = "",
) -> Path:
    """
    Moves the downloaded file from temp folder to client's GSTR_2B folder.
    Keeps the original filename from GST portal.

    Duplicate detection: if a file with the same name AND same hash
    already exists in the destination, skip the move and return
    the existing path.

    Returns the final saved path.
    """
    src = Path(temp_file_path)
    dst = save_dir / src.name

    if not src.exists():
        log.error(f"[{client_id}] Source file not found: {src}")
        raise FileNotFoundError(f"Downloaded file not found: {src}")

    # Duplicate detection — same name + same content
    if dst.exists():
        src_hash = _file_hash(src)
        dst_hash = _file_hash(dst)
        if src_hash == dst_hash:
            log.info(
                f"[{client_id}] {client_name} — Identical file already exists, "
                f"skipping move: {dst.name}"
            )
            src.unlink()  # Clean up the temp file
            return dst
        else:
            log.info(
                f"[{client_id}] {client_name} — Overwriting existing file "
                f"(content differs): {dst.name}"
            )
            dst.unlink()

    shutil.move(str(src), str(dst))
    log.info(f"[{client_id}] {client_name} — Saved: {dst}")
    return dst


def cleanup_temp_dir(temp_dir: str):
    """
    Remove all files from the temp download directory.
    Called after each batch run to keep things clean.
    """
    temp_path = Path(temp_dir)
    if not temp_path.exists():
        return

    count = 0
    for f in temp_path.iterdir():
        if f.is_file():
            f.unlink()
            count += 1

    if count > 0:
        log.info(f"Cleaned up {count} file(s) from temp dir: {temp_dir}")