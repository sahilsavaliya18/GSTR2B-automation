# =============================================================
#  run_report.py  —  Post-run Excel report generator
#
#  Generates a color-coded Excel workbook after each batch run
#  summarising every client's result:
#
#    CLIENT_ID | CLIENT_NAME | PERIOD | STATUS | FILE_SAVED
#    | EMAIL_SENT | ERROR_DETAIL | TIMESTAMP
#
#  Status color coding:
#    GREEN  (#C6EFCE)  SUCCESS
#    ORANGE (#FFEB9C)  IMS_REQUIRED  (needs CA attention)
#    RED    (#FFC7CE)  all other failures
#
#  Saved to: config.RUN_REPORT_DIR/run_report_YYYYMMDD_HHMMSS.xlsx
# =============================================================

from datetime import datetime
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import (
    Font, Alignment, Border, Side, PatternFill,
)
from openpyxl.utils import get_column_letter

import config
from run_log import get_logger

log = get_logger("run_report")


# ── Color Palette ─────────────────────────────────────────────

_HEADER_BG   = "1F4E79"   # Dark blue — header row background
_HEADER_FG   = "FFFFFF"   # White — header text
_SUMMARY_BG  = "2E4057"   # Darker blue — summary block header
_SUMMARY_FG  = "FFFFFF"

# Status row fill colors (Excel hex, no #)
_COLOR_SUCCESS      = "C6EFCE"   # Light green
_COLOR_IMS_REQUIRED = "FFEB9C"   # Light amber / orange
_COLOR_FAIL         = "FFC7CE"   # Light red

# Status font colors (darker shades for readability)
_FONT_SUCCESS      = "276221"
_FONT_IMS_REQUIRED = "9C5700"
_FONT_FAIL         = "9C0006"


def _status_fill(status: str) -> PatternFill:
    if status == "SUCCESS":
        color = _COLOR_SUCCESS
    elif status == "IMS_REQUIRED":
        color = _COLOR_IMS_REQUIRED
    else:
        color = _COLOR_FAIL
    return PatternFill(start_color=color, end_color=color, fill_type="solid")


def _status_font(status: str, bold: bool = True) -> Font:
    if status == "SUCCESS":
        color = _FONT_SUCCESS
    elif status == "IMS_REQUIRED":
        color = _FONT_IMS_REQUIRED
    else:
        color = _FONT_FAIL
    return Font(name="Calibri", size=10, bold=bold, color=color)


def _thin_border() -> Border:
    side = Side(style="thin")
    return Border(left=side, right=side, top=side, bottom=side)


def _header_font() -> Font:
    return Font(name="Calibri", size=10, bold=True, color=_HEADER_FG)


def _header_fill() -> PatternFill:
    return PatternFill(
        start_color=_HEADER_BG, end_color=_HEADER_BG, fill_type="solid"
    )


def _summary_fill() -> PatternFill:
    return PatternFill(
        start_color=_SUMMARY_BG, end_color=_SUMMARY_BG, fill_type="solid"
    )


def _auto_width(ws, min_width: int = 12, max_width: int = 55):
    """Auto-adjust column widths based on content."""
    for col_cells in ws.columns:
        col_letter = get_column_letter(col_cells[0].column)
        max_len = 0
        for cell in col_cells:
            try:
                val = str(cell.value) if cell.value is not None else ""
                max_len = max(max_len, len(val))
            except Exception:
                pass
        ws.column_dimensions[col_letter].width = min(
            max(max_len + 3, min_width), max_width
        )


# ── Report Column Definitions ─────────────────────────────────

_COLUMNS = [
    "CLIENT_ID",
    "CLIENT_NAME",
    "PERIOD",
    "STATUS",
    "FILE_SAVED",
    "EMAIL_SENT",
    "ERROR_DETAIL",
    "TIMESTAMP",
]


# ── Main Report Generator ─────────────────────────────────────

def generate_run_report(results: list[dict[str, Any]]) -> str:
    """
    Generate the post-run Excel report.

    Each dict in results must have these keys (extras are ignored):
        client_id    : str  — GSTIN / registration number
        client_name  : str  — display name
        periods      : list[str]  — e.g. ["APRIL 2026", "MAY 2026"]
        status       : str  — SUCCESS / IMS_REQUIRED / LOGIN_FAIL / etc.
        file_paths   : list[str]  — paths of saved Excel files (may be empty)
        email_sent   : bool
        error        : str  — error detail (blank on success)
        timestamp    : str  — ISO format or human-readable

    Returns:
        str — absolute path to the saved report file.
    """
    ts_str  = datetime.now().strftime("%Y%m%d_%H%M%S")
    ts_disp = datetime.now().strftime("%d-%m-%Y %H:%M:%S")
    report_name = f"run_report_{ts_str}.xlsx"
    report_path = Path(config.RUN_REPORT_DIR) / report_name
    Path(config.RUN_REPORT_DIR).mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    ws = wb.active
    assert ws is not None, "Workbook.active returned None unexpectedly"
    ws.title = "GSTR-2B Run Report"

    # ── Summary Block ─────────────────────────────────────────
    total    = len(results)
    success  = sum(1 for r in results if r.get("status") == "SUCCESS")
    ims_req  = sum(1 for r in results if r.get("status") == "IMS_REQUIRED")
    failed   = total - success - ims_req

    summary_rows = [
        ("GSTR-2B BATCH RUN REPORT", None),
        ("Generated On", ts_disp),
        (None, None),
        ("TOTAL CLIENTS",   total),
        ("✅  SUCCESSFUL",  success),
        ("⚠️  IMS REQUIRED", ims_req),
        ("❌  FAILED",       failed),
        (None, None),
    ]

    for row_data in summary_rows:
        ws.append(list(row_data))

    # Style the title row
    title_cell = ws.cell(row=1, column=1)
    title_cell.font      = Font(name="Calibri", size=14, bold=True, color=_SUMMARY_FG)
    title_cell.fill      = _summary_fill()
    title_cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 24  # type: ignore

    # Style summary label/value rows (rows 2–8)
    for row_num in range(2, len(summary_rows) + 1):
        for col_num in range(1, 3):
            cell = ws.cell(row=row_num, column=col_num)
            cell.font      = Font(name="Calibri", size=10, bold=(col_num == 1))
            cell.alignment = Alignment(horizontal="left")

    # Color the count cells
    row_colors = {
        5: _COLOR_SUCCESS,      # SUCCESSFUL row
        6: _COLOR_IMS_REQUIRED, # IMS REQUIRED row
        7: _COLOR_FAIL,         # FAILED row
    }
    for row_num, color in row_colors.items():
        for col_num in range(1, 3):
            cell = ws.cell(row=row_num, column=col_num)
            cell.fill = PatternFill(
                start_color=color, end_color=color, fill_type="solid"
            )
            cell.font = Font(
                name="Calibri", size=10, bold=True,
                color={
                    _COLOR_SUCCESS:      _FONT_SUCCESS,
                    _COLOR_IMS_REQUIRED: _FONT_IMS_REQUIRED,
                    _COLOR_FAIL:         _FONT_FAIL,
                }.get(color, "000000"),
            )

    # Merge title cells across columns A–H
    ws.merge_cells("A1:H1")

    header_start_row = len(summary_rows) + 1  # row 9

    # ── Column Headers ────────────────────────────────────────
    for col_idx, col_name in enumerate(_COLUMNS, 1):
        cell = ws.cell(row=header_start_row, column=col_idx, value=col_name)
        cell.font      = _header_font()
        cell.fill      = _header_fill()
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border    = _thin_border()

    ws.row_dimensions[header_start_row].height = 20  # type: ignore

    # ── Data Rows ─────────────────────────────────────────────
    for r_idx, result in enumerate(results, start=1):
        data_row = header_start_row + r_idx

        status       = result.get("status", "ERROR")
        client_id    = result.get("client_id", "")
        client_name  = result.get("client_name", "")
        periods      = result.get("periods", [])
        file_paths   = result.get("file_paths", [])
        email_sent   = result.get("email_sent", False)
        error        = result.get("error", "")
        ts           = result.get("timestamp", ts_disp)

        # Format multi-period / multi-file as newline-separated
        period_str    = "\n".join(periods) if periods else ""
        file_path_str = "\n".join(str(p) for p in file_paths) if file_paths else ""
        email_str     = "Yes" if email_sent else "No"

        row_values = [
            client_id,
            client_name,
            period_str,
            status,
            file_path_str,
            email_str,
            error,
            ts,
        ]

        fill   = _status_fill(status)
        s_font = _status_font(status, bold=False)
        st_font = _status_font(status, bold=True)  # for STATUS column

        for col_idx, value in enumerate(row_values, 1):
            cell = ws.cell(row=data_row, column=col_idx, value=value)
            cell.fill      = fill
            cell.border    = _thin_border()
            cell.alignment = Alignment(
                horizontal="left", vertical="center", wrap_text=True
            )
            # STATUS column gets bold colored font
            cell.font = st_font if col_idx == 4 else s_font

        # Taller rows for multi-period entries
        ws.row_dimensions[data_row].height = 18 * max(len(periods), 1)  # type: ignore

    # ── Freeze pane below headers ─────────────────────────────
    ws.freeze_panes = ws.cell(row=header_start_row + 1, column=1)  # type: ignore

    # ── Auto-width columns ────────────────────────────────────
    _auto_width(ws)

    # ── Force wider columns for specific fields ───────────────
    ws.column_dimensions["E"].width = 50   # FILE_SAVED — long paths
    ws.column_dimensions["G"].width = 40   # ERROR_DETAIL

    # ── Save ──────────────────────────────────────────────────
    wb.save(str(report_path))
    log.info(f"Run report saved: {report_path}")
    return str(report_path)
