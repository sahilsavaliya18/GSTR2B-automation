# =============================================================
#  json_to_excel.py  --  Convert GSTR-2B JSON to Portal-format Excel
#
#  Produces the same sheets in the same order as the official
#  GST portal download (IMS mode / IFF + GSTR-1A live).
#  Exact match: sheet names, headers, colours, merges, column
#  widths, number formats — derived from generate.js (portal).
# =============================================================

import json
from pathlib import Path
from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.cell.cell import MergedCell as _MergedCell

# ── MONKEY PATCH: Fix "MergedCell.value is read-only" ─────────
# openpyxl's MergedCell uses __slots__ = ('row','column') and sets
# value = None as a class constant. Any attempt to assign .value on
# an instance raises AttributeError. This patch replaces the class
# constant with a property that silently ignores writes.
if not isinstance(_MergedCell.__dict__.get("value"), property):
    _mc_orig = _MergedCell.__dict__.get("value")
    def _mc_get(self):  # type: ignore
        return _mc_orig
    def _mc_set(self, v):  # type: ignore
        pass  # silently ignore — merged cells never hold values
    _MergedCell.value = property(_mc_get, _mc_set)  # type: ignore
# ──────────────────────────────────────────────────────────────

try:
    from run_log import get_logger
    log = get_logger("json_to_excel")
except ImportError:
    import logging
    log = logging.getLogger("json_to_excel")

# ── State Code Map ────────────────────────────────────────────────────
STATE_CODES = {
    "01":"Jammu & Kashmir",       "02":"Himachal Pradesh",    "03":"Punjab",
    "04":"Chandigarh",            "05":"Uttarakhand",         "06":"Haryana",
    "07":"Delhi",                 "08":"Rajasthan",           "09":"Uttar Pradesh",
    "10":"Bihar",                 "11":"Sikkim",              "12":"Arunachal Pradesh",
    "13":"Nagaland",              "14":"Manipur",             "15":"Mizoram",
    "16":"Tripura",               "17":"Meghalaya",           "18":"Assam",
    "19":"West Bengal",           "20":"Jharkhand",           "21":"Odisha",
    "22":"Chhattisgarh",          "23":"Madhya Pradesh",      "24":"Gujarat",
    "25":"Daman & Diu",           "26":"Dadra & Nagar Haveli","27":"Maharashtra",
    "28":"Andhra Pradesh (Old)",  "29":"Karnataka",           "30":"Goa",
    "31":"Lakshadweep",           "32":"Kerala",              "33":"Tamil Nadu",
    "34":"Puducherry",            "35":"Andaman & Nicobar",   "36":"Telangana",
    "37":"Andhra Pradesh",        "38":"Ladakh",              "97":"Other Territory",
}

MONTHS_S = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"]
MONTHS_L = ["January","February","March","April","May","June",
            "July","August","September","October","November","December"]

INV_TYPE_MAP  = {"R":"Regular","SEWP":"SEZ with payment",
                 "SEWOP":"SEZ without payment","DE":"Deemed Exports",
                 "CBW":"Customs Bonded Warehouse"}
NOTE_TYPE_MAP = {"C":"Credit Note","D":"Debit Note"}
SUPTYP_MAP    = {"R":"Regular","SEWP":"SEZ with payment",
                 "SEWOP":"SEZ without payment","DE":"Deemed Exports"}

# ── Advisory text (IFF live + GSTR-1A live mode — matches target) ─────
ADVISORY_TXT = (
    "FORM GSTR-2B has been generated on the basis of the information furnished "
    "by your suppliers in their respective FORMS GSTR-1/IFF including E-Commerce "
    "supplies, GSTR-1A, 5 and 6. It also contains information on imports of goods "
    "from the ICEGATE system. This information is for guidance purposes only."
)

# ── Style constants ───────────────────────────────────────────────────
_THIN  = Side(style="thin")
BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
CTR    = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT   = Alignment(horizontal="left",   vertical="center", wrap_text=False)
LEFT_W = Alignment(horizontal="left",   vertical="center", wrap_text=True)
RIGHT  = Alignment(horizontal="right",  vertical="center", wrap_text=True)

def _fill(hex_color: str) -> PatternFill:
    # Ensure 8-char ARGB (FF prefix = fully opaque)
    if len(hex_color) == 6:
        hex_color = "FF" + hex_color
    return PatternFill(start_color=hex_color, end_color=hex_color, fill_type="solid")

def _font(name="Calibri", size=11, bold=False, color="FF000000") -> Font:
    return Font(name=name, size=size, bold=bold, color=color)

# Colour constants (ARGB, 8-char, matches generate.js)
C_NAVY      = "FF203764"
C_DARK_NAVY = "FF002060"
C_MED_NAVY  = "FF1F4E78"
C_YELLOW    = "FFFFF2CC"
C_SALMON    = "FFFCE4D6"
C_ORANGE    = "FFC65911"
C_PEACH     = "FFF4B084"
C_PURPLE    = "FFDCC8DC"
C_GRAY      = "FFE4E4E4"
C_WHITE     = "FFFFFFFF"
C_BLACK     = "FF000000"

# ── Value helpers ─────────────────────────────────────────────────────
def _fmt_period(p):
    try:
        return f"{MONTHS_S[int(p[:2])-1]}'{p[4:6]}"
    except Exception:
        return p or ""

def _fmt_month_long(p):
    try:
        return MONTHS_L[int(p[:2]) - 1]
    except Exception:
        return p or ""

def _fmt_date(d):
    return (d or "").replace("-", "/")

def _state(pos):
    return STATE_CODES.get(str(pos).zfill(2), str(pos))

def _yn(v):
    return "Yes" if str(v).upper() in ("Y", "YES", "1", "TRUE") else "No"

def _empty(v):
    return v if v else ""

def _inv_type(t):
    return INV_TYPE_MAP.get(str(t).upper(), t or "")

def _note_type(t):
    return NOTE_TYPE_MAP.get(str(t).upper(), t or "")

def _fy(rtn_prd, fallback=""):
    try:
        m = int(rtn_prd[:2]); y = int(rtn_prd[2:6])
        return f"{y}-{str(y+1)[2:]}" if m >= 4 else f"{y-1}-{str(y)[2:]}"
    except Exception:
        return fallback

def _num(v):
    try:
        if isinstance(v, str):
            return float(v.replace(",", ""))
        return float(v) if v is not None else 0.0
    except (ValueError, TypeError):
        return 0.0

def _pct(v):
    """Return diffprcnt as '100%' string."""
    try:
        return str(int(float(str(v).replace("%","").strip()))) + "%"
    except Exception:
        return "100%"

# ── Low-level cell stylers ────────────────────────────────────────────
def _style_cell(cell, size, valign, bg_hex, fg_hex, bold,
                halign="center", wrap=True, font_name="Calibri"):
    cell.fill = _fill(bg_hex)
    cell.font = Font(name=font_name, size=size, bold=bold, color=fg_hex)
    cell.alignment = Alignment(horizontal=halign, vertical=valign, wrap_text=wrap)
    cell.border = BORDER

def _set_col_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

# ── Sheet primitives ──────────────────────────────────────────────────

def _title_row(ws, num_cols):
    """Row 1–3: dark navy GSTR-2B title bar."""
    c = ws.cell(row=1, column=1, value="Goods and Services Tax  - GSTR-2B")
    _style_cell(c, 22, "center", C_NAVY, C_WHITE, False)
    ws.merge_cells(start_row=1, start_column=1, end_row=3, end_column=num_cols)
    ws.row_dimensions[1].height = 45

def _section_row(ws, num_cols, row, text):
    """Yellow section banner."""
    c = ws.cell(row=row, column=1, value=text)
    _style_cell(c, 11, "top", C_YELLOW, C_BLACK, True, halign="left", wrap=False)
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=num_cols)
    for col in range(1, num_cols + 1):
        ws.cell(row=row, column=col).fill = _fill(C_YELLOW)
    ws.row_dimensions[row].height = 18

def _hdr_cell(ws, row, col, value, bg, size=9, bold=True):
    cell = ws.cell(row=row, column=col, value=value or None)
    _style_cell(cell, size, "center", bg, C_WHITE, bold)
    return cell

def _data_rows(ws, rows, start):
    """Write data rows (Calibri 11, borders, left-align by default)."""
    for ri, row in enumerate(rows, start):
        for ci, val in enumerate(row, 1):
            if val is None:
                val = ""
            cell = ws.cell(row=ri, column=ci, value=val)
            cell.font = _font("Calibri", 11, False, C_BLACK)
            cell.border = BORDER
            cell.alignment = Alignment(wrap_text=True)
        ws.row_dimensions[ri].height = 14


# ── Header builder for 2-row headers (generic) ───────────────────────

def _build_2row_header(ws, row1, headers):
    """
    headers = list of dicts:
      {val, merge_type, size}
        merge_type = "vert"  → merge (row1, col): (row1+1, col)
                   = "horiz" → merge (row1, col): (row1, col+span-1); span inferred
                   = "sub"   → sub-header in row1+1
    This is a low-level builder used by each sheet function explicitly.
    """
    pass  # Not used below; we use explicit merge calls instead


# ── Data row parsers ──────────────────────────────────────────────────

def _b2b_rows(b2b):
    rows = []
    for sup in b2b:
        ctin = sup.get("ctin", ""); trdnm = sup.get("trdnm", "")
        supprd = sup.get("supprd", ""); fildt = sup.get("supfildt", "")
        for inv in sup.get("inv", []):
            rows.append([
                ctin, trdnm,
                inv.get("inum",""), _inv_type(inv.get("typ","")),
                _fmt_date(inv.get("dt","")), _num(inv.get("val",0)),
                _state(inv.get("pos","")), _yn(inv.get("rev","N")),
                _num(inv.get("txval",0)),
                _num(inv.get("igst",0)), _num(inv.get("cgst",0)),
                _num(inv.get("sgst",0)), _num(inv.get("cess",0)),
                _fmt_period(supprd), _fmt_date(fildt),
                _yn(inv.get("itcavl","N")), _empty(inv.get("rsn","")),
                _pct(inv.get("diffprcnt","100")),
                _empty(inv.get("srctyp","")), _empty(inv.get("irn","")),
                _empty(_fmt_date(inv.get("irngendate",""))),
            ])
    return rows


def _b2ba_rows(b2ba):
    """B2BA IMS: 26 cols."""
    rows = []
    for sup in b2ba:
        ctin = sup.get("ctin",""); trdnm = sup.get("trdnm","")
        supprd = sup.get("supprd",""); fildt = sup.get("supfildt","")
        for inv in sup.get("inv", []):
            itcavl = _yn(inv.get("itcavl","N"))
            if itcavl == "Yes":
                red_req = inv.get("itcRedReq","")
                if red_req == "Y": red_req = "Yes"
                elif red_req == "N": red_req = "No"
                decl_igst = _num(inv.get("declIgst",0)) if inv.get("declIgst","NA") != "NA" else "NA"
                decl_cgst = _num(inv.get("declCgst",0)) if inv.get("declCgst","NA") != "NA" else "NA"
                decl_sgst = _num(inv.get("declSgst",0)) if inv.get("declSgst","NA") != "NA" else "NA"
                decl_cess = _num(inv.get("declCess",0)) if inv.get("declCess","NA") != "NA" else "NA"
                remarks = inv.get("remarks","")
            else:
                red_req = ""; decl_igst = ""; decl_cgst = ""; decl_sgst = ""; decl_cess = ""; remarks = ""
            rows.append([
                inv.get("oinum",""), _fmt_date(inv.get("oidt","")),
                ctin, trdnm,
                inv.get("inum",""), _inv_type(inv.get("typ","")),
                _fmt_date(inv.get("dt","")), _num(inv.get("val",0)),
                _state(inv.get("pos","")), _yn(inv.get("rev","N")),
                _num(inv.get("txval",0)),
                _num(inv.get("igst",0)), _num(inv.get("cgst",0)),
                _num(inv.get("sgst",0)), _num(inv.get("cess",0)),
                red_req, decl_igst, decl_cgst, decl_sgst, decl_cess, remarks,
                _fmt_period(supprd), _fmt_date(fildt),
                itcavl, _empty(inv.get("rsn","")),
                _pct(inv.get("diffprcnt","100")),
            ])
    return rows


def _cdnr_rows(cdnr):
    """CDNR IMS: 28 cols."""
    rows = []
    for sup in cdnr:
        ctin = sup.get("ctin",""); trdnm = sup.get("trdnm","")
        supprd = sup.get("supprd",""); fildt = sup.get("supfildt","")
        for nt in sup.get("nt", []):
            typ = _note_type(nt.get("typ",""))
            suptyp = SUPTYP_MAP.get(nt.get("suptyp","R"), nt.get("suptyp","Regular"))
            itcavl = _yn(nt.get("itcavl","N"))
            # Debit notes or Credit notes with itcavl=No: empty ITC reduction fields
            if typ == "Debit Note" or (typ == "Credit Note" and itcavl == "No"):
                red_req = ""; decl_igst = ""; decl_cgst = ""; decl_sgst = ""; decl_cess = ""; remarks = ""
            else:
                red_req = nt.get("itcRedReq","")
                if red_req == "Y": red_req = "Yes"
                elif red_req == "N": red_req = "No"
                decl_igst = _num(nt.get("declIgst",0)) if nt.get("declIgst","NA") != "NA" else "NA"
                decl_cgst = _num(nt.get("declCgst",0)) if nt.get("declCgst","NA") != "NA" else "NA"
                decl_sgst = _num(nt.get("declSgst",0)) if nt.get("declSgst","NA") != "NA" else "NA"
                decl_cess = _num(nt.get("declCess",0)) if nt.get("declCess","NA") != "NA" else "NA"
                remarks = nt.get("remarks","")
                if not remarks: remarks = "No remarks available"
            rows.append([
                ctin, trdnm,
                nt.get("ntnum",""), typ, suptyp,
                _fmt_date(nt.get("dt","")), _num(nt.get("val",0)),
                _state(nt.get("pos","")), _yn(nt.get("rev","N")),
                _num(nt.get("txval",0)),
                _num(nt.get("igst",0)), _num(nt.get("cgst",0)),
                _num(nt.get("sgst",0)), _num(nt.get("cess",0)),
                red_req, decl_igst, decl_cgst, decl_sgst, decl_cess, remarks,
                _fmt_period(supprd), _fmt_date(fildt),
                itcavl, _empty(nt.get("rsn","")),
                _pct(nt.get("diffprcnt","100")),
                _empty(nt.get("srctyp","")), _empty(nt.get("irn","")),
                _empty(_fmt_date(nt.get("irngendate",""))),
            ])
    return rows


def _cdnra_rows(cdnra):
    rows = []
    for sup in cdnra:
        ctin = sup.get("ctin",""); trdnm = sup.get("trdnm","")
        supprd = sup.get("supprd",""); fildt = sup.get("supfildt","")
        for nt in sup.get("nt", []):
            rows.append([
                _note_type(nt.get("typ","")), nt.get("ontnum",""),
                _fmt_date(nt.get("odt","")),
                ctin, trdnm,
                nt.get("ntnum",""), _note_type(nt.get("typ","")),
                SUPTYP_MAP.get(nt.get("suptyp","R"), nt.get("suptyp","Regular")),
                _fmt_date(nt.get("dt","")), _num(nt.get("val",0)),
                _state(nt.get("pos","")), _yn(nt.get("rev","N")),
                _num(nt.get("txval",0)),
                _num(nt.get("igst",0)), _num(nt.get("cgst",0)),
                _num(nt.get("sgst",0)), _num(nt.get("cess",0)),
                "NA", "NA", "NA", "NA", "NA",
                nt.get("rsn",""),
                _fmt_period(supprd), _fmt_date(fildt),
                _yn(nt.get("itcavl","N")), nt.get("rsn",""), "100%",
                nt.get("srctyp",""), nt.get("irn",""),
                _fmt_date(nt.get("irngendate","")),
            ])
    return rows


def _eco_rows(eco):
    rows = []
    for rec in eco:
        ctin = rec.get("ctin",""); trdnm = rec.get("trdnm","")
        supprd = rec.get("supprd",""); fildt = rec.get("supfildt","")
        for doc in rec.get("doclist", []):
            rows.append([
                ctin, trdnm,
                doc.get("docnum",""), doc.get("doctyp",""),
                _fmt_date(doc.get("dt","")), _num(doc.get("val",0)),
                _state(doc.get("pos","")), _num(doc.get("txval",0)),
                _num(doc.get("igst",0)), _num(doc.get("cgst",0)),
                _num(doc.get("sgst",0)), _num(doc.get("cess",0)),
                _fmt_period(supprd), _fmt_date(fildt),
                _yn(doc.get("itcavl","N")), _empty(doc.get("rsn","")),
                _empty(doc.get("srctyp","")), _empty(doc.get("irn","")),
                _empty(_fmt_date(doc.get("irngendate",""))),
            ])
    return rows


def _isd_rows(isd):
    rows = []
    for rec in isd:
        ctin = rec.get("ctin",""); trdnm = rec.get("trdnm","")
        supprd = rec.get("supprd",""); fildt = rec.get("supfildt","")
        for doc in rec.get("doclist", []):
            rows.append([
                ctin, trdnm,
                doc.get("doctyp",""), doc.get("inum",""),
                _fmt_date(doc.get("dt","")),
                doc.get("oinv_num",""), _fmt_date(doc.get("oinv_dt","")),
                _num(doc.get("igst",0)), _num(doc.get("cgst",0)),
                _num(doc.get("sgst",0)), _num(doc.get("cess",0)),
                _fmt_period(supprd), _fmt_date(fildt),
                _yn(doc.get("itcavl","N")),
            ])
    return rows


def _isda_rows(isda):
    rows = []
    for rec in isda:
        ctin = rec.get("ctin",""); trdnm = rec.get("trdnm","")
        supprd = rec.get("supprd",""); fildt = rec.get("supfildt","")
        for doc in rec.get("doclist", []):
            rows.append([
                doc.get("odoctyp",""), doc.get("odoc_num",""),
                _fmt_date(doc.get("odt","")),
                ctin, trdnm,
                doc.get("doctyp",""), doc.get("inum",""),
                _fmt_date(doc.get("dt","")),
                doc.get("oinv_num",""), _fmt_date(doc.get("oinv_dt","")),
                _num(doc.get("igst",0)), _num(doc.get("cgst",0)),
                _num(doc.get("sgst",0)), _num(doc.get("cess",0)),
                _fmt_period(supprd), _fmt_date(fildt),
                _yn(doc.get("itcavl","N")),
            ])
    return rows


def _impg_rows(impg):
    return [[
        _fmt_date(r.get("stin","")), r.get("portcd",""),
        r.get("benum",""), _fmt_date(r.get("bedt","")),
        _num(r.get("txval",0)), _num(r.get("igst",0)), _num(r.get("cess",0)),
    ] for r in impg]


def _impga_rows(impga):
    return [[
        _fmt_date(r.get("stin","")), r.get("portcd",""),
        r.get("benum",""), _fmt_date(r.get("bedt","")),
        _num(r.get("txval",0)), _num(r.get("igst",0)), _num(r.get("cess",0)),
        r.get("amdtyp",""), _num(r.get("oigst",0)),
        _num(r.get("ocess",0)), _num(r.get("otxval",0)),
    ] for r in impga]


def _impgsez_rows(impgsez):
    return [[
        r.get("ctin",""), r.get("trdnm",""),
        _fmt_date(r.get("stin","")), r.get("portcd",""),
        r.get("benum",""), _fmt_date(r.get("bedt","")),
        _num(r.get("txval",0)), _num(r.get("igst",0)), _num(r.get("cess",0)), "",
    ] for r in impgsez]


def _impgseza_rows(impgseza):
    return [[
        r.get("ctin",""), r.get("trdnm",""),
        _fmt_date(r.get("stin","")), r.get("portcd",""),
        r.get("benum",""), _fmt_date(r.get("bedt","")),
        _num(r.get("txval",0)), _num(r.get("igst",0)), _num(r.get("cess",0)),
        r.get("amdtyp",""), _num(r.get("oigst",0)),
        _num(r.get("ocess",0)), _num(r.get("otxval",0)),
    ] for r in impgseza]


# ── ITC Summary ───────────────────────────────────────────────────────

def _get_tax(obj, *keys):
    cur = obj
    for k in keys:
        if not isinstance(cur, dict): return 0.0
        cur = cur.get(k, {})
    if isinstance(cur, (int, float)): return float(cur)
    if isinstance(cur, str): return _num(cur)
    return 0.0


def _build_itc_parts(itcsumm, section_key):
    s = itcsumm.get(section_key, {}) if itcsumm else {}

    def row(sno, heading, table, obj, *path, adv=""):
        cur = obj
        for k in path:
            cur = cur.get(k, {}) if isinstance(cur, dict) else {}
        return (sno, heading, table,
                _num(cur.get("igst",0)) if isinstance(cur,dict) else 0.0,
                _num(cur.get("cgst",0)) if isinstance(cur,dict) else 0.0,
                _num(cur.get("sgst",0)) if isinstance(cur,dict) else 0.0,
                _num(cur.get("cess",0)) if isinstance(cur,dict) else 0.0,
                adv)

    if section_key == "itcavl":
        adv1 = "Net input tax credit may be availed under Table 4(A)(5) of FORM GSTR-3B."
        adv2 = "Net input tax credit may be availed under Table 4(A)(4) of FORM GSTR-3B."
        adv3 = ("These supplies shall be declared in Table 3.1(d) of FORM GSTR-3B for payment of tax. \n"
                " Credit may be availed under Table 4(A)(3) of FORM GSTR-3B on payment of tax.")
        adv4 = "Net input tax credit may be availed under Table 4(A)(1) of FORM GSTR-3B."
        adv_b = ("If this is positive, Credit shall be reversed under Table 4(B)(2) of FORM GSTR-3B. \n"
                 " If this is negative, then credit may be reclaimed subject to reversal of the same "
                 "on an earlier instance.")
        part_a = [
            row("I",   "All other ITC - Supplies from registered persons other than reverse charge (IMS)",
                "4(A)(5)", s, "nonrevsup", adv=adv1),
            row("",    "B2B - Invoices (IMS)",               "", s, "nonrevsup", "b2b"),
            row("",    "B2B - Debit notes (IMS)",            "", s, "nonrevsup", "cdnr"),
            row("",    "ECO - Documents (IMS)",              "", s, "nonrevsup", "ecom"),
            row("",    "B2B - Invoices (Amendment) (IMS)",   "", s, "nonrevsup", "b2ba"),
            row("",    "B2B - Debit notes (Amendment) (IMS)","", s, "nonrevsup", "cdnra"),
            row("",    "ECO - Documents (Amendment) (IMS)",  "", s, "nonrevsup", "ecoma"),
            row("II",  "Inward Supplies from ISD",     "4(A)(4)", s, "isdsup", adv=adv2),
            row("",    "ISD - Invoices",               "", s, "isdsup", "isd"),
            row("",    "ISD - Invoices (Amendment)",   "", s, "isdsup", "isda"),
            row("III", "Inward Supplies liable for reverse charge",
                "3.1(d) \n 4(A)(3)", s, "revsup", adv=adv3),
            row("",    "B2B - Invoices",               "", s, "revsup", "b2b"),
            row("",    "B2B - Debit notes",            "", s, "revsup", "cdnr"),
            row("",    "B2B - Invoices (Amendment)",   "", s, "revsup", "b2ba"),
            row("",    "B2B - Debit notes (Amendment)","", s, "revsup", "cdnra"),
            row("IV",  "Import of Goods",              "4(A)(1)", s, "imports", adv=adv4),
            row("",    "IMPG - Import of goods from overseas", "", s, "imports", "impg"),
            row("",    "IMPG (Amendment)",             "", s, "imports", "impga"),
            row("",    "IMPGSEZ - Import of goods from SEZ ", "", s, "imports", "impgsez"),
            row("",    "IMPGSEZ (Amendment)",          "", s, "imports", "impgasez"),
        ]
        part_b = [
            row("I",   "Others",                       "4(B)(2)", s, "othersup", adv=adv_b),
            row("",    "B2B - Credit notes (IMS)",           "4(A)(5)", s, "othersup", "cdnr"),
            row("",    "B2B - Credit notes (Amendment) (IMS)","4(A)(5)", s, "othersup", "cdnra"),
            row("",    "B2B - Credit notes (Reverse charge) (IMS)","4(A)(3)", s, "othersup", "cdnrrev"),
            row("",    "B2B - Credit notes (Reverse charge)(Amendment) (IMS)","4(A)(3)",
                s, "othersup", "cdnrarev"),
            row("",    "ISD - Credit notes",           "4(A)(4)", s, "othersup", "isd"),
            row("",    "ISD - Credit notes (Amendment) ","4(A)(4)", s, "othersup", "isda"),
        ]

    elif section_key == "itcunavl":
        adv_i   = " Such credit shall not be taken and has to be reported in table 4(D)(2) of FORM GSTR-3B."
        adv_ii  = " Such credit shall not be taken and has to be reported in table 4(D)(2) of FORM GSTR-3B."
        adv_iii = ("These supplies shall be declared in Table 3.1(d) of FORM GSTR-3B for payment of tax. \n"
                   " Such credit shall not be taken and has to be reported in table 4(D)(2) of FORM GSTR-3B.")
        adv_iv  = " Such credit shall not be taken and has to be reported in table 4(D)(2) of FORM GSTR-3B."
        adv_b   = ("These Credit Notes are not eligible to net-off against relevant ITC "
                   "available tables [Table 4A(4,5)].")
        part_a = [
            row("I",   "All other ITC - Supplies from registered persons other than reverse charge",
                "4(D)(2)", s, "nonrevsup", adv=adv_i),
            row("",    "B2B - Invoices",               "", s, "nonrevsup", "b2b"),
            row("",    "B2B - Debit notes",            "", s, "nonrevsup", "cdnr"),
            row("",    "ECO - Documents",              "", s, "nonrevsup", "ecom"),
            row("",    "B2B - Invoices (Amendment)",   "", s, "nonrevsup", "b2ba"),
            row("",    "B2B - Debit notes (Amendment)","", s, "nonrevsup", "cdnra"),
            row("",    "ECO - Documents (Amendment)",  "", s, "nonrevsup", "ecoma"),
            row("II",  "Inward Supplies from ISD",     "4(D)(2)", s, "isdsup", adv=adv_ii),
            row("",    "ISD - Invoices",               "", s, "isdsup", "isd"),
            row("",    "ISD - Invoices (Amendment)",   "", s, "isdsup", "isda"),
            row("III", "Inward Supplies liable for reverse charge","3.1(d) \n 4(D)(2)", s, "revsup", adv=adv_iii),
            row("",    "B2B - Invoices",               "", s, "revsup", "b2b"),
            row("",    "B2B - Debit notes",            "", s, "revsup", "cdnr"),
            row("",    "B2B - Invoices (Amendment)",   "", s, "revsup", "b2ba"),
            row("",    "B2B - Debit notes (Amendment)","", s, "revsup", "cdnra"),
            row("IV",  "Import of Goods",              "4(D)(2)", s, "imports", adv=adv_iv),
            row("",    "IMPG - Import of goods from overseas", "", s, "imports", "impg"),
            row("",    "IMPG (Amendment)",             "", s, "imports", "impga"),
            row("",    "IMPGSEZ - Import of goods from SEZ",   "", s, "imports", "impgsez"),
            row("",    "IMPGSEZ (Amendment)",          "", s, "imports", "impgasez"),
        ]
        part_b = [
            row("I",   "Others",                       "NA", s, "othersup", adv=adv_b),
            row("",    "B2B - Credit notes (IMS)",     "NA", s, "othersup", "cdnr"),
            row("",    "B2B - Credit notes (Amendment) (IMS)","NA", s, "othersup", "cdnra"),
            row("",    "B2B - Credit notes (Reverse charge) (IMS)","NA", s, "othersup", "cdnrrev"),
            row("",    "B2B - Credit notes (Reverse charge)(Amendment) (IMS)","NA", s, "othersup", "cdnrarev"),
            row("",    "ISD - Credit notes",           "NA", s, "othersup", "isd"),
            row("",    "ISD - Credit notes (Amendment) ","NA", s, "othersup", "isda"),
        ]

    elif section_key == "itcRev":
        adv_rev = "Such credit shall be reversed and has to be reported in table 4(B)(2) of FORM GSTR-3B."
        part_a = [
            row("I",   "ITC Reversal on account of Rule 37A ", "4(B)(2)", s, "othersup", adv=adv_rev),
            row("",    "B2B - Invoices",               "", s, "othersup", "b2b"),
            row("",    "B2B - Debit notes",            "", s, "othersup", "cdnr"),
            row("",    "B2B - Invoices (Amendment)",   "", s, "othersup", "b2ba"),
            row("",    "B2B - Debit notes (Amendment)","", s, "othersup", "cdnra"),
        ]
        part_b = []

    elif section_key == "itcRejected":
        adv_rej   = "Input tax credit cannot be availed in FORM GSTR-3B."
        adv_rej_b = ("These Credit Notes are not eligible to net-off against relevant ITC "
                     "available tables [Table 4A(4,5)].")
        part_a = [
            row("I",   "All other ITC - Supplies from registered persons other than reverse charge (IMS)",
                "NA", s, "nonrevsup", adv=adv_rej),
            row("",    "B2B - Invoices (IMS)",               "", s, "nonrevsup", "b2b"),
            row("",    "B2B - Debit notes (IMS)",            "", s, "nonrevsup", "cdnr"),
            row("",    "ECO - Documents (IMS)",              "", s, "nonrevsup", "ecom"),
            row("",    "B2B - Invoices (Amendment) (IMS)",   "", s, "nonrevsup", "b2ba"),
            row("",    "B2B - Debit notes (Amendment) (IMS)","", s, "nonrevsup", "cdnra"),
            row("",    "ECO - Documents (Amendment) (IMS)",  "", s, "nonrevsup", "ecoma"),
            row("II",  "Inward Supplies from ISD",     "NA", s, "isdsup", adv=adv_rej),
            row("",    "ISD - Invoices",               "", s, "isdsup", "isd"),
            row("",    "ISD - Invoices (Amendment)",   "", s, "isdsup", "isda"),
        ]
        part_b = [
            row("I",   "Others",                       "NA", s, "othersup", adv=adv_rej_b),
            row("",    "B2B - Credit notes (IMS)",     "NA", s, "othersup", "cdnr"),
            row("",    "B2B - Credit notes (Amendment) (IMS)","NA", s, "othersup", "cdnra"),
            row("",    "ISD - Credit notes",           "NA", s, "othersup", "isd"),
            row("",    "ISD - Credit notes (Amendment) ","NA", s, "othersup", "isda"),
        ]
    else:
        part_a, part_b = [], []

    return {"part_a": part_a, "part_b": part_b}


def _s_itc_summary(wb, sheet_name, display_title, itcsumm, section_key,
                   section_banner, part_a_label, part_b_label, part_b_row):
    ws = wb.create_sheet(sheet_name)
    N = 10

    c = ws.cell(row=1, column=1, value="FORM GSTR-2B")
    _style_cell(c, 12, "center", C_DARK_NAVY, C_WHITE, False)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=N)
    ws.row_dimensions[1].height = 16

    a = ws.cell(row=2, column=1, value=ADVISORY_TXT)
    _style_cell(a, 8, "center", C_PEACH, C_BLACK, True)
    ws.merge_cells(start_row=2, start_column=1, end_row=4, end_column=N)
    for r in range(2, 5):
        for c2 in range(1, N+1):
            ws.cell(row=r, column=c2).fill = _fill(C_PEACH)
    ws.row_dimensions[2].height = 40

    A = ws.cell(row=5, column=1, value=f"FORM SUMMARY - {display_title}")
    _style_cell(A, 11, "center", C_MED_NAVY, C_WHITE, False, halign="left")
    ws.merge_cells(start_row=5, start_column=1, end_row=5, end_column=N)
    for c2 in range(1, N+1):
        ws.cell(row=5, column=c2).fill = _fill(C_MED_NAVY)
    ws.row_dimensions[5].height = 16

    HDR = ["S.no.", "Heading", "GSTR-3B table",
           "Integrated Tax  (\u20b9)", "Central Tax (\u20b9)",
           "State/UT Tax (\u20b9)", "Cess  (\u20b9)", "Advisory", "", ""]
    for ci, h in enumerate(HDR, 1):
        cell = ws.cell(row=6, column=ci, value=h or None)
        _style_cell(cell, 8, "center", C_DARK_NAVY, C_WHITE, True)
    ws.merge_cells(start_row=6, start_column=8, end_row=6, end_column=10)
    for c2 in range(8, 11):
        _style_cell(ws.cell(row=6, column=c2), 8, "center", C_DARK_NAVY, C_WHITE, True)
    ws.row_dimensions[6].height = 20

    c7 = ws.cell(row=7, column=1, value=section_banner)
    _style_cell(c7, 8, "center", C_ORANGE, C_WHITE, True, halign="left")
    ws.merge_cells(start_row=7, start_column=1, end_row=7, end_column=N)
    for c2 in range(1, N+1):
        ws.cell(row=7, column=c2).fill = _fill(C_ORANGE)
    ws.row_dimensions[7].height = 14

    pA = ws.cell(row=8, column=1, value="Part A")
    _style_cell(pA, 8, "center", C_PEACH, C_BLACK, True, halign="left")
    pAt = ws.cell(row=8, column=2, value=part_a_label)
    _style_cell(pAt, 8, "center", C_PEACH, C_BLACK, True, halign="left")
    ws.merge_cells(start_row=8, start_column=2, end_row=8, end_column=N)
    for c2 in range(2, N+1):
        ws.cell(row=8, column=c2).fill = _fill(C_PEACH)
    ws.row_dimensions[8].height = 14

    parts = _build_itc_parts(itcsumm, section_key)
    _write_itc_rows(ws, parts["part_a"], 9, N)
    current_row = 9 + len(parts["part_a"])

    if parts["part_b"] and part_b_label:
        pB = ws.cell(row=part_b_row, column=1, value="Part B")
        _style_cell(pB, 8, "center", C_PEACH, C_BLACK, True, halign="left")
        pBt = ws.cell(row=part_b_row, column=2, value=part_b_label)
        _style_cell(pBt, 8, "center", C_PEACH, C_BLACK, True, halign="left")
        ws.merge_cells(start_row=part_b_row, start_column=2,
                       end_row=part_b_row, end_column=N)
        for c2 in range(2, N+1):
            ws.cell(row=part_b_row, column=c2).fill = _fill(C_PEACH)
        ws.row_dimensions[part_b_row].height = 14
        _write_itc_rows(ws, parts["part_b"], part_b_row + 1, N)

    _apply_itc_merges(ws, parts["part_a"], 9, N)
    if parts["part_b"]:
        _apply_itc_merges(ws, parts["part_b"], part_b_row + 1, N)

    _set_col_widths(ws, [6.14, 29, 6.57, 8.44, 8.44, 8.44, 8.44, 8.44, 8.44, 15.44])
    ws.freeze_panes = "A7"


def _write_itc_rows(ws, rows, start_row, n_cols):
    for ri, (sno, heading, table, igst, cgst, sgst, cess, adv) in enumerate(rows, start_row):
        ws.row_dimensions[ri].height = 14
        for col, val in [(1,sno),(2,heading),(3,table),(4,igst),(5,cgst),(6,sgst),(7,cess),(8,adv)]:
            cell = ws.cell(row=ri, column=col, value=val)
            cell.font   = Font(name="Calibri", size=9)
            cell.border = BORDER
            cell.alignment = Alignment(wrap_text=True)
            if sno and sno != "":
                if col in (1, 3):
                    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
                if col in (2, 3):
                    cell.font = Font(name="Calibri", size=9, bold=True)
            if col in (4, 5, 6, 7):
                cell.alignment = Alignment(horizontal="right")
                cell.number_format = "0.00"
        ws.merge_cells(start_row=ri, start_column=8, end_row=ri, end_column=10)
        for c2 in range(8, 11):
            cell = ws.cell(row=ri, column=c2)
            cell.border = BORDER
            cell.font   = Font(name="Calibri", size=9)
            cell.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")


def _apply_itc_merges(ws, rows, start_row, n_cols):
    i = 0
    while i < len(rows):
        sno = rows[i][0]
        if sno and sno != "":
            j = i + 1
            while j < len(rows) and (not rows[j][0] or rows[j][0] == ""):
                j += 1
            if j > i + 1:
                r_start = start_row + i; r_end = start_row + j - 1
                try:
                    ws.cell(r_start, 1).alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
                    ws.merge_cells(start_row=r_start, start_column=1, end_row=r_end, end_column=1)
                except Exception: pass
                try:
                    ws.cell(r_start, 3).fill = _fill(C_WHITE)
                    ws.cell(r_start, 3).alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
                    ws.merge_cells(start_row=r_start, start_column=3, end_row=r_end, end_column=3)
                except Exception: pass
                
                # Unmerge the row-level merges applied by _write_itc_rows
                for r_idx in range(r_start, r_end + 1):
                    try:
                        ws.unmerge_cells(start_row=r_idx, start_column=8, end_row=r_idx, end_column=10)
                    except Exception:
                        pass
                
                try:
                    ws.cell(r_start, 8).fill = _fill(C_WHITE)
                    ws.cell(r_start, 8).alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
                    ws.merge_cells(start_row=r_start, start_column=8, end_row=r_end, end_column=10)
                except Exception: pass
            i = j
        else:
            i += 1


# ── Read me ───────────────────────────────────────────────────────────

def _s_readme(wb, data, rtn_prd, lgnm="", trdnm="", gen_date=""):
    ws = wb.create_sheet("Read me")
    ws.sheet_properties.showGridLines = False

    c = ws.cell(row=1, column=1, value="Goods and Services Tax  - GSTR-2B")
    _style_cell(c, 22, "center", C_NAVY, C_WHITE, False)
    ws.merge_cells("A1:F3")
    ws.row_dimensions[1].height = 30

    _lgnm  = lgnm  or data.get("lgnm", "")
    _trdnm = trdnm or data.get("trdnm", "")
    # Generation date: prefer JSON gendt/gendate, else today (date only, no time)
    if not gen_date:
        gen_date = (data.get("gendt","") or data.get("gendate","") or
                    data.get("gen_date","") or datetime.now().strftime("%d/%m/%Y"))
        if gen_date and len(gen_date) > 10:
            gen_date = gen_date[:10]
        gen_date = _fmt_date(gen_date)

    # USER_DETAILS_LBL (r<2 → yellow, r>=2 → salmon)
    info = [
        (4, "Financial Year",      _fy(rtn_prd, data.get("fy","")),  C_YELLOW),
        (5, "Tax Period",          _fmt_month_long(rtn_prd),          C_YELLOW),
        (6, "GSTIN",               data.get("gstin",""),              C_SALMON),
        (7, "Legal Name",          _lgnm,                             C_SALMON),
        (8, "Trade Name (if any)", _trdnm,                            C_SALMON),
        (9, "Date of generation",  gen_date,                          C_SALMON),
    ]

    for row, label, val, row_fill in info:
        a = ws.cell(row=row, column=1, value=label)
        a.font = Font(name="Calibri", size=11, color=C_BLACK)
        a.fill = _fill(row_fill); a.border = BORDER
        a.alignment = Alignment(horizontal="right", vertical="top")
        ws.cell(row=row, column=2).fill = _fill(row_fill)
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)

        cv = ws.cell(row=row, column=3, value=val)
        cv.font = Font(name="Calibri", size=11, color=C_BLACK)
        cv.fill = _fill(row_fill); cv.border = BORDER
        cv.alignment = Alignment(horizontal="left", vertical="top")
        for c2 in range(3, 7):
            ws.cell(row=row, column=c2).fill = _fill(row_fill)
        ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=6)
        ws.row_dimensions[row].height = 16

    ws.merge_cells("A11:F11")
    inst = ws.cell(row=11, column=1, value="GSTR-2B Data Entry Instructions")
    _style_cell(inst, 11, "top", C_GRAY, C_BLACK, True, halign="left")
    for c2 in range(1, 7):
        ws.cell(row=11, column=c2).fill = _fill(C_GRAY)
    ws.row_dimensions[11].height = 14

    # READ_ME_HEADER = ["Worksheet Name", "GSTR-2B Table Reference", "Field Name", "Instructions"]
    HDR = ["Worksheet Name", "GSTR-2B Table Reference", "Field Name", "Instructions"]
    for ci, h in enumerate(HDR, 1):
        if ci == 4:
            ws.merge_cells(start_row=12, start_column=4, end_row=12, end_column=6)
        cell = ws.cell(row=12, column=ci, value=h)
        _style_cell(cell, 11, "top", C_GRAY, C_BLACK, True, halign="left")
    for c2 in range(1, 7):
        ws.cell(row=12, column=c2).fill = _fill(C_GRAY)
    ws.row_dimensions[12].height = 14

    ws.column_dimensions["A"].width = 10.57
    ws.column_dimensions["B"].width = 25.15
    ws.column_dimensions["C"].width = 26.43
    ws.column_dimensions["D"].width = 29
    ws.column_dimensions["E"].width = 22.14
    ws.column_dimensions["F"].width = 23.71
    ws.sheet_state = "visible"


# ── B2B (IMS, 21 cols) ────────────────────────────────────────────────

def _s_b2b(wb, b2b):
    ws = wb.create_sheet("B2B")
    N = 21
    _title_row(ws, N)
    _section_row(ws, N, 4, "Taxable inward supplies received from registered persons")

    # Row 5: standalone merges (5,col → 6,col) or horizontal groups
    # A5:A6 GSTIN, B5:B6 Trade/Legal, C5:F5 Invoice Details,
    # G5:G6 POS, H5:H6 RC, I5:I6 Taxable Value,
    # J5:M5 Tax Amount, N5:N6 Period, O5:O6 FilingDate,
    # P5:P6 ITC Avail, Q5:Q6 Reason, R5:R6 Applicable%, S5:S6 Source, T5:T6 IRN, U5:U6 IRN Date
    row5_hdrs = [
        ("A5:A6", "GSTIN of supplier",                  9),
        ("B5:B6", "Trade/Legal name",                   9),
        ("C5:F5", "Invoice Details",                    9),
        ("G5:G6", "Place of supply",                    9),
        ("H5:H6", "Supply Attract Reverse Charge",      9),
        ("I5:I6", "Taxable Value (\u20b9)",             9),
        ("J5:M5", "Tax Amount",                         9),
        ("N5:N6", "GSTR-1/1A/IFF/GSTR-5 Period",       9),
        ("O5:O6", "GSTR-1/1A/IFF/GSTR-5 Filing Date",  9),
        ("P5:P6", "ITC Availability",                   9),
        ("Q5:Q6", "Reason",                             9),
        ("R5:R6", "Applicable % of Tax Rate",           9),
        ("S5:S6", "Source",                             9),
        ("T5:T6", "IRN",                                9),
        ("U5:U6", "IRN Date",                           9),
    ]
    for cell_range, val, size in row5_hdrs:
        c = ws.cell(row=5, column=_col_from_range(cell_range), value=val)
        _style_cell(c, size, "center", C_NAVY, C_WHITE, True)
        ws.merge_cells(cell_range)
    ws.row_dimensions[5].height = 32

    # Row 6 sub-headers (INV_HEADER_LBL at C-F, TAX_AMT_LBL at J-M)
    for ci, val in enumerate(["Invoice number", "Invoice type", "Invoice Date",
                               "Invoice Value(\u20b9)"], 3):
        c = ws.cell(row=6, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    for ci, val in enumerate(["Integrated Tax(\u20b9)", "Central Tax(\u20b9)",
                               "State/UT Tax(\u20b9)", "Cess(\u20b9)"], 10):
        c = ws.cell(row=6, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    ws.row_dimensions[6].height = 32
    ws.freeze_panes = "A7"

    rows = _b2b_rows(b2b)
    _data_rows(ws, rows, 7)
    # Apply alignment per generate.js: cols 1-5,7,15,17 left; 8,16 center; 6,9-13,18 right
    for ri, row in enumerate(rows, 7):
        for ci in range(1, N+1):
            cell = ws.cell(row=ri, column=ci)
            if ci in (1,2,3,4,5,7,15,17):
                cell.alignment = Alignment(horizontal="left", wrap_text=True)
            elif ci in (8,16):
                cell.alignment = Alignment(horizontal="center", wrap_text=True)
            elif ci in (6,9,10,11,12,13):
                cell.alignment = Alignment(horizontal="right", wrap_text=True)
                if ci != 6: cell.number_format = "0.00"
            elif ci == 18:
                cell.alignment = Alignment(horizontal="right", wrap_text=True)

    _set_col_widths(ws, [20,20,16.86,15.86,15.86,20,20,20,20,20,20,20,20,20,20,20,20,20,14,14,14])


# ── B2BA (IMS, 26 cols, 3-row header) ────────────────────────────────

def _s_b2ba(wb, b2ba):
    ws = wb.create_sheet("B2BA")
    N = 26
    _title_row(ws, N)
    _section_row(ws, N, 4, "Amendments to previously filed invoices by supplier")

    # Row 5
    c = ws.cell(row=5, column=1, value="Original Details")
    _style_cell(c, 11, "center", C_YELLOW, C_BLACK, True)
    ws.merge_cells("A5:B5")
    c = ws.cell(row=5, column=3, value="Revised Details")
    _style_cell(c, 11, "center", C_PURPLE, C_BLACK, True)
    ws.merge_cells("C5:Z5")
    ws.row_dimensions[5].height = 18

    # Row 6 (DOC_HEADER_B2BA_IFF_IMS_1A structure):
    # i=0-3: A6:A7, B6:B7, C6:C7, D6:D7
    # i=4: E6:H6, i=5-7: I6:I7, J6:J7, K6:K7, i=8: L6:O6
    # i=9: P6:P7, i=10: Q6:T6, i=11-16: U6:U7 ... Z6:Z7
    row6_vert = [  # (col, label)
        (1, "Invoice number"), (2, "Invoice Date"),
        (3, "GSTIN of supplier"), (4, "Trade/Legal name"),
        (9, "Place of supply"), (10, "Supply Attract Reverse Charge"),
        (11, "Taxable Value (\u20b9)"),
        (16, "Whether ITC to be reduced (Taxpayer\u2019s Input)"),
        (21, "Remarks"),
        (22, "GSTR-1/IFF/1A/GSTR-5 Period"),
        (23, "GSTR-1/IFF/1A/GSTR-5 Filing Date"),
        (24, "ITC Availability"), (25, "Reason"),
        (26, "Applicable % of Tax Rate"),
    ]
    for col, val in row6_vert:
        c = ws.cell(row=6, column=col, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
        ws.merge_cells(start_row=6, start_column=col, end_row=7, end_column=col)

    # E6:H6 Invoice Details group
    c = ws.cell(row=6, column=5, value="Invoice Details")
    _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    ws.merge_cells("E6:H6")

    # L6:O6 Tax Amount group
    c = ws.cell(row=6, column=12, value="Tax Amount")
    _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    ws.merge_cells("L6:O6")

    # Q6:T6 Amount declared group
    c = ws.cell(row=6, column=17, value="Amount declared by taxpayer for ITC reduction")
    _style_cell(c, 10, "center", C_NAVY, C_WHITE, True)
    ws.merge_cells("Q6:T6")

    ws.row_dimensions[6].height = 32

    # Row 7 sub-headers
    for ci, val in enumerate(["Invoice number","Invoice type","Invoice Date",
                               "Invoice Value(\u20b9)"], 5):
        c = ws.cell(row=7, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    for ci, val in enumerate(["Integrated Tax(\u20b9)","Central Tax(\u20b9)",
                               "State/UT Tax(\u20b9)","Cess(\u20b9)"], 12):
        c = ws.cell(row=7, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    for ci, val in enumerate(["Integrated Tax(\u20b9)","Central Tax(\u20b9)",
                               "State/UT Tax(\u20b9)","Cess(\u20b9)"], 17):
        c = ws.cell(row=7, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    ws.row_dimensions[7].height = 32
    ws.freeze_panes = "A8"

    rows = _b2ba_rows(b2ba)
    _data_rows(ws, rows, 8)
    _set_col_widths(ws, [14.14,14.14,20,20,15.86,15.86,15.86,20,20,16.71,20,16,16,16,16,
                         20,20,20,20,20,35,20,20,20,35,20])


# ── B2B-CDNR (IMS, 28 cols) ───────────────────────────────────────────

def _s_b2b_cdnr(wb, cdnr):
    ws = wb.create_sheet("B2B-CDNR")
    N = 28
    _title_row(ws, N)
    _section_row(ws, N, 4, "Debit/Credit notes (Original)")

    # Row 5: DOC_HEADER_CDNR_IFF_IMS_1A structure
    # i=0,1: A5:A6, B5:B6 (GSTIN, Trade/Legal)
    # i=2: C5:G5 (CDNR details group, 5 cols)
    # i=3,4,5: H5:H6, I5:I6, J5:J6 (POS, RC, Taxable Value)
    # i=6: K5:N5 (Tax Amount group)
    # i=7: O5:O6 (Whether ITC to be reduced)
    # i=8: P5:S5 (Amount declared group)
    # i>=9: standalone vertical merges
    row5_def = [
        ("A5:A6", "GSTIN of supplier",              9),
        ("B5:B6", "Trade/Legal name",               9),
        ("C5:G5", "Credit note/Debit note details", 9),
        ("H5:H6", "Place of supply",                9),
        ("I5:I6", "Supply Attract Reverse Charge",  9),
        ("J5:J6", "Taxable Value (\u20b9)",         9),
        ("K5:N5", "Tax Amount",                     9),
        ("O5:O6", "Whether ITC to be reduced (Taxpayer\u2019s Input)", 9),
        ("P5:S5", "Amount declared by taxpayer for ITC reduction", 10),
        ("T5:T6", "Remarks",                        9),
        ("U5:U6", "GSTR-1/IFF/1A/GSTR-5 Period",   9),
        ("V5:V6", "GSTR-1/IFF/1A/GSTR-5 Filing Date", 9),
        ("W5:W6", "ITC Availability",               9),
        ("X5:X6", "Reason",                         9),
        ("Y5:Y6", "Applicable % of Tax Rate",       9),
        ("Z5:Z6", "Source",                         9),
        ("AA5:AA6", "IRN",                          9),
        ("AB5:AB6", "IRN Date",                     9),
    ]
    for cell_range, val, size in row5_def:
        c = ws.cell(row=5, column=_col_from_range(cell_range), value=val)
        _style_cell(c, size, "center", C_NAVY, C_WHITE, True)
        ws.merge_cells(cell_range)
    ws.row_dimensions[5].height = 32

    # Row 6 sub-headers
    # CDNR_DTL_LBL at C6-G6
    for ci, val in enumerate(["Note number","Note type","Note Supply type",
                               "Note date","Note Value (\u20b9)"], 3):
        c = ws.cell(row=6, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    # TAX_AMT_LBL at K6-N6
    for ci, val in enumerate(["Integrated Tax(\u20b9)","Central Tax(\u20b9)",
                               "State/UT Tax(\u20b9)","Cess(\u20b9)"], 11):
        c = ws.cell(row=6, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    # TAX_AMT_LBL at P6-S6 (declared amounts)
    for ci, val in enumerate(["Integrated Tax(\u20b9)","Central Tax(\u20b9)",
                               "State/UT Tax(\u20b9)","Cess(\u20b9)"], 16):
        c = ws.cell(row=6, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    ws.row_dimensions[6].height = 32
    ws.freeze_panes = "A7"

    rows = _cdnr_rows(cdnr)
    _data_rows(ws, rows, 7)
    _set_col_widths(ws, [20,20,15.86,15.86,15.86,15.86,20,20,20,20,20,20,20,20,20,20,20,20,20,
                         35,20,20,20,35,20,20,20,20])


# ── B2B-CDNRA (IMS, 28 cols) ──────────────────────────────────────────

def _s_b2b_cdnra(wb, cdnra):
    ws = wb.create_sheet("B2B-CDNRA")
    N = 28
    _title_row(ws, N)
    _section_row(ws, N, 4, "Amendments to previously filed Credit/Debit notes by supplier")

    c = ws.cell(row=5, column=1, value="Original Details")
    _style_cell(c, 11, "center", C_YELLOW, C_BLACK, True)
    ws.merge_cells("A5:C5")
    c = ws.cell(row=5, column=4, value="Revised Details")
    _style_cell(c, 11, "center", C_PURPLE, C_BLACK, True)
    ws.merge_cells(f"D5:{get_column_letter(N)}5")
    ws.row_dimensions[5].height = 18

    # Row 6 vertical standalone
    row6_vert = [
        (1,"Note type"),(2,"Note number"),(3,"Note date"),
        (4,"GSTIN of supplier"),(5,"Trade/Legal name"),
        (11,"Place of supply"),(12,"Supply Attract Reverse Charge"),
        (13,"Taxable Value (\u20b9)"),
        (18,"Whether ITC to be reduced (Taxpayer\u2019s Input)"),
        (23,"Remarks"),(24,"GSTR-1/IFF/1A/GSTR-5 Period"),
        (25,"GSTR-1/IFF/1A/GSTR-5 Filing Date"),
        (26,"ITC Availability"),(27,"Reason"),(28,"Applicable % of Tax Rate"),
    ]
    for col, val in row6_vert:
        c = ws.cell(row=6, column=col, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
        ws.merge_cells(start_row=6, start_column=col, end_row=7, end_column=col)

    c = ws.cell(row=6, column=6, value="Credit note/Debit note details")
    _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    ws.merge_cells("F6:J6")

    c = ws.cell(row=6, column=14, value="Tax Amount")
    _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    ws.merge_cells("N6:Q6")

    c = ws.cell(row=6, column=19, value="Amount declared by taxpayer for ITC reduction")
    _style_cell(c, 10, "center", C_NAVY, C_WHITE, True)
    ws.merge_cells("S6:V6")
    ws.row_dimensions[6].height = 32

    # Row 7 sub-headers
    for ci, val in enumerate(["Note number","Note type","Note Supply type",
                               "Note date","Note Value (\u20b9)"], 6):
        c = ws.cell(row=7, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    for ci, val in enumerate(["Integrated Tax(\u20b9)","Central Tax(\u20b9)",
                               "State/UT Tax(\u20b9)","Cess(\u20b9)"], 14):
        c = ws.cell(row=7, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    for ci, val in enumerate(["Integrated Tax(\u20b9)","Central Tax(\u20b9)",
                               "State/UT Tax(\u20b9)","Cess(\u20b9)"], 19):
        c = ws.cell(row=7, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    ws.row_dimensions[7].height = 32
    ws.freeze_panes = "A8"

    rows = _cdnra_rows(cdnra)
    _data_rows(ws, rows, 8)
    _set_col_widths(ws, [20,20,20,20,20,15.86,15.86,15.86,15.86,20,20,20,20,20,20,20,20,20,20,20,20,20,35.01,20,20,35.01,20,20])


# ── ECO (IMS) ─────────────────────────────────────────────────────────

def _s_eco(wb, eco, rejected=False):
    name  = "ECO(Rejected)" if rejected else "ECO"
    title = ("ITC Rejected for documents reported by ECO on which ECO is liable to pay tax us 9(5)"
             if rejected else
             "Documents reported by ECO on which ECO is liable to pay tax u/s 9(5)")
    ws = wb.create_sheet(name)

    if rejected:
        N = 18
        _title_row(ws, N)
        _section_row(ws, N, 4, title)
        row5_def = [
            ("A5:A6","GSTIN of ECO",9), ("B5:B6","Trade/Legal name",9),
            ("C5:F5","Document details",9), ("G5:G6","Place of supply",9),
            ("H5:H6","Taxable value (\u20b9)",9), ("I5:L5","Tax amount",9),
            ("M5:M6","Remarks",9),
            ("N5:N6","GSTR-1/1A/IFF period",9), ("O5:O6","GSTR-1/1A/IFF filing date",9),
            ("P5:P6","Source",9), ("Q5:Q6","IRN",9), ("R5:R6","IRN Date",9),
        ]
    else:
        N = 19
        _title_row(ws, N)
        _section_row(ws, N, 4, title)
        row5_def = [
            ("A5:A6","GSTIN of ECO",9), ("B5:B6","Trade/Legal name",9),
            ("C5:F5","Document details",9), ("G5:G6","Place of supply",9),
            ("H5:H6","Taxable value (\u20b9)",9), ("I5:L5","Tax amount",9),
            ("M5:M6","GSTR-1/1A/IFF period",9), ("N5:N6","GSTR-1/1A/IFF filing date",9),
            ("O5:O6","ITC availability",9), ("P5:P6","Reason",9),
            ("Q5:Q6","Source",9), ("R5:R6","IRN",9), ("S5:S6","IRN Date",9),
        ]

    for cell_range, val, size in row5_def:
        c = ws.cell(row=5, column=_col_from_range(cell_range), value=val)
        _style_cell(c, size, "center", C_NAVY, C_WHITE, True)
        ws.merge_cells(cell_range)
    ws.row_dimensions[5].height = 32

    for ci, val in enumerate(["Document number","Document type",
                               "Document date","Document value(\u20b9)"], 3):
        c = ws.cell(row=6, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    for ci, val in enumerate(["Integrated Tax(\u20b9)","Central Tax(\u20b9)",
                               "State/UT Tax(\u20b9)","Cess(\u20b9)"], 9):
        c = ws.cell(row=6, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    ws.row_dimensions[6].height = 32
    ws.freeze_panes = "A7"

    rows = _eco_rows(eco)
    _data_rows(ws, rows, 7)
    if rejected:
        _set_col_widths(ws, [20,20,16.86,18,15.86,20,20,20,20,20,20,20,35.01,20,35.01,20,20,20])
    else:
        _set_col_widths(ws, [20,20,16.86,15.86,15.86,20,20,20,20,20,20,20,20,20,20,20,13.58,13.58,20])


# ── ECOA ──────────────────────────────────────────────────────────────

def _s_ecoa(wb, ecoa, rejected=False):
    name  = "ECOA(Rejected)" if rejected else "ECOA"
    title = ("  ITC Rejected for amendments to documents reported by ECO on which ECO is liable to pay tax u/s 9(5)"
             if rejected else
             "Amendments to documents reported by ECO on which ECO is liable to pay tax u/s 9(5)")
    ws = wb.create_sheet(name)

    if rejected:
        N = 17
        _title_row(ws, N)
        _section_row(ws, N, 4, title)
        c = ws.cell(row=5, column=1, value="Original Details")
        _style_cell(c, 11, "center", C_YELLOW, C_BLACK, True)
        ws.merge_cells("A5:B5")
        c = ws.cell(row=5, column=3, value="Revised Details")
        _style_cell(c, 11, "center", C_PURPLE, C_BLACK, True)
        ws.merge_cells(f"C5:{get_column_letter(N)}5")
        ws.row_dimensions[5].height = 18

        row6_vert = [
            (1,"Document number"),(2,"Document date"),(3,"GSTIN of ECO"),
            (4,"Trade/Legal name"),(9,"Place of supply"),(10,"Taxable value (\u20b9)"),
            (15,"Remarks"),(16,"GSTR-1/1A/IFF period"),
            (17,"GSTR-1/1A/IFF filing date"),
        ]
        for col, val in row6_vert:
            c = ws.cell(row=6, column=col, value=val)
            _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
            ws.merge_cells(start_row=6, start_column=col, end_row=7, end_column=col)

        c = ws.cell(row=6, column=5, value="Document details")
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
        ws.merge_cells("E6:H6")
        c = ws.cell(row=6, column=11, value="Tax amount")
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
        ws.merge_cells("K6:N6")
        ws.row_dimensions[6].height = 32

        for ci, val in enumerate(["Document number","Document type","Document date",
                                   "Document value(\u20b9)"], 5):
            c = ws.cell(row=7, column=ci, value=val)
            _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
        for ci, val in enumerate(["Integrated Tax(\u20b9)","Central Tax(\u20b9)",
                                   "State/UT Tax(\u20b9)","Cess(\u20b9)"], 11):
            c = ws.cell(row=7, column=ci, value=val)
            _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
        ws.row_dimensions[7].height = 32
        ws.freeze_panes = "A7"
        _set_col_widths(ws, [14.44,14.44,22,20,16.86,16.86,16.86,20,20,20,15.86,15.86,15.86,15.86,
                             35.01,20,20])
    else:
        N = 24
        _title_row(ws, N)
        _section_row(ws, N, 4, title)
        c = ws.cell(row=5, column=1, value="Original Details")
        _style_cell(c, 11, "center", C_YELLOW, C_BLACK, True)
        ws.merge_cells("A5:B5")
        c = ws.cell(row=5, column=3, value="Revised Details")
        _style_cell(c, 11, "center", C_PURPLE, C_BLACK, True)
        ws.merge_cells(f"C5:{get_column_letter(N)}5")
        ws.row_dimensions[5].height = 18

        row6_vert = [
            (1,"Document number"),(2,"Document date"),(3,"GSTIN of ECO"),
            (4,"Trade/Legal name"),(9,"Place of supply"),(10,"Taxable value (\u20b9)"),
            (15,"Whether ITC to be reduced (Taxpayer\u2019s Input)"),
            (20,"Remarks"),(21,"GSTR-1/1A/IFF period"),
            (22,"GSTR-1/1A/IFF filing date"),(23,"ITC availability"),
            (24,"Reason"),
        ]
        for col, val in row6_vert:
            c = ws.cell(row=6, column=col, value=val)
            _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
            ws.merge_cells(start_row=6, start_column=col, end_row=7, end_column=col)

        c = ws.cell(row=6, column=5, value="Document details")
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
        ws.merge_cells("E6:H6")
        c = ws.cell(row=6, column=11, value="Tax amount")
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
        ws.merge_cells("K6:N6")
        c = ws.cell(row=6, column=16, value="Amount declared by taxpayer for ITC reduction")
        _style_cell(c, 10, "center", C_NAVY, C_WHITE, True)
        ws.merge_cells("P6:S6")
        ws.row_dimensions[6].height = 32

        for ci, val in enumerate(["Document number","Document type","Document date",
                                   "Document value(\u20b9)"], 5):
            c = ws.cell(row=7, column=ci, value=val)
            _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
        for ci, val in enumerate(["Integrated Tax(\u20b9)","Central Tax(\u20b9)",
                                   "State/UT Tax(\u20b9)","Cess(\u20b9)"], 11):
            c = ws.cell(row=7, column=ci, value=val)
            _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
        for ci, val in enumerate(["Integrated Tax(\u20b9)","Central Tax(\u20b9)",
                                   "State/UT Tax(\u20b9)","Cess(\u20b9)"], 16):
            c = ws.cell(row=7, column=ci, value=val)
            _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
        ws.row_dimensions[7].height = 32
        ws.freeze_panes = "A7"
        _set_col_widths(ws, [14.44,14.44,22,20,16.86,16.86,16.86,20,20,20,15.86,15.86,15.86,15.86,
                             16,16,18,20,20,35,20,20,20,35.01])


# ── ISD ───────────────────────────────────────────────────────────────

def _s_isd(wb, isd, rejected=False):
    name  = "ISD(Rejected)" if rejected else "ISD"
    title = "ITC Rejected for ISD Credits" if rejected else "ISD Credits"
    ws = wb.create_sheet(name)
    if rejected:
        N = 13
    else:
        N = 14
    _title_row(ws, N)
    _section_row(ws, N, 4, title)

    row5_def = [
        ("A5:A6","GSTIN of ISD",9), ("B5:B6","Trade/Legal name",9),
        ("C5:C6","ISD Document type",9), ("D5:D6","ISD Document number",9),
        ("E5:E6","ISD Document date",9), ("F5:F6","Original Invoice Number",9),
        ("G5:G6","Original invoice date",9), ("H5:K5","Input tax distribution by ISD",9),
        ("L5:L6","ISD GSTR-6 Period",9), ("M5:M6","ISD GSTR-6 Filing Date",9),
    ]
    if not rejected:
        row5_def.append(("N5:N6","Eligibility of ITC",9))
    for cell_range, val, size in row5_def:
        c = ws.cell(row=5, column=_col_from_range(cell_range), value=val)
        _style_cell(c, size, "center", C_NAVY, C_WHITE, True)
        ws.merge_cells(cell_range)
    ws.row_dimensions[5].height = 32

    for ci, val in enumerate(["Integrated Tax(\u20b9)","Central Tax(\u20b9)",
                               "State/UT Tax(\u20b9)","Cess(\u20b9)"], 8):
        c = ws.cell(row=6, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    ws.row_dimensions[6].height = 32
    ws.freeze_panes = "A7"

    rows = _isd_rows(isd)
    _data_rows(ws, rows, 7)
    if rejected:
        _set_col_widths(ws, [20,20,20,16,18,16,16,16,16,16,16,16,16])
    else:
        _set_col_widths(ws, [20,20,20,16,18,16,16,16,16,16,16,16,16,17])


# ── ISDA ──────────────────────────────────────────────────────────────

def _s_isda(wb, isda, rejected=False):
    name  = "ISDA(Rejected)" if rejected else "ISDA"
    title = "ITC Rejected for amendments of ISD Credits received" if rejected else "Amendments ISD Credits received"
    ws = wb.create_sheet(name)
    if rejected:
        N = 16
    else:
        N = 17
    _title_row(ws, N)
    _section_row(ws, N, 4, title)

    c = ws.cell(row=5, column=1, value="Original Details")
    _style_cell(c, 11, "center", C_YELLOW, C_BLACK, True)
    ws.merge_cells("A5:C5")
    c = ws.cell(row=5, column=4, value="Revised Details")
    _style_cell(c, 11, "center", C_PURPLE, C_BLACK, True)
    ws.merge_cells(f"D5:{get_column_letter(N)}5")
    ws.row_dimensions[5].height = 18

    row6_vert = [
        (1,"ISD Document type"),(2,"Document Number"),(3,"Document date"),
        (4,"GSTIN of ISD"),(5,"Trade/Legal name"),(6,"ISD Document type"),
        (7,"ISD Document number"),(8,"ISD Document date"),
        (9,"Original Invoice Number"),(10,"Original invoice date"),
        (15,"ISD GSTR-6 Period"),(16,"ISD GSTR-6 Filing Date"),
    ]
    if not rejected:
        row6_vert.append((17,"Eligibility of ITC"))
    for col, val in row6_vert:
        c = ws.cell(row=6, column=col, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
        ws.merge_cells(start_row=6, start_column=col, end_row=7, end_column=col)

    c = ws.cell(row=6, column=11, value="Input tax distribution by ISD")
    _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    ws.merge_cells("K6:N6")
    ws.row_dimensions[6].height = 32

    for ci, val in enumerate(["Integrated Tax(\u20b9)","Central Tax(\u20b9)",
                               "State/UT Tax(\u20b9)","Cess(\u20b9)"], 11):
        c = ws.cell(row=7, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    ws.row_dimensions[7].height = 32
    ws.freeze_panes = "A8"

    rows = _isda_rows(isda)
    _data_rows(ws, rows, 8)
    if rejected:
        _set_col_widths(ws, [20,20,20,20,20,20,16,18,16,16,16,16,16,16,16,16])
    else:
        _set_col_widths(ws, [20,20,20,20,20,20,16,18,16,16,16,16,16,16,16,16,17])


# ── IMPG ─────────────────────────────────────────────────────────────

def _s_impg(wb, impg):
    ws = wb.create_sheet("IMPG")
    N = 7
    _title_row(ws, N)
    _section_row(ws, N, 4, "Import of goods from overseas on bill of entry")
    for cell_range, val, size in [
        ("A5:A6","Icegate Reference Date",9), ("B5:B6","Port Code",9),
        ("C5:E5","Bill of Entry Details",9), ("F5:G5","Amount of tax (\u20b9)",9),
    ]:
        c = ws.cell(row=5, column=_col_from_range(cell_range), value=val)
        _style_cell(c, size, "center", C_NAVY, C_WHITE, True)
        ws.merge_cells(cell_range)
    for ci, val in enumerate(["Number","Date","Taxable Value"], 3):
        c = ws.cell(row=6, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    for ci, val in enumerate(["Integrated Tax(\u20b9)","Cess(\u20b9)"], 6):
        c = ws.cell(row=6, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    ws.row_dimensions[5].height = 32; ws.row_dimensions[6].height = 32
    ws.freeze_panes = "A7"
    _data_rows(ws, _impg_rows(impg), 7)
    _set_col_widths(ws, [21.44,20,20,18,21.22,16,16])


def _s_impga(wb, impga):
    ws = wb.create_sheet("IMPGA")
    N = 8
    _title_row(ws, N)
    _section_row(ws, N, 4, "Import of goods from overseas on bill of entry (Amendments)")
    for cell_range, val, size in [
        ("A5:A6","Icegate Reference Date",9), ("B5:B6","Port Code",9),
        ("C5:E5","Bill of Entry Details",9), ("F5:G5","Amount of tax (\u20b9)",9),
        ("H5:H6","Type of Amendment",9),
    ]:
        c = ws.cell(row=5, column=_col_from_range(cell_range), value=val)
        _style_cell(c, size, "center", C_NAVY, C_WHITE, True)
        ws.merge_cells(cell_range)
    for ci, val in enumerate(["Number","Date","Taxable Value"], 3):
        c = ws.cell(row=6, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    for ci, val in enumerate(["Integrated Tax(\u20b9)","Cess(\u20b9)"], 6):
        c = ws.cell(row=6, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    # Portal has empty merges I5:I6 and J5:K5
    ws.merge_cells("I5:I6")
    ws.merge_cells("J5:K5")
    ws.row_dimensions[5].height = 24; ws.row_dimensions[6].height = 32
    ws.freeze_panes = "A7"
    _data_rows(ws, _impga_rows(impga), 7)
    _set_col_widths(ws, [21.44,20,20,18,21.22,16,16,13,18.72,16,16])


def _s_impgsez(wb, impgsez):
    ws = wb.create_sheet("IMPGSEZ")
    N = 10
    _title_row(ws, N)
    _section_row(ws, N, 4, "Import of goods from SEZ units/developers on bill of entry")
    for cell_range, val, size in [
        ("A5:A6","GSTIN of supplier",9), ("B5:B6","Trade/Legal name",9),
        ("C5:C6","Icegate Reference Date",9), ("D5:D6","Port Code",9),
        ("E5:G5","Bill of Entry Details",9), ("H5:I5","Amount of tax (\u20b9)",9),
    ]:
        c = ws.cell(row=5, column=_col_from_range(cell_range), value=val)
        _style_cell(c, size, "center", C_NAVY, C_WHITE, True)
        ws.merge_cells(cell_range)
    for ci, val in enumerate(["Number","Date","Taxable Value"], 5):
        c = ws.cell(row=6, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    for ci, val in enumerate(["Integrated Tax(\u20b9)","Cess(\u20b9)"], 8):
        c = ws.cell(row=6, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    ws.row_dimensions[5].height = 32; ws.row_dimensions[6].height = 32
    ws.freeze_panes = "A7"
    _data_rows(ws, _impgsez_rows(impgsez), 7)
    _set_col_widths(ws, [20,20,21.33,12.11,14.55,18,21.22,16,16,13])


def _s_impgseza(wb, impgseza):
    ws = wb.create_sheet("IMPGSEZA")
    N = 10
    _title_row(ws, N)
    _section_row(ws, N, 4, "Import of goods from SEZ units/developers on bill of entry (Amendments)")
    for cell_range, val, size in [
        ("A5:A6","GSTIN of supplier",9), ("B5:B6","Trade/Legal name",9),
        ("C5:C6","Icegate Reference Date",9), ("D5:D6","Port Code",9),
        ("E5:G5","Bill of Entry Details",9), ("H5:I5","Amount of tax (\u20b9)",9),
        ("J5:J6","Type of Amendment",9),
    ]:
        c = ws.cell(row=5, column=_col_from_range(cell_range), value=val)
        _style_cell(c, size, "center", C_NAVY, C_WHITE, True)
        ws.merge_cells(cell_range)
    for ci, val in enumerate(["Number","Date","Taxable Value"], 5):
        c = ws.cell(row=6, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    for ci, val in enumerate(["Integrated Tax(\u20b9)","Cess(\u20b9)"], 8):
        c = ws.cell(row=6, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    # Portal has empty merges K5:K6 and L5:M5
    ws.merge_cells("K5:K6")
    ws.merge_cells("L5:M5")
    ws.row_dimensions[5].height = 24.15; ws.row_dimensions[6].height = 32
    ws.freeze_panes = "A7"
    _data_rows(ws, _impgseza_rows(impgseza), 7)
    _set_col_widths(ws, [20,20,21.33,12.11,14.55,18,21.22,16,16,13,18.72,16,16])


# ── B2B (ITC Reversal) IMS ────────────────────────────────────────────

def _s_b2b_itc_rev(wb, b2b):
    ws = wb.create_sheet("B2B (ITC Reversal)")
    N = 21
    _title_row(ws, N)
    _section_row(ws, N, 4, "ITC Reversed - Others")
    row5_hdrs = [
        ("A5:A6","GSTIN of supplier",9), ("B5:B6","Trade/Legal name",9),
        ("C5:F5","Invoice Details",9), ("G5:G6","Place of supply",9),
        ("H5:H6","Supply Attract Reverse Charge",9),
        ("I5:I6","Taxable Value (\u20b9)",9), ("J5:M5","Tax Amount",9),
        ("N5:N6","GSTR-1/IFF/1A Period",9),
        ("O5:O6","GSTR-1/IFF/1A Filing Date",9),
        ("P5:P6","ITC Availability",9), ("Q5:Q6","Reason",9),
        ("R5:R6","Applicable % of Tax Rate",9),
        ("S5:S6","Source",9), ("T5:T6","IRN",9), ("U5:U6","IRN Date",9),
    ]
    for cell_range, val, size in row5_hdrs:
        c = ws.cell(row=5, column=_col_from_range(cell_range), value=val)
        _style_cell(c, size, "center", C_NAVY, C_WHITE, True)
        ws.merge_cells(cell_range)
    for ci, val in enumerate(["Invoice number","Invoice type","Invoice Date",
                               "Invoice Value(\u20b9)"], 3):
        c = ws.cell(row=6, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    for ci, val in enumerate(["Integrated Tax(\u20b9)","Central Tax(\u20b9)",
                               "State/UT Tax(\u20b9)","Cess(\u20b9)"], 10):
        c = ws.cell(row=6, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    ws.row_dimensions[5].height = 32; ws.row_dimensions[6].height = 32
    ws.freeze_panes = "A7"
    rows = _b2b_rows(b2b)
    _data_rows(ws, rows, 7)
    _set_col_widths(ws, [20,20,16.86,15.86,15.86,20,20,20,20,20,20,20,20,20,20,35.01,20,20,20,20,20])


# ── B2BA (ITC Reversal) IMS ───────────────────────────────────────────

def _s_b2ba_itc_rev(wb, b2ba):
    ws = wb.create_sheet("B2BA (ITC Reversal)")
    N = 20
    _title_row(ws, N)
    _section_row(ws, N, 4, "Amendments to previously filed invoices by supplier (ITC reversal)")
    c = ws.cell(row=5, column=1, value="Original Details")
    _style_cell(c, 11, "center", C_YELLOW, C_BLACK, True)
    ws.merge_cells("A5:B5")
    c = ws.cell(row=5, column=3, value="Revised Details")
    _style_cell(c, 11, "center", C_PURPLE, C_BLACK, True)
    ws.merge_cells(f"C5:{get_column_letter(N)}5")
    ws.row_dimensions[5].height = 18

    row6_vert = [
        (1,"Invoice number"),(2,"Invoice Date"),(3,"GSTIN of supplier"),
        (4,"Trade/Legal name"),(9,"Place of supply"),(10,"Supply Attract Reverse Charge"),
        (11,"Taxable Value (\u20b9)"),(16,"GSTR-1/IFF/1A Period"),
        (17,"GSTR-1/IFF/1A Filing Date"),(18,"ITC Availability"),
        (19,"Reason"),(20,"Applicable % of Tax Rate"),
    ]
    for col, val in row6_vert:
        c = ws.cell(row=6, column=col, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
        ws.merge_cells(start_row=6, start_column=col, end_row=7, end_column=col)
    c = ws.cell(row=6, column=5, value="Invoice Details")
    _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    ws.merge_cells("E6:H6")
    c = ws.cell(row=6, column=12, value="Tax Amount")
    _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    ws.merge_cells("L6:O6")
    ws.row_dimensions[6].height = 32

    for ci, val in enumerate(["Invoice number","Invoice type","Invoice Date",
                               "Invoice Value(\u20b9)"], 5):
        c = ws.cell(row=7, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    for ci, val in enumerate(["Integrated Tax(\u20b9)","Central Tax(\u20b9)",
                               "State/UT Tax(\u20b9)","Cess(\u20b9)"], 12):
        c = ws.cell(row=7, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    ws.row_dimensions[7].height = 32
    ws.freeze_panes = "A8"
    rows = _b2ba_rows(b2ba)
    _data_rows(ws, rows, 8)
    _set_col_widths(ws, [14.11,14.11,20,20,15.86,15.86,15.86,20,20,16.66,20,16,16,16,16,
                         15.58,20,20,20,20])


# ── B2B-DNR ───────────────────────────────────────────────────────────

def _s_b2b_dnr(wb, dnr):
    ws = wb.create_sheet("B2B-DNR")
    N = 22
    _title_row(ws, N)
    _section_row(ws, N, 4, "Debit notes (Original)")
    row5_hdrs = [
        ("A5:A6","GSTIN of supplier",9), ("B5:B6","Trade/Legal name",9),
        ("C5:G5","Debit note details",9), ("H5:H6","Place of supply",9),
        ("I5:I6","Supply Attract Reverse Charge",9),
        ("J5:J6","Taxable Value (\u20b9)",9), ("K5:N5","Tax Amount",9),
        ("O5:O6","GSTR-1/IFF/1A Period",9), ("P5:P6","GSTR-1/IFF/1A Filing Date",9),
        ("Q5:Q6","ITC Availability",9), ("R5:R6","Reason",9),
        ("S5:S6","Applicable % of Tax Rate",9),
        ("T5:T6","Source",9), ("U5:U6","IRN",9), ("V5:V6","IRN Date",9),
    ]
    for cell_range, val, size in row5_hdrs:
        c = ws.cell(row=5, column=_col_from_range(cell_range), value=val)
        _style_cell(c, size, "center", C_NAVY, C_WHITE, True)
        ws.merge_cells(cell_range)
    for ci, val in enumerate(["Note number","Note type","Note Supply type",
                               "Note date","Note Value (\u20b9)"], 3):
        c = ws.cell(row=6, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    for ci, val in enumerate(["Integrated Tax(\u20b9)","Central Tax(\u20b9)",
                               "State/UT Tax(\u20b9)","Cess(\u20b9)"], 11):
        c = ws.cell(row=6, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    ws.row_dimensions[5].height = 32; ws.row_dimensions[6].height = 32
    ws.freeze_panes = "A7"
    rows = _cdnr_rows(dnr)
    _data_rows(ws, rows, 7)
    _set_col_widths(ws, [20,20,15.86,15.86,15.86,15.86,20,35,20,20,20,20,20,20,20,20,20,13.58,20,20,85,20])


# ── B2B-DNRA ─────────────────────────────────────────────────────────

def _s_b2b_dnra(wb, dnra):
    ws = wb.create_sheet("B2B-DNRA")
    N = 23
    _title_row(ws, N)
    _section_row(ws, N, 4, "Amendments to previously filed Debit notes by supplier")
    c = ws.cell(row=5, column=1, value="Original Details")
    _style_cell(c, 11, "center", C_YELLOW, C_BLACK, True)
    ws.merge_cells("A5:C5")
    c = ws.cell(row=5, column=4, value="Revised Details")
    _style_cell(c, 11, "center", C_PURPLE, C_BLACK, True)
    ws.merge_cells(f"D5:{get_column_letter(N)}5")
    ws.row_dimensions[5].height = 18

    row6_vert = [
        (1,"Note type"),(2,"Note number"),(3,"Note date"),
        (4,"GSTIN of supplier"),(5,"Trade/Legal name"),
        (11,"Place of supply"),(12,"Supply Attract Reverse Charge"),
        (13,"Rate(%)"),(14,"Taxable Value (\u20b9)"),
        (19,"GSTR-1/IFF/GSTR-1A Period"),(20,"GSTR-1/IFF/GSTR-1A Filing Date"),
        (21,"ITC Availability"),(22,"Reason"),(23,"Applicable % of Tax Rate"),
    ]
    for col, val in row6_vert:
        c = ws.cell(row=6, column=col, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
        ws.merge_cells(start_row=6, start_column=col, end_row=7, end_column=col)
    c = ws.cell(row=6, column=6, value="Debit note details")
    _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    ws.merge_cells("F6:J6")
    c = ws.cell(row=6, column=14, value="Tax Amount")
    _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    ws.merge_cells("N6:Q6")
    # R6:R7 standalone
    c = ws.cell(row=6, column=18, value="Tax Amount")
    _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    ws.merge_cells("R6:R7")
    ws.row_dimensions[6].height = 32

    for ci, val in enumerate(["Note number","Note type","Note Supply type",
                               "Note date","Note Value (\u20b9)"], 6):
        c = ws.cell(row=7, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    for ci, val in enumerate(["Integrated Tax(\u20b9)","Central Tax(\u20b9)",
                               "State/UT Tax(\u20b9)","Cess(\u20b9)"], 15):
        c = ws.cell(row=7, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    ws.row_dimensions[7].height = 32
    ws.freeze_panes = "A7"
    rows = _cdnra_rows(dnra)
    _data_rows(ws, rows, 7)
    _set_col_widths(ws, [20,20,20,20,20,15.86,15.86,15.86,15.86,20,20,20,20,20,20,20,20,20,20,20,35,20,13.58])


# ── Rejected sheets ───────────────────────────────────────────────────

def _s_b2b_rej(wb, b2b):
    ws = wb.create_sheet("B2B(Rejected)")
    N = 19
    _title_row(ws, N)
    _section_row(ws, N, 4, "ITC Rejected for taxable inward supplies received from registered persons")
    row5_hdrs = [
        ("A5:A6","GSTIN of supplier",9), ("B5:B6","Trade/Legal name",9),
        ("C5:F5","Invoice Details",9), ("G5:G6","Place of supply",9),
        ("H5:H6","Taxable Value (\u20b9)",9), ("I5:L5","Tax Amount",9),
        ("M5:M6","Remarks",9), ("N5:N6","GSTR-1/1A/IFF/GSTR-5 Period",9),
        ("O5:O6","GSTR-1/1A/IFF/GSTR-5 Filing Date",9),
        ("P5:P6","Applicable % of Tax Rate",9),
        ("Q5:Q6","Source",9), ("R5:R6","IRN",9), ("S5:S6","IRN Date",9),
    ]
    for cell_range, val, size in row5_hdrs:
        c = ws.cell(row=5, column=_col_from_range(cell_range), value=val)
        _style_cell(c, size, "center", C_NAVY, C_WHITE, True)
        ws.merge_cells(cell_range)
    for ci, val in enumerate(["Invoice number","Invoice type","Invoice Date",
                               "Invoice Value(\u20b9)"], 3):
        c = ws.cell(row=6, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    for ci, val in enumerate(["Integrated Tax(\u20b9)","Central Tax(\u20b9)",
                               "State/UT Tax(\u20b9)","Cess(\u20b9)"], 9):
        c = ws.cell(row=6, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    ws.row_dimensions[5].height = 32; ws.row_dimensions[6].height = 32
    ws.freeze_panes = "A7"
    rows = _b2b_rows(b2b)
    _data_rows(ws, rows, 7)
    _set_col_widths(ws, [20,20,16.86,15.86,15.86,20,20,20,20,20,20,20,35,20,20,14,20,18,18])


def _s_b2ba_rej(wb, b2ba):
    ws = wb.create_sheet("B2BA(Rejected)")
    N = 18
    _title_row(ws, N)
    _section_row(ws, N, 4, "ITC Rejected for amendments to previously filed invoices by supplier")
    c = ws.cell(row=5, column=1, value="Original Details")
    _style_cell(c, 11, "center", C_YELLOW, C_BLACK, True)
    ws.merge_cells("A5:B5")
    c = ws.cell(row=5, column=3, value="Revised Details")
    _style_cell(c, 11, "center", C_PURPLE, C_BLACK, True)
    ws.merge_cells(f"C5:{get_column_letter(N)}5")
    ws.row_dimensions[5].height = 18

    row6_vert = [
        (1,"Invoice number"),(2,"Invoice Date"),(3,"GSTIN of supplier"),
        (4,"Trade/Legal name"),(9,"Place of supply"),(10,"Taxable Value (\u20b9)"),
        (15,"Remarks"),(16,"GSTR-1/IFF/1A/GSTR-5 Period"),
        (17,"GSTR-1/IFF/1A/GSTR-5 Filing Date"),(18,"Applicable % of Tax Rate"),
    ]
    for col, val in row6_vert:
        c = ws.cell(row=6, column=col, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
        ws.merge_cells(start_row=6, start_column=col, end_row=7, end_column=col)
    c = ws.cell(row=6, column=5, value="Invoice Details")
    _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    ws.merge_cells("E6:H6")
    ws.merge_cells("K6:N6")
    c = ws.cell(row=6, column=11, value="Tax Amount")
    _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    ws.row_dimensions[6].height = 32

    for ci, val in enumerate(["Invoice number","Invoice type","Invoice Date",
                               "Invoice Value(\u20b9)"], 5):
        c = ws.cell(row=7, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    for ci, val in enumerate(["Integrated Tax(\u20b9)","Central Tax(\u20b9)",
                               "State/UT Tax(\u20b9)","Cess(\u20b9)"], 11):
        c = ws.cell(row=7, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    ws.row_dimensions[7].height = 32
    ws.freeze_panes = "A7"
    rows = _b2ba_rows(b2ba)
    _data_rows(ws, rows, 7)
    _set_col_widths(ws, [14.11,14.11,20,20,15.86,17,15.86,20,20,20,16,16,16,16,35,20,20,20])


def _s_cdnr_rej(wb, cdnr):
    ws = wb.create_sheet("B2B-CDNR(Rejected)")
    N = 20
    _title_row(ws, N)
    _section_row(ws, N, 4, "ITC Rejected for Debit/Credit notes (Original)")
    row5_hdrs = [
        ("A5:A6","GSTIN of supplier",9), ("B5:B6","Trade/Legal name",9),
        ("C5:G5","Credit note/Debit note details",9), ("H5:H6","Place of supply",9),
        ("I5:I6","Taxable Value (\u20b9)",9), ("J5:M5","Tax Amount",9),
        ("N5:N6","Remarks",9), ("O5:O6","GSTR-1/IFF/1A/GSTR-5 Period",9),
        ("P5:P6","GSTR-1/IFF/1A/GSTR-5 Filing Date",9),
        ("Q5:Q6","Applicable % of Tax Rate",9),
        ("R5:R6","Source",9), ("S5:S6","IRN",9), ("T5:T6","IRN Date",9),
    ]
    for cell_range, val, size in row5_hdrs:
        c = ws.cell(row=5, column=_col_from_range(cell_range), value=val)
        _style_cell(c, size, "center", C_NAVY, C_WHITE, True)
        ws.merge_cells(cell_range)
    for ci, val in enumerate(["Note number","Note type","Note Supply type",
                               "Note date","Note Value (\u20b9)"], 3):
        c = ws.cell(row=6, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    for ci, val in enumerate(["Integrated Tax(\u20b9)","Central Tax(\u20b9)",
                               "State/UT Tax(\u20b9)","Cess(\u20b9)"], 10):
        c = ws.cell(row=6, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    ws.row_dimensions[5].height = 32; ws.row_dimensions[6].height = 32
    ws.freeze_panes = "A7"
    rows = _cdnr_rows(cdnr)
    _data_rows(ws, rows, 7)
    _set_col_widths(ws, [20,20,15.86,15.86,15.86,15.86,20,20,20,20,20,20,20,35,20,20,20,20,20,20])


def _s_cdnra_rej(wb, cdnra):
    ws = wb.create_sheet("B2B-CDNRA(Rejected)")
    N = 20
    _title_row(ws, N)
    _section_row(ws, N, 4, "ITC Rejected for amendments to previously filed Credit/Debit notes by supplier")
    c = ws.cell(row=5, column=1, value="Original Details")
    _style_cell(c, 11, "center", C_YELLOW, C_BLACK, True)
    ws.merge_cells("A5:C5")
    c = ws.cell(row=5, column=4, value="Revised Details")
    _style_cell(c, 11, "center", C_PURPLE, C_BLACK, True)
    ws.merge_cells(f"D5:{get_column_letter(N)}5")
    ws.row_dimensions[5].height = 18

    row6_vert = [
        (1,"Note type"),(2,"Note number"),(3,"Note date"),
        (4,"GSTIN of supplier"),(5,"Trade/Legal name"),
        (11,"Place of supply"),(12,"Taxable Value (\u20b9)"),
        (17,"Remarks"),(18,"GSTR-1/IFF/1A/GSTR-5 Period"),
        (19,"GSTR-1/IFF/1A/GSTR-5 Filing Date"),(20,"Applicable % of Tax Rate"),
    ]
    for col, val in row6_vert:
        c = ws.cell(row=6, column=col, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
        ws.merge_cells(start_row=6, start_column=col, end_row=7, end_column=col)
    c = ws.cell(row=6, column=6, value="Credit note/Debit note details")
    _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    ws.merge_cells("F6:J6")
    c = ws.cell(row=6, column=13, value="Tax Amount")
    _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    ws.merge_cells("M6:P6")
    ws.row_dimensions[6].height = 32

    for ci, val in enumerate(["Note number","Note type","Note Supply type",
                               "Note date","Note Value (\u20b9)"], 6):
        c = ws.cell(row=7, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    for ci, val in enumerate(["Integrated Tax(\u20b9)","Central Tax(\u20b9)",
                               "State/UT Tax(\u20b9)","Cess(\u20b9)"], 13):
        c = ws.cell(row=7, column=ci, value=val)
        _style_cell(c, 9, "center", C_NAVY, C_WHITE, True)
    ws.row_dimensions[7].height = 32
    ws.freeze_panes = "A7"
    rows = _cdnra_rows(cdnra)
    _data_rows(ws, rows, 7)
    _set_col_widths(ws, [20,20,20,20,20,15.86,15.86,15.86,15.86,20,20,20,20,20,20,20,35,20,20,20])


def _s_eco_rej(wb, eco):
    _s_eco(wb, eco, rejected=True)


def _s_ecoa_rej(wb, ecoa):
    _s_ecoa(wb, ecoa, rejected=True)


def _s_isd_rej(wb, isd):
    _s_isd(wb, isd, rejected=True)


def _s_isda_rej(wb, isda):
    _s_isda(wb, isda, rejected=True)


# ── Helper: column number from cell range string ──────────────────────

def _col_from_range(cell_range):
    """Extract the start column number from a range like 'A5:B6' or 'AA5:AB6'."""
    start = cell_range.split(":")[0]  # e.g. 'A5' or 'AA5'
    col_str = "".join(ch for ch in start if ch.isalpha())
    from openpyxl.utils import column_index_from_string
    return column_index_from_string(col_str)


# ── Main public function ──────────────────────────────────────────────

def convert_gstr2b_json_to_excel(
    json_path: str,
    excel_path: str = "",
    lgnm: str = "",
    trdnm: str = "",
) -> str:
    json_path = str(json_path)
    if not excel_path:
        excel_path = json_path.replace(".json", ".xlsx")

    log.info(f"Converting GSTR-2B JSON -> Excel: {Path(json_path).name}")

    with open(json_path, "r", encoding="utf-8") as f:
        raw = json.load(f)

    data     = raw.get("data", raw)
    docdata  = data.get("docdata", {})
    itcsumm  = data.get("itcsumm", {})
    rtn_prd  = str(data.get("rtnprd", data.get("fp", "")))
    gen_date = _fmt_date(data.get("gendt", data.get("gendate", "")))

    b2b      = docdata.get("b2b",      [])
    b2ba     = docdata.get("b2ba",     [])
    cdnr     = docdata.get("cdnr",     [])
    cdnra    = docdata.get("cdnra",    [])
    eco      = docdata.get("ecom",     []) or docdata.get("eco", [])
    ecoa     = docdata.get("ecoma",    []) or docdata.get("ecoa", [])
    isd      = docdata.get("isd",      [])
    isda     = docdata.get("isda",     [])
    impg     = docdata.get("impg",     [])
    impga    = docdata.get("impga",    [])
    impgsez  = docdata.get("impgsez",  [])
    impgseza = docdata.get("impgseza", [])

    # ITC Reversal data
    itcrev    = data.get("docdata", {}).get("itcrev", [{}])
    itcrev0   = itcrev[0] if itcrev else {}
    b2b_rev   = itcrev0.get("b2b",  [])
    b2ba_rev  = itcrev0.get("b2ba", [])
    cdnr_rev  = itcrev0.get("cdnr", []) or itcrev0.get("dnr", [])
    cdnra_rev = itcrev0.get("cdnra",[]) or itcrev0.get("dnra",[])

    # Rejected data
    docrej   = data.get("docRejdata", {})
    b2b_rej  = docrej.get("b2b",   [])
    b2ba_rej = docrej.get("b2ba",  [])
    cdnr_rej = docrej.get("cdnr",  [])
    cdnra_rej= docrej.get("cdnra", [])
    eco_rej  = docrej.get("ecom",  []) or docrej.get("eco", [])
    ecoa_rej = docrej.get("ecoma", []) or docrej.get("ecoa",[])
    isd_rej  = docrej.get("isd",   [])
    isda_rej = docrej.get("isda",  [])

    wb = Workbook()
    if wb.active:
        wb.remove(wb.active)

    # Sheet 1: Read me
    _s_readme(wb, data, rtn_prd, lgnm=lgnm, trdnm=trdnm, gen_date=gen_date)

    # Sheets 2-5: ITC Summary
    _s_itc_summary(wb, "ITC Available", "ITC Available", itcsumm, "itcavl",
        "Credit which may be availed under FORM GSTR-3B",
        "ITC Available - Credit may be claimed in relevant headings in GSTR-3B",
        "ITC Reversal - Credit should be reversed in relevant headings in GSTR-3B",
        part_b_row=29)
    _s_itc_summary(wb, "ITC not available", "ITC Not Available", itcsumm, "itcunavl",
        "Credit which may not be availed under FORM GSTR-3B",
        "ITC Not Available", "ITC Reversal", part_b_row=29)
    _s_itc_summary(wb, "ITC Reversal", "ITC Reversal", itcsumm, "itcRev",
        "Credit which may not be availed under FORM GSTR-3B",
        "ITC Reversed - Others", "", part_b_row=99)
    _s_itc_summary(wb, "ITC Rejected", "ITC Rejected", itcsumm, "itcRejected",
        "Credit which is rejected on IMS Dashboard",
        "ITC Rejected - Others",
        "Rejected Records - Credit notes rejected on IMS Dashboard",
        part_b_row=19)

    # Document sheets
    _s_b2b(wb, b2b)
    _s_b2ba(wb, b2ba)
    _s_b2b_cdnr(wb, cdnr)
    _s_b2b_cdnra(wb, cdnra)
    _s_eco(wb, eco, rejected=False)
    _s_ecoa(wb, ecoa, rejected=False)
    _s_isd(wb, isd, rejected=False)
    _s_isda(wb, isda, rejected=False)
    _s_impg(wb, impg)
    _s_impga(wb, impga)
    _s_impgsez(wb, impgsez)
    _s_impgseza(wb, impgseza)
    _s_b2b_itc_rev(wb, b2b_rev)
    _s_b2ba_itc_rev(wb, b2ba_rev)
    _s_b2b_dnr(wb, cdnr_rev)
    _s_b2b_dnra(wb, cdnra_rev)
    _s_b2b_rej(wb, b2b_rej)
    _s_b2ba_rej(wb, b2ba_rej)
    _s_cdnr_rej(wb, cdnr_rej)
    _s_cdnra_rej(wb, cdnra_rej)
    _s_eco_rej(wb, eco_rej)
    _s_ecoa_rej(wb, ecoa_rej)
    _s_isd_rej(wb, isd_rej)
    _s_isda_rej(wb, isda_rej)

    wb.save(excel_path)
    b2b_count  = sum(len(s.get("inv", [])) for s in b2b)
    cdnr_count = sum(len(s.get("nt",  [])) for s in cdnr)
    log.info(f"Saved: {excel_path} | 29 sheets | B2B: {b2b_count} inv | CDN: {cdnr_count} notes")
    return excel_path