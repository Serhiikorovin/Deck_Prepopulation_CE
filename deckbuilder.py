# -*- coding: utf-8 -*-
"""QBR Deck Factory - Build 4: deck builder.

Given a data pack folder (CSVs, with workbook-sheet fallback) + a template PPTX following the
placeholder spec (templates\\placeholder_map.md), produce a finished customer deck:
  decks\\<Customer>_<QTRkey>_ERM.pptx

The builder reads CSVs first and falls back to the matching data-pack workbook
sheet when a CSV is missing; it never reads the DB, so decks can be rebuilt
without DB access. Slide masters/layouts are untouched: only placeholders are
filled. Missing slides/placeholders are logged and skipped, never a hard failure.
Missing/empty section data degrades to a light-gray italic "Section pending -
<reason>" note.

Every rendered table slide also gets a blank, editable comments text box on the
right ("Qualitative comments (KAM):") - KAMs type directly in PowerPoint.

Color coding: index columns (iYA, '... vs YA (ix)') are rendered red when the
index is below 100, green above 100, black at 100.

Library use:
    from deckbuilder import build_deck
    out = build_deck("data_packs\\Ahold CZ_JAS26", "templates\\Mock_ERM_Deck.pptx", "decks")

CLI:
    python deckbuilder.py --datapack "data_packs\\Ahold CZ_JAS26" --template "templates\\Mock_ERM_Deck.pptx"
    python deckbuilder.py --check-template --template "templates\\Standard_ERM_Deck.pptx"
    python deckbuilder.py --make-mock-template
"""
import argparse
import math
import re
import sys
from datetime import date, datetime
from pathlib import Path

import pandas as pd
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

sys.stdout.reconfigure(encoding="utf-8", errors="replace")

FACTORY_DIR = Path(__file__).resolve().parent        # QBR_DeckFactory\

# ---------------------------------------------------------------- placeholder spec

TEXT_PLACEHOLDERS = ["CUSTOMER", "QUARTER_LABEL", "FY", "RUN_DATE",
                     "QUARTER_MONTHS", "PERIOD_DESC"]

# token -> (csv filename, footnote section key in the manifest)
TABLE_SPECS = {
    "01_SUFFICIENCY_OUTLOOK": ("01_SuffOutlook.csv",       "01_SuffOutlook"),
    "02_BALANCE":             ("02_Balance.csv",           "02_Balance"),
    "02_BALANCE_BY_QUARTER":  ("02_BalanceByQuarter.csv",  "02_BalanceByQuarter"),
    "03_OUTLOOK_HISTORY":     ("03_OutlookHistory.csv",    "03_OutlookHistory"),
    "03_OUTLOOK_HISTORY_STRETCH": ("03_OutlookHistory.csv", "03_OutlookHistory"),
}
OMITTED_TABLE_TOKENS = {"02_BALANCE_BY_QUARTER", "04_BASE_PLAN"}

# ---------------------------------------------------------------- styling (data pack visual language)

C_HDR = RGBColor(0x1F, 0x4E, 0x78)   # header fill
C_TOT = RGBColor(0xD9, 0xE1, 0xF2)   # total/All row fill
C_WHT = RGBColor(0xFF, 0xFF, 0xFF)
C_BLK = RGBColor(0x00, 0x00, 0x00)
C_GRAY = RGBColor(0x80, 0x80, 0x80)
C_RED = RGBColor(0xC0, 0x00, 0x00)   # index < 100
C_GREEN = RGBColor(0x00, 0x80, 0x00)  # index > 100
C_CMT_LINE = RGBColor(0xBF, 0xBF, 0xBF)   # comments box border
C_BORDER = "BFBFBF"                        # table cell border (hex for srgbClr)
FONT_NAME = "Trebuchet MS"
FONT_SIZES = [12, 11, 10, 9.5, 9, 8.5, 8]   # auto-shrink ladder (pt)
OUTLOOK_FONT_SIZES = [14, 13, 12, 11, 10, 9.5, 9, 8.5, 8]
HIDDEN_FONT_SIZES = [16, 15, 14, 13, 12, 11]   # hidden by-quarter slide: few rows, large type
NUMERIC_FONT_BOOST = 2.5
FOOTNOTE_RESERVE = Inches(0.4)              # kept free above the slide bottom
COMMENT_LABEL = "Qualitative comments (KAM):"
COMMENT_FONT_PT = 11                          # label + typing size in comments boxes
COMMENT_WIDTH = Inches(3.0)                 # comments box, right of each table
OUTLOOK_COMMENT_WIDTH = Inches(2.2)
OUTLOOK_HISTORY_COMMENT_WIDTH = Inches(1.7)
OUTLOOK_NOTE_CLEARANCE = Inches(0.3)
HIDDEN_TABLE_WIDTH = Inches(7.0)
HIDDEN_COMMENT_WIDTH = Inches(4.6)
HIDDEN_LAYOUT_GAP = Inches(0.35)
COMMENT_GAP = Inches(0.15)
BUILDER_ROW_SCALE_CAP = 2.0                 # LPNP / data availability: few rows, don't over-stretch

PT_PER_EMU = 1.0 / 12700.0


def _emu_to_pt(v):
    return v * PT_PER_EMU


# ---------------------------------------------------------------- manifest

SECTION_KEYS = list(dict.fromkeys(TABLE_SPECS[k][1] for k in TABLE_SPECS))
_META_KEYS = {"Customer", "Fiscal year", "Quarter", "QTRkey", "Run timestamp",
              "Planning period (3b)", "Currency", "Unit", "cNOS unit", "Volume unit"}


def read_manifest(pack_dir: Path) -> dict:
    """Parse the 00_Manifest sheet of the data pack Excel in pack_dir.

    Returns {"meta": {...}, "sections": {name: {"source","snapshot","rows","warnings"}}}.
    Falls back to folder-name inference when the Excel is missing.
    """
    meta, sections = {}, {}
    xlsx = next(iter(sorted(pack_dir.glob("QBR_DataPack_*.xlsx"))), None)
    if xlsx is not None:
        import openpyxl
        wb = openpyxl.load_workbook(xlsx, read_only=True)
        if "00_Manifest" in wb.sheetnames:
            current = None
            for a, b in wb["00_Manifest"].iter_rows(min_row=3, max_col=2, values_only=True):
                if a in _META_KEYS:
                    meta[a] = b
                    current = None
                elif a in SECTION_KEYS:
                    current = a
                    sections[current] = {}
                elif current and a == "Source table / file":
                    sections[current]["source"] = b
                elif current and a == "Snapshot / refresh":
                    sections[current]["snapshot"] = b
                elif current and a == "Rows":
                    sections[current]["rows"] = b
                elif current and a == "Warnings":
                    sections[current]["warnings"] = b
        wb.close()

    # fallbacks from the folder name <Customer>_<QTRkey>
    if "_" in pack_dir.name:
        cust, qtr_key = pack_dir.name.rsplit("_", 1)
    else:
        cust, qtr_key = pack_dir.name, ""
    meta.setdefault("Customer", cust)
    meta.setdefault("QTRkey", qtr_key)
    return {"meta": meta, "sections": sections}


def read_pack_table(pack_dir: Path, csv_name: str, sheet_name: str):
    """Read a section CSV, falling back to its formatted data-pack workbook sheet."""
    csv_path = pack_dir / csv_name
    if csv_path.is_file():
        return pd.read_csv(csv_path, encoding="utf-8-sig", keep_default_na=False)

    workbook_path = next(iter(sorted(pack_dir.glob("QBR_DataPack_*.xlsx"))), None)
    if workbook_path is None:
        return None
    try:
        with pd.ExcelFile(workbook_path) as workbook:
            if sheet_name not in workbook.sheet_names:
                return None
            return pd.read_excel(workbook, sheet_name=sheet_name, skiprows=3,
                                 keep_default_na=False)
    except (OSError, ValueError, ImportError):
        return None


def has_datapack_files(pack_dir: Path) -> bool:
    """Whether a data-pack folder contains any usable exported data files."""
    return (any(pack_dir.glob("*.csv"))
            or any(pack_dir.glob("QBR_DataPack_*.xlsx")))


def qtr_label(qtr_key: str) -> str:
    """'JAS26' -> 'JAS 26'."""
    m = re.match(r"^([A-Za-z]+)\s*(\d+)$", qtr_key or "")
    return f"{m.group(1).upper()} {m.group(2)}" if m else (qtr_key or "")


def run_date_str(meta) -> str:
    ts = meta.get("Run timestamp")
    if ts:
        try:
            return f"{datetime.strptime(str(ts)[:19], '%Y-%m-%d %H:%M:%S'):%d-%b-%Y}"
        except ValueError:
            return str(ts)
    return f"{date.today():%d-%b-%Y}"


# ---------------------------------------------------------------- period descriptions

_Q_MONTHS = {"Q1": ((7, 8, 9), True), "Q2": ((10, 11, 12), True),
             "Q3": ((1, 2, 3), False), "Q4": ((4, 5, 6), False)}  # Jul-Jun FY
_MONTH_ABBR = ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
               "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]


def _fy_years(fy: str):
    """'FY26/27' -> (2026, 2027); (None, None) when unparseable."""
    m = re.match(r"^FY(\d{2})/(\d{2})$", str(fy or "").strip())
    return (2000 + int(m.group(1)), 2000 + int(m.group(2))) if m else (None, None)


def quarter_months_desc(fy: str, quarter_meta: str) -> str:
    """('FY26/27', 'Q1 (JAS 26)') -> 'Jul-Sep 2026' ('' when unparseable)."""
    m = re.search(r"Q([1-4])", str(quarter_meta or "").upper())
    y1, y2 = _fy_years(fy)
    if not m or y1 is None:
        return ""
    months, first_year = _Q_MONTHS[f"Q{m.group(1)}"]
    year = y1 if first_year else y2
    return f"{_MONTH_ABBR[months[0] - 1]}-{_MONTH_ABBR[months[-1] - 1]} {year}"


def period_desc(fy: str, period: str) -> str:
    """Planning period label only: 'H1' or 'H1+H2' (no calendar months)."""
    p = str(period or "H1").strip().upper().replace(" ", "")
    if p == "H1":
        return "H1"
    if p in ("H1+H2", "FY"):
        return "H1+H2"
    return str(period or "")


# Sign convention of gold.erm_fact_and_forecast.balance, verified against the DB:
# balance = tfi - (sd_front_lc + sd_back_lc - giv_lc * kbd_fund_pct), i.e. planned
# SD funds minus SD spend -> positive = underspent, negative = overspent.
# (Shown inline in the Balance column header - see relabel_headers.)


# ---------------------------------------------------------------- number formatting

_MONEY_RE = re.compile(r"\b(?:MM?|K) (?:LC|USD|EUR)\b")   # 'cNOS MM LC', '(M USD)'; K = legacy packs
_QUARTER_CNOS_RE = re.compile(r"^(?:JAS|OND|JFM|AMJ)\s+\d{2}$")
_PERIOD_GIV_RE = re.compile(r"^(?:H1|H2|FY) GIV$")
_TEXT_COLS = ("Row", "Category", "Metric", "QTR", "Quarter")
_TOTAL_ROWS = ("all", "fabric care", "home care")   # bold-ready subtotal/total rows

# Self-explanatory column headers (no footnote needed): exact CSV header ->
# display header. Applied by the table models at render time; the CSVs and the
# data pack Excel keep the original short headers.
HEADER_LABELS = {
    "SD %": "SD % of GIV",
    "SD % vs YA (ix)": "SD rate vs YA (ix, 100 = flat)",
    "NOS vs YA (ix)": "NOS vs YA (ix, 100 = flat)",
    "GIV iYA": "GIV iYA (100 = flat)",
    "NOS iYA": "NOS iYA (100 = flat)",
    "cNOS iYA": "cNOS iYA (100 = flat)",
    "Volume MMSU": "Volume (MMSU)",
}


def relabel_headers(headers, sec_key, mu):
    """-> display headers with units, sign conventions and index meaning inline."""
    out = []
    for h in headers:
        if sec_key == "03_OutlookHistory":
            label = re.sub(r"\s+(?:MM|M|K) (?:LC|USD|EUR)$", "", h)
            label = re.sub(r"\s+(?:MMSU|MSU)$", "", label)
            label = re.sub(r"\s+(?:LC|USD|EUR)/SU$", "", label)
            label = re.sub(r"\b(?:cNOS|Volume|uNOS)\b", "", label)
            out.append(re.sub(r"\s+", " ", label).strip())
        elif sec_key == "01_SuffOutlook":
            out.append(h.replace("vs YA", "iYA").replace(" (ix)", ""))
        elif sec_key == "02_Balance" and re.search(
                r"\s+\((?:MM|M|K) (?:LC|USD|EUR)\)$", h):
            out.append(re.sub(r"\s+\((?:MM|M|K) (?:LC|USD|EUR)\)$", "", h))
        elif sec_key in ("02_Balance", "02_BalanceByQuarter") and h == "SD %":
            out.append("Balance % of GIV")      # balance tables: SD % = Balance / GIV
        else:
            out.append(HEADER_LABELS.get(h, h))
    return out


def is_ix_col(col: str) -> bool:
    """Index column (x100, 100 = flat) - color coded red/green vs 100."""
    return "iYA" in col or "(ix)" in col


def is_pct_col(col: str) -> bool:
    return "%" in col and not is_ix_col(col)


def is_money_col(col: str) -> bool:
    return (bool(_MONEY_RE.search(col)) or bool(_QUARTER_CNOS_RE.fullmatch(col.strip()))
            or bool(_PERIOD_GIV_RE.fullmatch(col.strip()))
            or "MSU" in col or "/SU" in col)


def is_num_col(col: str) -> bool:
    return (is_money_col(col) or is_ix_col(col) or is_pct_col(col)
            or any(t in col for t in ("GIV", "NIV", "NOS", "SU", "Value", "Balance"))) \
        and not col.strip().startswith(_TEXT_COLS)


def display_value(col: str, val, integer_values=False):
    """-> (text, right_aligned). NaN/empty -> ('', False)."""
    if val is None or (isinstance(val, float) and math.isnan(val)):
        return "", False
    if isinstance(val, str):
        if not val.strip():
            return "", False
        if not _looks_numeric(val):
            return val, False
    try:
        f = float(val)
    except (TypeError, ValueError):
        return str(val), False
    if f == 0:
        f = 0.0                    # normalize -0.0 so it displays as '0.0'
    if integer_values:
        return f"{f:,.0f}", True
    if is_pct_col(col):
        return f"{f:.1%}", True
    if "balance" in col.lower():
        return f"{f:,.2f}", True
    if is_money_col(col):
        return f"{f:,.1f}", True
    if is_ix_col(col):
        return f"{f:,.0f}", True
    if is_num_col(col):
        return f"{f:,.0f}", True
    return str(val), False


def index_color(col: str, val, sec_key=""):
    """Font color for index columns: red < 100, green > 100, black at 100.
    Comparison is on the displayed (integer-rounded) value so a cell showing
    '100' is always black. None -> default color."""
    is_balance_pct = (sec_key == "02_Balance"
                      and col.lower().endswith("balance % of giv"))
    if not is_ix_col(col) and not is_balance_pct:
        return None
    try:
        f = float(val)
    except (TypeError, ValueError):
        return None
    if math.isnan(f):
        return None
    if is_balance_pct:
        return C_RED if f < 0 else C_GREEN if f > 0 else None
    if round(f) == 100:
        return None
    return C_RED if f < 100 else C_GREEN


def _looks_numeric(s: str) -> bool:
    try:
        float(s)
        return True
    except ValueError:
        return False


# ---------------------------------------------------------------- section table models

def model_generic(df: pd.DataFrame, sec_key: str = "", integer_values=False):
    """Sections 2+3: render CSV as-is; 'All' / consolidated rows are totals.

    Returns (headers, rows, aligns, totals, colors); colors[r][c] is an
    RGBColor override or None."""
    headers = list(df.columns)
    disp_headers = relabel_headers(headers, sec_key, _money_unit(headers))
    rows, totals, colors = [], [], []
    for _, r in df.iterrows():
        disp, crow = [], []
        for c in headers:
            txt, _right = display_value(c, r[c], integer_values)
            disp.append(txt)
            crow.append(index_color(c, r[c], sec_key))
        rows.append(disp)
        colors.append(crow)
        totals.append(str(r.iloc[0]).strip().lower() in _TOTAL_ROWS)
    aligns = ["l" if h.strip().startswith(_TEXT_COLS) else "r" for h in headers]
    return disp_headers, rows, aligns, totals, colors


def model_suff_outlook(df: pd.DataFrame, sec_key: str = ""):
    """Section 1: drop the styling column 'Type', relabel 'Row'; monthly total
    rows and the Quarter Total row are styled as totals."""
    types = [str(t).strip().lower() for t in df.get("Type", "")]
    totals = [t in ("quarter total", "month total", "quarter", "period total")
              for t in types]
    df = df.drop(columns=["Type"], errors="ignore").rename(columns={"Row": "Category / Month"})
    headers = list(df.columns)
    disp_headers = relabel_headers(headers, sec_key, _money_unit(headers))
    rows, colors = [], []
    for _, r in df.iterrows():
        rows.append([display_value(c, r[c])[0] for c in headers])
        colors.append([index_color(c, r[c]) for c in headers])
    aligns = ["l"] + ["r"] * (len(headers) - 1)
    return disp_headers, rows, aligns, totals, colors


def _money_unit(headers) -> str:
    """'MM LC' / 'M USD' from the first money header ('' when none)."""
    for h in headers:
        m = _MONEY_RE.search(h)
        if m:
            return m.group(0)
    return ""


# ---------------------------------------------------------------- pptx helpers

def iter_text_frames(shapes):
    for sh in shapes:
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from iter_text_frames(sh.shapes)
        elif sh.has_text_frame:
            yield sh.text_frame


def replace_text_placeholders(tf, mapping: dict):
    """Replace {{TOKENS}} across runs, keeping the first run's formatting."""
    for para in tf.paragraphs:
        runs = para.runs
        if not runs:
            continue
        full = "".join(r.text for r in runs)
        new = full
        for k, v in mapping.items():
            new = new.replace("{{" + k + "}}", v)
        if new != full:
            runs[0].text = new
            for r in runs[1:]:
                r.text = ""


def find_table_placeholders(slide):
    """-> {token: shape} for text boxes whose entire text is {{TABLE:token}}."""
    out = {}
    for sh in slide.shapes:
        shapes = sh.shapes if sh.shape_type == MSO_SHAPE_TYPE.GROUP else [sh]
        for s in shapes:
            if not s.has_text_frame:
                continue
            m = re.fullmatch(r"\s*\{\{TABLE:([A-Za-z0-9_]+)\}\}\s*", s.text_frame.text)
            if m:
                out[m.group(1)] = s
    return out


def delete_shape(shape):
    el = shape._element
    el.getparent().remove(el)


def remove_empty_content_placeholders(slide):
    """Delete empty non-title placeholders (e.g. the layout's 'Content
    Placeholder' sitting under a table) - they only show a 'Click to add
    text' prompt in edit mode."""
    for sh in list(slide.shapes):
        if sh.is_placeholder and sh.placeholder_format.idx != 0 \
                and sh.has_text_frame and not sh.text_frame.text.strip():
            delete_shape(sh)


def _set_cell_border(cell, color=C_BORDER, width=Pt(0.5)):
    """Thin light borders on all four sides (python-pptx has no border API)."""
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ("lnB", "lnT", "lnR", "lnL"):           # insert reversed -> lnL..lnB first
        for e in tcPr.findall(qn("a:" + tag)):
            tcPr.remove(e)
        ln = tcPr.makeelement(qn("a:" + tag), {"w": str(int(width)), "cap": "flat"})
        fill = ln.makeelement(qn("a:solidFill"), {})
        clr = ln.makeelement(qn("a:srgbClr"), {"val": color})
        fill.append(clr)
        ln.append(fill)
        tcPr.insert(0, ln)


def _fill_cell(cell, text, size, bold, font_color, fill_color, align, no_wrap=False,
               compact=False):
    cell.fill.solid()
    cell.fill.fore_color.rgb = fill_color
    cell.margin_left = cell.margin_right = Pt(1.5 if compact else 3)
    cell.margin_top = cell.margin_bottom = Pt(1)
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf = cell.text_frame
    tf.word_wrap = not no_wrap
    para = tf.paragraphs[0]
    para.alignment = {"r": PP_ALIGN.RIGHT, "c": PP_ALIGN.CENTER}.get(
        align, PP_ALIGN.LEFT)
    run = para.add_run()
    run.text = text
    f = run.font
    f.size = Pt(size)
    f.bold = bold
    f.name = FONT_NAME
    f.color.rgb = font_color
    _set_cell_border(cell)


def render_table(slide, left, top, width, max_bottom, headers, rows, aligns, totals,
                 colors=None, row_scale_cap=None, font_sizes=None, sec_key="",
                 left_align_first=True):
    """Insert a styled table; auto-shrink font 10->7pt until it fits width/height.

    colors: optional rows x cols matrix of RGBColor font overrides (or None).
    Returns the bottom edge (EMU) of the inserted table.
    """
    avail_w_pt = _emu_to_pt(width)
    avail_h_pt = _emu_to_pt(max_bottom - top)

    def est(text, size, bold):
        # Trebuchet MS average glyph width ~0.54em (digits/caps slightly wider when bold)
        padding = 6 if sec_key == "03_OutlookHistory" else 8
        return len(text) * size * (0.60 if bold else 0.54) + padding

    font_sizes = font_sizes or FONT_SIZES
    size = font_sizes[-1]
    header_size = 7 if sec_key == "03_OutlookHistory" else size
    col_w = None
    for size in font_sizes:
        needed = []
        for c, h in enumerate(headers):
            w = est(h, header_size, True)
            for row_index, row in enumerate(rows):
                cell_size = (size + NUMERIC_FONT_BOOST
                             if aligns[c] == "r" and sec_key != "03_OutlookHistory"
                             else size)
                w = max(w, est(row[c], cell_size,
                               sec_key == "03_OutlookHistory" and totals[row_index]))
            needed.append(w)
        hdr_h = header_size * 2.1
        row_h = (size + NUMERIC_FONT_BOOST) * 1.75
        total_h = hdr_h + row_h * len(rows)
        if sec_key == "01_SuffOutlook" and len(needed) > 1:
            metric_width = (avail_w_pt - needed[0]) / (len(needed) - 1)
            width_fits = metric_width >= max(needed[1:])
        elif sec_key == "03_OutlookHistory":
            width_fits = sum(needed) <= avail_w_pt
        else:
            width_fits = sum(needed) <= avail_w_pt
        if width_fits and total_h <= avail_h_pt:
            break
    total_need = sum(needed) or 1.0
    col_scale = avail_w_pt / total_need
    if sec_key == "01_SuffOutlook" and len(needed) > 1:
        first_col_pt = needed[0]
        other_col_pt = (avail_w_pt - first_col_pt) / (len(needed) - 1)
        scaled_w_pt = [first_col_pt] + [other_col_pt] * (len(needed) - 1)
    elif sec_key == "03_OutlookHistory":
        scaled_w_pt = [n * col_scale for n in needed]
    elif sec_key in {"02_Balance", "03_OutlookHistory"} and len(needed) > 1:
        first_col_pt = needed[0] * col_scale
        other_col_pt = (avail_w_pt - first_col_pt) / (len(needed) - 1)
        scaled_w_pt = [first_col_pt] + [other_col_pt] * (len(needed) - 1)
    else:
        scaled_w_pt = [n * col_scale for n in needed]
    col_w = [Emu(int(w / PT_PER_EMU)) for w in scaled_w_pt]

    total_h_pt = hdr_h + row_h * len(rows)
    row_scale = avail_h_pt / total_h_pt if total_h_pt else 1.0
    if row_scale_cap is not None:
        row_scale = min(row_scale, row_scale_cap)
    hdr_h = Emu(int((hdr_h * row_scale) / PT_PER_EMU))
    row_h = Emu(int((row_h * row_scale) / PT_PER_EMU))
    height = hdr_h + row_h * len(rows)

    gf = slide.shapes.add_table(len(rows) + 1, len(headers), left, top, width, height)
    table = gf.table
    table.first_row = False
    table.horz_banding = False
    for c, w in enumerate(col_w):
        table.columns[c].width = w
    table.rows[0].height = hdr_h
    for r in range(len(rows)):
        table.rows[r + 1].height = row_h

    for c, h in enumerate(headers):
        _fill_cell(table.cell(0, c), h, header_size, True, C_WHT, C_HDR,
                   "l" if c == 0 and left_align_first else "c",
                   no_wrap=sec_key == "01_SuffOutlook")
    for r, row in enumerate(rows):
        is_tot = totals[r]
        for c, txt in enumerate(row):
            override = colors[r][c] if colors else None
            cell_size = (size + NUMERIC_FONT_BOOST
                         if aligns[c] == "r" and sec_key != "03_OutlookHistory"
                         else size)
            _fill_cell(table.cell(r + 1, c), txt, cell_size, is_tot,
                       override if override is not None else C_BLK,
                       C_TOT if is_tot else C_WHT,
                       "l" if c == 0 and left_align_first else "c",
                       no_wrap=sec_key in {"01_SuffOutlook", "03_OutlookHistory"},
                       compact=sec_key == "03_OutlookHistory")
    return top + height, gf


def add_pending_note(slide, left, top, width, reason):
    box = slide.shapes.add_textbox(left, top, width, Inches(0.4))
    tf = box.text_frame
    tf.word_wrap = True
    run = tf.paragraphs[0].add_run()
    run.text = f"Section pending \u2014 {reason}"
    run.font.size = Pt(11)
    run.font.italic = True
    run.font.name = FONT_NAME
    run.font.color.rgb = C_GRAY


def add_comment_box(slide, left, top, height, width=COMMENT_WIDTH):
    """Blank editable comments box to the right of a table - KAMs type directly
    in PowerPoint."""
    box = slide.shapes.add_textbox(left, top, width, height)
    box.fill.background()                    # transparent fill
    box.line.fill.background()
    box.line.width = Pt(0.75)
    tf = box.text_frame
    tf.word_wrap = True
    run = tf.paragraphs[0].add_run()
    run.text = COMMENT_LABEL
    run.font.size = Pt(COMMENT_FONT_PT)
    run.font.bold = True
    run.font.name = FONT_NAME
    run.font.color.rgb = C_GRAY
    for _ in range(6):                      # empty lines, ready to type into
        p = tf.add_paragraph()
        p.font.size = Pt(COMMENT_FONT_PT)   # endParaRPr: governs typed text
        p.font.name = FONT_NAME
    return box


def add_unit_currency_note(slide, unit, currency, slide_h):
    unit_label = "millions" if unit == "MM" else "thousands"
    currency_label = {"LC": "local currency", "USD": "US dollars", "EUR": "euros"}.get(
        currency, currency)
    box = slide.shapes.add_textbox(Inches(0.28), slide_h - Inches(0.32),
                                   Inches(4.8), Inches(0.24))
    box.text_frame.word_wrap = False
    run = box.text_frame.paragraphs[0].add_run()
    run.text = f"Values in {unit} ({unit_label}), {currency} ({currency_label})."
    run.font.size = Pt(8)
    run.font.name = FONT_NAME
    run.font.color.rgb = C_GRAY
    return box


def add_balance_note(slide, unit, currency, slide_h):
    unit_label = "millions" if unit == "MM" else "thousands"
    currency_label = {"LC": "local currency", "USD": "US dollars", "EUR": "euros"}.get(
        currency, currency)
    box = slide.shapes.add_textbox(Inches(0.28), slide_h - Inches(0.36),
                                   Inches(7.6), Inches(0.28))
    box.text_frame.word_wrap = False
    run = box.text_frame.paragraphs[0].add_run()
    run.text = (f"Values in {unit} ({unit_label}), {currency} ({currency_label}). "
                "Balance: positive = underspent; negative = overspent.")
    run.font.size = Pt(8)
    run.font.name = FONT_NAME
    run.font.color.rgb = C_GRAY
    return box


# ---------------------------------------------------------------- slide titles

def set_slide_title(slide, text, slide_w):
    """Set the slide title in place, keeping any leading section number from the
    template title ('3. SUFFICIENCY & KEY DRIVERS' -> '3. <text>'). Adds a title
    text box when the slide has no title placeholder."""
    title = slide.shapes.title
    if title is not None and title.has_text_frame:
        tf = title.text_frame
        m = re.match(r"^\s*(\d+\w*\.\s*)", tf.text)
        new = (m.group(1) if m else "") + text
        para = tf.paragraphs[0]
        if para.runs:
            para.runs[0].text = new
            for r in para.runs[1:]:
                r.text = ""
        else:
            para.text = new
        for p in tf.paragraphs[1:]:         # clear any extra title lines
            for r in p.runs:
                r.text = ""
        return
    box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3),
                                   Emu(int(slide_w - Inches(1.0))), Inches(0.6))
    run = box.text_frame.paragraphs[0].add_run()
    run.text = text
    run.font.size = Pt(22)
    run.font.bold = True
    run.font.name = FONT_NAME
    run.font.color.rgb = C_HDR


# ---------------------------------------------------------------- builder-added slides

SECTION_TITLES = {                          # manifest section key -> display label
    "01_SuffOutlook": "Sufficiency outlook",
    "02_Balance": "Sufficiency balance (3b)",
    "02_BalanceByQuarter": "Balance by quarter (hidden)",
    "03_OutlookHistory": "cNOS outlook - quarterly history",
}

LPNP_CYAN = RGBColor(0x00, 0xA6, 0xE7)
LPNP_ROWS = [
        (
                "1. JBPs, Commercial Agreements, Promotions and Merchandizing plans",
                [[("ACTION:", True, C_BLK),
                    (" confirm if in line with RBU price and promo guidelines: ", False, C_BLK),
                    ("Yes / No", True, LPNP_CYAN)]],
                "",
        ),
        (
                "2. LPNP checks (NOS/it ≥ LPNP)",
                [[("ACTION:", True, C_BLK),
                    (" confirm all promos checked vs LPNP floor before externalization? ",
                     False, C_BLK),
                    ("Yes / No", True, LPNP_CYAN)]],
                "",
        ),
        (
                "3. Exceptions granted (Category B3 / B4 leader)",
                [[("ACTION:", True, C_BLK),
                    (" mark # of SKUs which are under LPNP", False, C_BLK)],
                 [("- according to Commercial Model / Own model: ", False, C_BLK),
                    ("XXX", True, LPNP_CYAN), (" (mark as number)", False, LPNP_CYAN)],
                 [("- Which you received approved exception from the Category B3 / 4 leader: ", False, C_BLK),
                    ("XXX", True, LPNP_CYAN), (" (mark as number)", False, LPNP_CYAN)]],
                "",
        ),
        (
                "4. Check method",
                [[("ACTION:", True, C_BLK),
                    (" confirm what tool was used to conduct the LPNP check: ", False, C_BLK),
                    ("Commercial Model / Own model", True, LPNP_CYAN)]],
                "",
        ),
        (
                "5. Evidence",
                [[("ACTION:", True, C_BLK),
                    (" Embed the commercial model / own model below (audit proof that the "
                     "checks were done)", False, C_BLK)]],
                "Embed Excel Model Here\n(job-aid below)",
        ),
]


def _blank_layout(prs):
    """Emptiest slide layout (prefer one named 'Blank')."""
    layouts = list(prs.slide_layouts)
    for lay in layouts:
        if "blank" in lay.name.lower():
            return lay
    return min(layouts, key=lambda l: len(l.placeholders))


def _add_slide(prs, title, layout=None):
    """Append a builder slide. With `layout` (the template's table-slide layout)
    the slide inherits the template look: title placeholder, background, logo.
    Without it, fall back to a blank slide with a styled title text box."""
    if layout is not None:
        slide = prs.slides.add_slide(layout)
        for sh in list(slide.shapes):
            if sh.is_placeholder and sh.placeholder_format.idx != 0:
                delete_shape(sh)
        if slide.shapes.title is not None:
            slide.shapes.title.text_frame.text = title
            return slide
    else:
        slide = prs.slides.add_slide(_blank_layout(prs))
    for sh in list(slide.shapes):
        if sh.is_placeholder:
            delete_shape(sh)
    slide.background.fill.solid()                    # explicit white background
    slide.background.fill.fore_color.rgb = C_WHT
    box = slide.shapes.add_textbox(Inches(0.5), Inches(0.35),
                                   Emu(int(prs.slide_width - Inches(1.0))), Inches(0.6))
    run = box.text_frame.paragraphs[0].add_run()
    run.text = title
    run.font.size = Pt(22)
    run.font.bold = True
    run.font.name = FONT_NAME
    run.font.color.rgb = C_HDR
    return slide


def move_slide_before(prs, from_idx, to_idx):
    """Move slide at from_idx to sit just before position to_idx."""
    sldIdLst = prs.slides._sldIdLst
    ids = list(sldIdLst)
    el = ids[from_idx]
    sldIdLst.remove(el)
    sldIdLst.insert(list(sldIdLst).index(ids[to_idx]), el)


def delete_slide(prs, slide):
    """Remove a slide from the presentation by its python-pptx slide object."""
    slide_id = next(item for item in prs.slides._sldIdLst
                    if int(item.get("id")) == slide.slide_id)
    prs.part.drop_rel(slide_id.rId)
    prs.slides._sldIdLst.remove(slide_id)


def move_slide_after(prs, slide, anchor):
    """Move `slide` to immediately after `anchor` in the presentation order."""
    sldIdLst = prs.slides._sldIdLst
    slide_id = next(item for item in sldIdLst
                    if int(item.get("id")) == slide.slide_id)
    anchor_id = next(item for item in sldIdLst
                     if int(item.get("id")) == anchor.slide_id)
    sldIdLst.remove(slide_id)
    sldIdLst.insert(list(sldIdLst).index(anchor_id) + 1, slide_id)


def apply_slide_order(prs, visible_slides):
    """Move selected slides to the front and hide all remaining slides."""
    original_slides = list(prs.slides)
    original_ids = {slide.slide_id for slide in original_slides}
    visible_slides = [slide for slide in visible_slides
                      if slide.slide_id in original_ids]
    visible_ids = {slide.slide_id for slide in visible_slides}
    hidden_slides = [slide for slide in original_slides
                     if slide.slide_id not in visible_ids]
    for slide in visible_slides:
        slide._element.attrib.pop("show", None)
    for slide in hidden_slides:
        slide._element.set("show", "0")

    slide_ids = {int(item.get("id")): item for item in prs.slides._sldIdLst}
    ordered_ids = [slide_ids[slide.slide_id] for slide in visible_slides + hidden_slides]
    sld_id_list = prs.slides._sldIdLst
    for item in list(sld_id_list):
        sld_id_list.remove(item)
    for item in ordered_ids:
        sld_id_list.append(item)


def add_appendix_slide(prs, hot_topics_slide):
    """Add a hidden, blue APPENDIX divider immediately after Hot Topics."""
    slide = _add_slide(prs, "APPENDIX")
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = C_HDR
    title_box = slide.shapes[-1]
    title_box.left = Inches(0.5)
    title_box.top = Emu(int((prs.slide_height - Inches(1.0)) / 2))
    title_box.width = Emu(int(prs.slide_width - Inches(1.0)))
    title_box.height = Inches(1.0)
    title_box.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    paragraph = title_box.text_frame.paragraphs[0]
    paragraph.alignment = PP_ALIGN.CENTER
    run = paragraph.runs[0]
    run.font.size = Pt(32)
    run.font.bold = True
    run.font.color.rgb = C_WHT
    slide._element.set("show", "0")
    move_slide_after(prs, slide, hot_topics_slide)
    return slide


def find_hot_topics_slide(prs):
    """Index of the 'HOT TOPICS' slide (None when not found)."""
    for i, slide in enumerate(prs.slides):
        title = slide.shapes.title
        if title is not None and title.has_text_frame \
                and "HOT TOPICS" in title.text_frame.text.upper():
            return i
    return None


def slide_title_text(slide):
    """Return the slide title, falling back to its first non-empty text shape."""
    title = slide.shapes.title
    if title is not None and title.has_text_frame and title.text_frame.text.strip():
        return title.text_frame.text.strip()
    return next((shape.text_frame.text.strip() for shape in slide.shapes
                 if shape.has_text_frame and shape.text_frame.text.strip()), "")




def _table_box(prs, box):
    """(left, top, width) of the template's table placeholders, else defaults."""
    return box or (Inches(0.5), Inches(1.2), Emu(int(prs.slide_width - Inches(1.0))))


def add_data_availability_slide(prs, qlabel, availability, layout=None, box=None):
    """'Data availability' slide: one row per section - OK / notes / pending -
    so missing or partial customer data is called out explicitly in the deck."""
    slide = _add_slide(prs, f"DATA AVAILABILITY - {qlabel}", layout)
    left, top, width = _table_box(prs, box)
    headers = ["Section", "Status", "Details"]
    rows = [[label, status, detail] for label, status, detail in availability]
    render_table(slide, left, top, width, prs.slide_height - FOOTNOTE_RESERVE,
                 headers, rows, ["l", "l", "l"], [False] * len(rows),
                 row_scale_cap=BUILDER_ROW_SCALE_CAP)


def add_lpnp_slide(prs, qlabel, layout=None, box=None):
    """Add the editable stewardship LPNP confirmation table and evidence job aid."""
    slide = _add_slide(prs, "4c. Stewardship: LPNP Confirmation", layout)
    left, top, width = _table_box(prs, box)
    headers = ["Control point", "Confirmation / evidence", "KAM / TL Inputs"]
    row_heights = [Inches(0.30), Inches(0.68), Inches(0.68), Inches(1.02),
                   Inches(0.62), Inches(0.74)]
    table_height = sum(row_heights)
    table_shape = slide.shapes.add_table(
        len(LPNP_ROWS) + 1, len(headers), left, top, width, table_height)
    table = table_shape.table
    column_widths = [Inches(1.8), Emu(int(width - Inches(4.65))), Inches(2.85)]
    for column, column_width in enumerate(column_widths):
        table.columns[column].width = column_width
    for row, row_height in enumerate(row_heights):
        table.rows[row].height = row_height

    def style_cell(cell, fill, text_color, font_size, bold=False):
        cell.fill.solid()
        cell.fill.fore_color.rgb = fill
        cell.margin_left = cell.margin_right = Pt(5)
        cell.margin_top = cell.margin_bottom = Pt(2)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.text_frame.clear()
        _set_cell_border(cell)
        paragraph = cell.text_frame.paragraphs[0]
        paragraph.alignment = PP_ALIGN.LEFT
        run = paragraph.add_run()
        run.font.name = FONT_NAME
        run.font.size = Pt(font_size)
        run.font.bold = bold
        run.font.color.rgb = text_color
        return paragraph

    for column, heading in enumerate(headers):
        cell = table.cell(0, column)
        paragraph = style_cell(cell, C_HDR, C_WHT, 10, True)
        paragraph.alignment = PP_ALIGN.CENTER
        paragraph.runs[0].text = heading

    for row_index, (control, confirmation, kam_input) in enumerate(LPNP_ROWS, 1):
        control_cell = table.cell(row_index, 0)
        style_cell(control_cell, C_WHT, C_BLK, 11)
        control_cell.text_frame.paragraphs[0].runs[0].text = control

        confirmation_cell = table.cell(row_index, 1)
        style_cell(confirmation_cell, C_WHT, C_BLK, 11)
        for paragraph_index, segments in enumerate(confirmation):
            paragraph = (confirmation_cell.text_frame.paragraphs[0]
                         if paragraph_index == 0
                         else confirmation_cell.text_frame.add_paragraph())
            paragraph.space_after = Pt(2)
            for text, bold, color in segments:
                run = paragraph.add_run()
                run.text = text
                run.font.name = FONT_NAME
                run.font.size = Pt(11)
                run.font.bold = bold
                run.font.color.rgb = color

        kam_cell = table.cell(row_index, 2)
        style_cell(kam_cell, C_WHT, C_BLK, 11)
        if kam_input:
            run = kam_cell.text_frame.paragraphs[0].runs[0]
            run.text = kam_input
            run.font.italic = True

    guide_top = top + table_height + Inches(0.12)
    guide = slide.shapes.add_textbox(left, guide_top, width, Inches(0.82))
    guide.text_frame.word_wrap = True
    guide.text_frame.margin_left = guide.text_frame.margin_right = Pt(5)
    heading = guide.text_frame.paragraphs[0].add_run()
    heading.text = "Evidence job aid"
    heading.font.name = FONT_NAME
    heading.font.size = Pt(11)
    heading.font.bold = True
    heading.font.color.rgb = C_HDR
    steps = guide.text_frame.add_paragraph().add_run()
    steps.text = ("In PowerPoint, select Insert > Object > Create from File > Browse, "
                  "then choose the commercial model workbook to embed it.")
    steps.font.name = FONT_NAME
    steps.font.size = Pt(10)
    steps.font.color.rgb = C_BLK


def add_gold_initiative_slide(prs, layout=None):
    """Add the editable Gold Initiative overview and discussion prompts."""
    slide = _add_slide(
        prs, "4a. JAS GOLD INITIATIVE OVERVIEW +2 months after SOS", layout)
    left = Inches(0.5)
    top = Inches(1.35)
    width = Emu(int(prs.slide_width - Inches(1.0)))
    headers = [
        "Initiative Name\n& Category", "S2S\nCompliance (%)",
        "Shipments\n(MSU)", "1st promo\nexecuted",
        "1st sec visibility\nexecuted", "C&CM\nexecuted",
        "Media / Social\nmedia executed", "Learning", "Help needed",
    ]
    rows = [[
        "EXAMPLE:\nWANDA, HDW", "89%", "9 MSU", "YES", "YES", "YES", "YES",
        "Asdf", "asdf",
    ]]
    for initiative in "ABCDEF":
        rows.append([
            f"Gold initiative {initiative}", "from S2S PBI\n(link embedded)",
            "from S2S PBI\n(link embedded)", "YES / NO", "YES / NO", "YES / NO",
            "YES / NO", "", "",
        ])

    table_shape = slide.shapes.add_table(
        len(rows) + 1, len(headers), left, top, width,
        Inches(0.55 + 0.35 + 6 * 0.47))
    table = table_shape.table
    target_widths = [1.35, 1.35, 1.45, 1.35, 1.65, 1.35, 1.8, 1.2, 1.25]
    width_scale = width / sum(target_widths)
    used_width = 0
    for column, target in enumerate(target_widths):
        col_width = (Emu(int(width - used_width)) if column == len(target_widths) - 1
                     else Emu(int(target * width_scale)))
        table.columns[column].width = col_width
        used_width += col_width

    row_heights = [Inches(0.55), Inches(0.35)] + [Inches(0.47)] * 6
    for row_index, row_height in enumerate(row_heights):
        table.rows[row_index].height = row_height

    highlight = RGBColor(0xFF, 0xFF, 0x00)
    link_color = RGBColor(0x00, 0xA6, 0xE7)

    def set_cell(cell, text, fill=C_WHT, color=C_BLK, bold=False, italic=False,
                 font_size=8.5, alignment=PP_ALIGN.CENTER):
        cell.fill.solid()
        cell.fill.fore_color.rgb = fill
        cell.margin_left = cell.margin_right = Pt(3)
        cell.margin_top = cell.margin_bottom = Pt(1)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.text_frame.clear()
        cell.text_frame.word_wrap = True
        _set_cell_border(cell)
        lines = text.split("\n")
        for line_index, line in enumerate(lines):
            paragraph = (cell.text_frame.paragraphs[0] if line_index == 0
                         else cell.text_frame.add_paragraph())
            paragraph.alignment = alignment
            run = paragraph.add_run()
            run.text = line
            run.font.name = FONT_NAME
            run.font.size = Pt(font_size)
            run.font.bold = bold
            run.font.italic = italic
            run.font.color.rgb = (link_color if italic and line_index == 0
                                  and line == "from S2S PBI" else color)

    for column, heading in enumerate(headers):
        set_cell(table.cell(0, column), heading, C_HDR, C_WHT, True, font_size=9)

    for row_index, row in enumerate(rows, 1):
        for column, text in enumerate(row):
            if column == 0:
                set_cell(table.cell(row_index, column), text, highlight, C_BLK,
                         font_size=8.5, alignment=PP_ALIGN.LEFT)
            elif column in (3, 4, 5, 6) and text:
                set_cell(table.cell(row_index, column), text, highlight, C_HDR,
                         True, font_size=8.5)
            elif column in (1, 2) and "from S2S PBI" in text:
                set_cell(table.cell(row_index, column), text, C_WHT, C_BLK,
                         italic=True, font_size=8)
            else:
                set_cell(table.cell(row_index, column), text, font_size=8.5)

    prompts = slide.shapes.add_textbox(
        left, top + Inches(3.86), width, Inches(1.18))
    prompts.text_frame.word_wrap = True
    prompt_lines = [
        ("1.   Share learnings & help needed to reach 80%+ results / accelerate "
         "S2S. Define specific next steps if needed.", 13),
        ("2.   Comment on initial sellout results (if available)", 13),
        ("       - Total category VAs development / P&G vs total", 10),
        ("       - Are novelties performing as per expectation?", 10),
    ]
    for line_index, (text, font_size) in enumerate(prompt_lines):
        paragraph = (prompts.text_frame.paragraphs[0] if line_index == 0
                     else prompts.text_frame.add_paragraph())
        paragraph.space_after = Pt(1)
        run = paragraph.add_run()
        run.text = text
        run.font.name = FONT_NAME
        run.font.size = Pt(font_size)
        run.font.color.rgb = C_HDR

    disclaimer = slide.shapes.add_textbox(
        left, prs.slide_height - Inches(0.35), width, Inches(0.22))
    run = disclaimer.text_frame.paragraphs[0].add_run()
    run.text = ("*All resale pricing, ranging, margin and merchandising decisions are "
                "at the sole discretion of the retailer / wholesaler / distributor")
    run.font.name = FONT_NAME
    run.font.size = Pt(9.5)
    run.font.italic = True
    run.font.color.rgb = LPNP_CYAN
    return slide


# ---------------------------------------------------------------- section renderers
def render_standard(slide, df, is_suff, left, top, width, max_bottom,
                    row_scale_cap=None, font_sizes=None, sec_key="",
                    integer_values=False, total_rows=None,
                    left_align_first=True):
    model = (model_suff_outlook(df, sec_key) if is_suff else
             model_generic(df, sec_key, integer_values))
    headers, rows, aligns, totals, colors = model
    if total_rows is not None:
        totals = total_rows
    return render_table(slide, left, top, width, max_bottom, headers, rows,
                        aligns, totals, colors, row_scale_cap=row_scale_cap,
                        font_sizes=font_sizes, sec_key=sec_key,
                        left_align_first=left_align_first)


def add_outlook_companion_slide(prs, anchor, title, csv_path, note, left, top,
                                width, slide_h, table_layout, comment_width,
                                sec_key="03_OutlookHistory", integer_values=False):
    slide = _add_slide(prs, title, table_layout or anchor.slide_layout)
    move_slide_after(prs, slide, anchor)
    note_box = slide.shapes.add_textbox(Inches(0.28), slide_h - Inches(0.32),
                                        Inches(5.5), Inches(0.24))
    note_box.text_frame.word_wrap = False
    note_run = note_box.text_frame.paragraphs[0].add_run()
    note_run.text = note
    note_run.font.size = Pt(8)
    note_run.font.name = FONT_NAME
    note_run.font.color.rgb = C_GRAY

    comment_left = prs.slide_width - comment_width - Inches(0.28)
    table_width = min(width, comment_left - COMMENT_GAP - left)
    max_bottom = slide_h - FOOTNOTE_RESERVE
    if not csv_path.is_file():
        add_pending_note(slide, left, top, table_width,
                         "rebuild the data pack to include this measure")
        return slide

    df = pd.read_csv(csv_path, encoding="utf-8-sig", keep_default_na=False)
    if df.empty:
        add_pending_note(slide, left, top, table_width,
                         "no data available for this measure")
        return slide
    bottom, _gf = render_standard(slide, df, False, left, top, table_width,
                                  max_bottom, font_sizes=OUTLOOK_FONT_SIZES,
                                  sec_key=sec_key, integer_values=integer_values)
    _gf.top = Emu(int(_gf.top - OUTLOOK_NOTE_CLEARANCE))
    comment_top = Emu(int(top - OUTLOOK_NOTE_CLEARANCE))
    add_comment_box(slide, comment_left, comment_top,
                    max(min(bottom, max_bottom) - top, Inches(2.5)),
                    width=comment_width)
    return slide


def add_sufficiency_summary_slide(prs, anchor, csv_path, left, top,
                                  width, slide_h, currency, unit):
    slide = _add_slide(prs, "4. SUFFICIENCY OUTLOOK", anchor.slide_layout)
    move_slide_after(prs, slide, anchor)
    table_left = Inches(1.04)
    table_width = Emu(int(prs.slide_width - table_left - Inches(1.27)))
    table_top = Inches(1.26)
    max_bottom = slide_h - Inches(0.84)
    balance = read_pack_table(csv_path.parent, csv_path.name, "02_Balance")
    if balance is None or balance.empty:
        add_pending_note(slide, table_left, table_top, table_width,
                         "no balance data available")
        return slide

    def find_column(period, measure):
        prefix = f"{period} {measure}"
        return next((column for column in balance.columns
                     if column.startswith(prefix)), None)

    h1_giv_col = find_column("H1", "GIV")
    h1_balance_col = find_column("H1", "Balance")
    h1_pct_col = find_column("H1", "Balance % of GIV")
    h2_giv_col = find_column("H2", "GIV")
    h2_balance_col = find_column("H2", "Balance")
    h2_pct_col = find_column("H2", "Balance % of GIV")
    fy_giv_col = find_column("FY", "GIV")
    fy_balance_col = find_column("FY", "Balance")
    fy_pct_col = find_column("FY", "Balance % of GIV")
    required = ("Category", h1_giv_col, h1_balance_col, h1_pct_col,
                fy_giv_col, fy_balance_col, fy_pct_col)
    if any(column is None for column in required):
        add_pending_note(slide, table_left, table_top, table_width,
                         "balance data is missing required H1 or FY columns")
        return slide

    def numeric(column):
        return pd.to_numeric(balance[column], errors="coerce")

    h1_giv, h1_balance, h1_pct = (numeric(h1_giv_col), numeric(h1_balance_col),
                                  numeric(h1_pct_col))
    fy_giv, fy_balance, fy_pct = (numeric(fy_giv_col), numeric(fy_balance_col),
                                  numeric(fy_pct_col))
    if h2_giv_col and h2_balance_col and h2_pct_col:
        h2_giv, h2_balance, h2_pct = (numeric(h2_giv_col), numeric(h2_balance_col),
                                      numeric(h2_pct_col))
    else:
        h2_giv = fy_giv - h1_giv
        h2_balance = fy_balance - h1_balance
        h2_pct = h2_balance.div(h2_giv.where(h2_giv != 0))

    money_suffix = re.search(r"(\((?:MM|M|K) (?:LC|USD|EUR)\))$",
                             h1_balance_col)
    suffix = f" {money_suffix.group(1)}" if money_suffix else ""
    summary = pd.DataFrame({
        "Category": balance["Category"],
        f"H1 balance{suffix}": h1_balance,
        "H1 balance % of GIV": h1_pct,
        f"H2 balance{suffix}": h2_balance,
        "H2 balance % of GIV": h2_pct,
        f"FY balance{suffix}": fy_balance,
        "FY balance % of GIV": fy_pct,
    })
    render_standard(slide, summary, False, table_left, table_top, table_width,
                    max_bottom, font_sizes=OUTLOOK_FONT_SIZES,
                    sec_key="02_Balance")
    add_unit_currency_note(slide, unit, currency, slide_h)
    return slide


# ---------------------------------------------------------------- build

def build_deck(datapack_dir: str, template: str, out_dir: str = None, progress=None) -> str:
    pack = Path(datapack_dir)
    if not pack.is_dir():
        # allow paths relative to the factory dir
        pack = FACTORY_DIR / datapack_dir
    if not pack.is_dir():
        raise FileNotFoundError(f"data pack folder not found: {datapack_dir}")
    if not has_datapack_files(pack):
        raise FileNotFoundError(
            f"data pack folder is empty: {pack}. Build the data pack successfully "
            "before building the deck.")
    balance_data = read_pack_table(pack, "02_Balance.csv", "02_Balance")
    if balance_data is None or balance_data.empty:
        raise FileNotFoundError(
            f"balance data is missing from {pack} (expected 02_Balance.csv or "
            "the 02_Balance sheet in its QBR_DataPack workbook). Rebuild the "
            "data pack before building the deck.")
    tmpl = Path(template)
    if not tmpl.is_file():
        tmpl = FACTORY_DIR / template
    if not tmpl.is_file():
        raise FileNotFoundError(f"template not found: {template}")
    out = Path(out_dir) if out_dir else FACTORY_DIR / "decks"
    out.mkdir(parents=True, exist_ok=True)

    manifest = read_manifest(pack)
    meta, sections = manifest["meta"], manifest["sections"]
    cust = str(meta.get("Customer", pack.name))
    qkey = str(meta.get("QTRkey", ""))

    mapping = {
        "CUSTOMER": cust,
        "QUARTER_LABEL": qtr_label(qkey),
        "FY": str(meta.get("Fiscal year", "")),
        "RUN_DATE": run_date_str(meta),
        "QUARTER_MONTHS": quarter_months_desc(meta.get("Fiscal year"), meta.get("Quarter")),
        "PERIOD_DESC": period_desc(meta.get("Fiscal year"), meta.get("Planning period (3b)")),
    }
    qlabel = mapping["QUARTER_LABEL"]

    prs = Presentation(str(tmpl))
    slide_w, slide_h = prs.slide_width, prs.slide_height
    found = {}   # token -> (slide, shape)
    omitted_slides = []
    deck_specs = [(token, spec) for token, spec in TABLE_SPECS.items()
                  if token not in OMITTED_TABLE_TOKENS]
    total_sections = len(deck_specs)
    availability = []   # (section label, status, detail) -> data-availability slide

    def report(index, sec_key, status, detail="", include_availability=True):
        label = SECTION_TITLES.get(sec_key, sec_key)
        if include_availability and status == "ready":
            warn = sections.get(sec_key, {}).get("warnings")
            if warn and str(warn) not in ("none", ""):
                availability.append((label, "OK - with notes", str(warn)))
            else:
                availability.append((label, "OK", ""))
        elif include_availability and status == "pending":
            availability.append((label, "PENDING", str(detail)))
        elif include_availability and status == "skipped":
            availability.append((label, "NOT IN TEMPLATE", str(detail)))
        if progress is not None:
            progress(index, total_sections, sec_key, status, detail)
            return
        msg = f"  [{index}/{total_sections}] {sec_key}: {status}"
        if detail:
            msg += f" - {detail}"
        print(msg)

    for slide in prs.slides:
        for tf in iter_text_frames(slide.shapes):
            replace_text_placeholders(tf, mapping)
        for token, shape in find_table_placeholders(slide).items():
            found.setdefault(token, (slide, shape))

    for token in OMITTED_TABLE_TOKENS:
        omitted = found.pop(token, None)
        if omitted is not None:
            omitted_slides.append(omitted[0])

    # builder-added slides reuse the template's table-slide layout + table box
    first = next(iter(found.values()), None)
    table_layout = first[0].slide_layout if first else None
    table_box = (first[1].left, first[1].top, first[1].width) if first else None

    for index, (token, (csv_name, sec_key)) in enumerate(deck_specs, 1):
        if token not in found:
            report(index, sec_key, "skipped", f"template has no {{{{TABLE:{token}}}}}",
                   include_availability=token != "03_OUTLOOK_HISTORY_STRETCH")
            continue
        slide, shape = found[token]
        left, top, width = shape.left, shape.top, shape.width
        delete_shape(shape)
        remove_empty_content_placeholders(slide)
        max_bottom = slide_h - FOOTNOTE_RESERVE
        if sec_key == "02_Balance":
            max_bottom -= Inches(0.38)

        # period-specific slide titles (outlook + balance)
        if sec_key == "01_SuffOutlook":
            set_slide_title(slide, "Topline Outlook - H1 / H2 / FY", slide_w)
            slide._element.set("show", "0")
        elif sec_key == "03_OutlookHistory":
            scenario = ("STRETCH" if token == "03_OUTLOOK_HISTORY_STRETCH"
                        else "BASE")
            set_slide_title(slide, f"FY / SEMESTER OUTLOOK - {scenario}", slide_w)
            add_unit_currency_note(slide, str(meta.get("Unit", "MM")).upper(),
                                   str(meta.get("Currency", "LC")).upper(), slide_h)
        elif sec_key == "02_Balance":
            set_slide_title(slide, "SUFFICIENCY BALANCE - H1 / H2 / FY", slide_w)
            add_balance_note(slide, str(meta.get("Unit", "MM")).upper(),
                             str(meta.get("Currency", "LC")).upper(), slide_h)
        df = read_pack_table(pack, csv_name, sec_key)
        if df is not None and df.empty:
            df = None
        elif df is not None and sec_key == "03_OutlookHistory":
            df["NOS vs TGT (abs)"] = ""
            df["NOS vs TGT (ix)"] = ""
        if df is None:
            warn = sections.get(sec_key, {}).get("warnings")
            reason = warn if warn and warn not in ("none", "") \
                else "no data file found in the data pack"
            add_pending_note(slide, left, top, width, reason)
            report(index, sec_key, "pending", str(reason))
        else:
            # shrink the table to make room for the KAM comments box on the right
            is_outlook = sec_key == "03_OutlookHistory"
            is_hidden_balance = sec_key == "02_BalanceByQuarter"
            comment_width = HIDDEN_COMMENT_WIDTH if is_hidden_balance else (
                OUTLOOK_HISTORY_COMMENT_WIDTH if sec_key == "03_OutlookHistory" else
                OUTLOOK_COMMENT_WIDTH if is_outlook else COMMENT_WIDTH
            )
            font_sizes = OUTLOOK_FONT_SIZES if is_outlook else None
            if is_hidden_balance:
                layout_width = HIDDEN_TABLE_WIDTH + HIDDEN_LAYOUT_GAP + comment_width
                layout_left = Emu(int(left + max(0, width - layout_width) / 2))
                tbl_width = min(width, HIDDEN_TABLE_WIDTH)
                cmt_left = Emu(int(layout_left + tbl_width + HIDDEN_LAYOUT_GAP))
                tbl_left = layout_left
                font_sizes = HIDDEN_FONT_SIZES
                row_scale_cap = 1.0         # compact rows - never stretch to fill
            else:
                cmt_left = slide_w - comment_width - Inches(0.28)
                tbl_width = min(width, cmt_left - COMMENT_GAP - left)
                tbl_left = left
                row_scale_cap = None
            bottom, gf = render_standard(slide, df, token == "01_SUFFICIENCY_OUTLOOK",
                                         tbl_left, top, tbl_width, max_bottom,
                                         row_scale_cap=row_scale_cap,
                                         font_sizes=font_sizes, sec_key=sec_key)
            if is_hidden_balance:
                # center the compact table vertically; comment box hugs the table
                shift = Emu(int(max(0, (max_bottom - top - (bottom - top)) / 2)))
                gf.top = Emu(int(gf.top + shift))
                cmt_top = Emu(int(top + shift))
                cmt_h = max(bottom - top, Inches(2.0))
            else:
                cmt_top = top
                cmt_h = max(min(bottom, max_bottom) - top, Inches(2.5))
            if sec_key == "03_OutlookHistory":
                gf.top = Emu(int(gf.top - OUTLOOK_NOTE_CLEARANCE))
                cmt_top = Emu(int(cmt_top - OUTLOOK_NOTE_CLEARANCE))
            add_comment_box(slide, cmt_left, cmt_top, cmt_h, width=comment_width)
            if sec_key == "01_SuffOutlook":
                add_sufficiency_summary_slide(
                    prs, slide, pack / "02_Balance.csv", left, top, width,
                    slide_h, str(meta.get("Currency", "LC")).upper(),
                    str(meta.get("Unit", "MM")).upper())
            elif sec_key == "03_OutlookHistory" and token == "03_OUTLOOK_HISTORY":
                currency = str(meta.get("Currency", "LC")).upper()
                volume_slide = add_outlook_companion_slide(
                    prs, slide, "2. FY / SEMESTER OUTLOOK - Volume",
                    pack / "03_OutlookVolume.csv",
                    ("Volume is shown in MMSU (millions of standard units)."
                     if str(meta.get("Volume unit", "MM")).upper() == "MM"
                     else "Volume is shown in MSU (thousands of standard units)."),
                    left, top, width, slide_h, slide.slide_layout, comment_width)
                unos_slide = add_outlook_companion_slide(
                    prs, volume_slide, "2. FY / SEMESTER OUTLOOK - uNOS",
                    pack / "03_OutlookUNOS.csv",
                    f"uNOS is shown in {currency} per SU.",
                    left, top, width, slide_h, slide.slide_layout, comment_width,
                    integer_values=True)
                unos_slide._element.set("show", "0")
            report(index, sec_key, "ready", f"{len(df)} rows",
                   include_availability=token != "03_OUTLOOK_HISTORY_STRETCH")

    # builder-added closing slides: data availability + LPNP declaration
    add_data_availability_slide(prs, qlabel, availability, table_layout, table_box)
    add_lpnp_slide(prs, qlabel, table_layout, table_box)
    hot = find_hot_topics_slide(prs)
    if hot is not None:
        # LPNP confirmation goes right before Hot Topics; data availability
        # stays at the end of the deck
        move_slide_before(prs, len(prs.slides) - 1, hot)
    hot_index = find_hot_topics_slide(prs)
    hot_slide = prs.slides[hot_index] if hot_index is not None else None
    gold_slide = add_gold_initiative_slide(prs, table_layout)
    sufficiency_slide = next((slide for slide in prs.slides
                              if slide.shapes.title is not None
                              and slide.shapes.title.text_frame.text.upper().strip()
                              == "4. SUFFICIENCY OUTLOOK"), None)
    if sufficiency_slide is not None:
        move_slide_after(prs, gold_slide, sufficiency_slide)
    for slide in omitted_slides:
        delete_slide(prs, slide)

    hot_topics_slide = next((slide for slide in prs.slides
                             if slide.shapes.title is not None
                             and "HOT TOPICS" in
                             slide.shapes.title.text_frame.text.upper()), None)
    appendix_slide = next((slide for slide in prs.slides
                           if slide_title_text(slide).upper() == "APPENDIX"), None)
    if appendix_slide is None:
        appendix_slide = add_appendix_slide(prs, hot_topics_slide) \
            if hot_topics_slide is not None else _add_slide(prs, "APPENDIX")
        appendix_slide.background.fill.solid()
        appendix_slide.background.fill.fore_color.rgb = C_HDR
        appendix_slide._element.set("show", "0")
    elif hot_topics_slide is not None:
        move_slide_after(prs, appendix_slide, hot_topics_slide)

    for slide in list(prs.slides):
        title = slide_title_text(slide).upper()
        if "TOPLINE OUTLOOK" in title or "SUFFICIENCY BALANCE" in title:
            delete_slide(prs, slide)

    preferred_titles = (
        "ERM STANDARD DECK", "EXECUTIVE SUMMARY", "AGENDA", "OBJECTIVES",
        "ACTUAL PERFORMANCE ANALYSIS", "FY / SEMESTER OUTLOOK - BASE",
        "FY / SEMESTER OUTLOOK - STRETCH",
        "KEY GROWTH DRIVERS OVERVIEW", "GOLD INITIATIVE OVERVIEW",
        "4. SUFFICIENCY OUTLOOK", "LPNP CONFIRMATION", "HOT TOPICS",
    )
    visible_slides = []
    for marker in preferred_titles:
        slide = next((candidate for candidate in prs.slides
                      if candidate not in visible_slides
                      and marker in slide_title_text(candidate).upper()), None)
        if slide is not None:
            visible_slides.append(slide)
    apply_slide_order(prs, visible_slides)

    out_path = out / f"{cust}_{qkey}_ERM.pptx"
    prs.save(str(out_path))
    print(f"Deck written: {out_path}")
    return str(out_path)


# ---------------------------------------------------------------- check-template

TOKEN_RE = re.compile(r"\{\{([^{}]+)\}\}")


def check_template(template: str) -> int:
    tmpl = Path(template)
    if not tmpl.is_file():
        tmpl = FACTORY_DIR / template
    if not tmpl.is_file():
        print(f"Template not found: {template}")
        return 1
    prs = Presentation(str(tmpl))
    found_text, found_table, unknown = set(), {}, []
    for i, slide in enumerate(prs.slides, 1):
        for sh in slide.shapes:
            shapes = sh.shapes if sh.shape_type == MSO_SHAPE_TYPE.GROUP else [sh]
            for s in shapes:
                if not s.has_text_frame:
                    continue
                for m in TOKEN_RE.finditer(s.text_frame.text):
                    tok = m.group(1)
                    if tok in TEXT_PLACEHOLDERS:
                        found_text.add(tok)
                    elif tok.startswith("TABLE:"):
                        found_table[tok[6:]] = (i, s.name)
                    else:
                        unknown.append((i, tok))

    print(f"Template: {tmpl.name} ({len(prs.slides)} slides)\n")
    print("Text placeholders:")
    for tok in TEXT_PLACEHOLDERS:
        state = "FOUND" if tok in found_text else "MISSING"
        print(f"  {{{{{tok}}}}}  {state}")
    print("\nTable placeholders:")
    for tok in TABLE_SPECS:
        if tok in OMITTED_TABLE_TOKENS:
            continue
        if tok in found_table:
            i, name = found_table[tok]
            print(f"  {{{{TABLE:{tok}}}}}  FOUND (slide {i}, shape '{name}')")
        else:
            print(f"  {{{{TABLE:{tok}}}}}  MISSING")
    if unknown:
        print("\nUnknown {{tokens}} (ignored by the builder):")
        for i, tok in unknown:
            print(f"  slide {i}: {{{{{tok}}}}}")
    missing = [t for t in TEXT_PLACEHOLDERS if t not in found_text] + \
              [f"TABLE:{t}" for t in TABLE_SPECS
               if t not in OMITTED_TABLE_TOKENS and t not in found_table]
    print(f"\nResult: {'all placeholders present' if not missing else str(len(missing)) + ' expected placeholder(s) missing - those sections will be skipped at build time'}")
    return 0


# ---------------------------------------------------------------- mock template

def build_mock_template(path: str = None) -> str:
    """Self-generated mock template following templates\\placeholder_map.md.

    Title slide + 5 content slides in standard ERM order. Used until the real
    corporate template carries the placeholders; swapping needs zero code changes.
    """
    out = Path(path) if path else FACTORY_DIR / "templates" / "Mock_ERM_Deck.pptx"
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    def textbox(slide, left, top, width, height, text, size, bold=False,
                color=C_BLK):
        box = slide.shapes.add_textbox(left, top, width, height)
        tf = box.text_frame
        tf.word_wrap = True
        run = tf.paragraphs[0].add_run()
        run.text = text
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.name = FONT_NAME
        run.font.color.rgb = color
        return box

    # title slide
    s = prs.slides.add_slide(blank)
    textbox(s, Inches(0.7), Inches(1.2), Inches(11.9), Inches(0.8),
            "ERM STANDARD DECK | CSR", 36, True, C_HDR)
    textbox(s, Inches(0.7), Inches(2.6), Inches(11.9), Inches(0.7),
            "{{CUSTOMER}}", 30, True)
    textbox(s, Inches(0.7), Inches(3.4), Inches(11.9), Inches(0.5),
            "{{QUARTER_LABEL}} | {{FY}}", 20)
    textbox(s, Inches(0.7), Inches(4.1), Inches(11.9), Inches(0.4),
            "Run date: {{RUN_DATE}}", 14, color=C_GRAY)

    # data slides in standard ERM order
    for title, token in [
        ("2. FY / SEMESTER OUTLOOK - QUARTERLY cNOS", "{{TABLE:03_OUTLOOK_HISTORY}}"),
        ("3. SUFFICIENCY OUTLOOK - {{QUARTER_LABEL}} ({{QUARTER_MONTHS}})",
         "{{TABLE:01_SUFFICIENCY_OUTLOOK}}"),
        ("3b. SUFFICIENCY BALANCE - {{PERIOD_DESC}}", "{{TABLE:02_BALANCE}}"),
    ]:
        s = prs.slides.add_slide(blank)
        textbox(s, Inches(0.5), Inches(0.35), Inches(12.3), Inches(0.5),
                f"{{{{CUSTOMER}}}} - {title}", 22, True, C_HDR)
        textbox(s, Inches(0.5), Inches(1.0), Inches(12.33), Inches(0.3),
                token, 11)

    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    print(f"Mock template written: {out}")
    return str(out)


# ---------------------------------------------------------------- CLI

def main():
    p = argparse.ArgumentParser(description="QBR Deck Factory - build a customer ERM "
                                            "deck from a data pack + template PPTX.")
    p.add_argument("--datapack", help="data pack folder, e.g. data_packs\\Ahold CZ_JAS26")
    p.add_argument("--template", default=str(FACTORY_DIR / "templates" / "Standard_ERM_Deck.pptx"))
    p.add_argument("--out", help="output folder (default: QBR_DeckFactory\\decks)")
    p.add_argument("--check-template", action="store_true",
                   help="scan the template and report which spec placeholders exist/missing")
    p.add_argument("--make-mock-template", nargs="?", const="", default=None,
                   help="generate templates\\Mock_ERM_Deck.pptx (optional output path) and exit")
    a = p.parse_args()

    if a.make_mock_template is not None:
        build_mock_template(a.make_mock_template or None)
        return 0
    if a.check_template:
        return check_template(a.template)
    if not a.datapack:
        p.error("--datapack is required (or use --check-template / --make-mock-template)")
    build_deck(a.datapack, a.template, a.out)
    return 0


if __name__ == "__main__":
    sys.exit(main())
