# -*- coding: utf-8 -*-
"""QBR Deck Factory - Build 4: deck builder.

Given a data pack folder (CSVs from datapack.py) + a template PPTX following the
placeholder spec (templates\\placeholder_map.md), produce a finished customer deck:
  decks\\<Customer>_<QTRkey>_ERM.pptx

The builder reads CSVs and the 00_Manifest sheet of the data pack Excel - never
the DB - so decks can be rebuilt without DB access. Slide masters/layouts are
untouched: only placeholders are filled. Missing slides/placeholders are logged
and skipped, never a hard failure. Missing/empty section CSVs degrade to a
light-gray italic "Section pending - <reason>" note.

Every rendered table slide also gets a blank, editable comments text box on the
right ("Qualitative comments (KAM):") - KAMs type directly in PowerPoint.

Color coding: index columns (iYA, '... vs YA (ix)') are rendered red when the
index is below 100, green above 100, black at 100. Delta columns (Help needed,
Run-rate vs plan) stay black.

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

TEXT_PLACEHOLDERS = ["CUSTOMER", "QUARTER_LABEL", "FY", "RUN_DATE", "SNAPSHOT_NOTE"]

# token -> (csv filename, footnote section key in the manifest)
TABLE_SPECS = {
    "01_SUFFICIENCY_OUTLOOK": ("01_SuffOutlook.csv",       "01_SuffOutlook"),
    "02_BALANCE":             ("02_Balance.csv",           "02_Balance"),
    "02_BALANCE_BY_QUARTER":  ("02_BalanceByQuarter.csv",  "02_BalanceByQuarter"),
    "03_OUTLOOK_HISTORY":     ("03_OutlookHistory.csv",    "03_OutlookHistory"),
    "04_BASE_PLAN":           ("04_BasePlan.csv",          "04_BasePlan"),
}

# ---------------------------------------------------------------- styling (data pack visual language)

C_HDR = RGBColor(0x1F, 0x4E, 0x78)   # header fill
C_TOT = RGBColor(0xD9, 0xE1, 0xF2)   # total/All row fill
C_WHT = RGBColor(0xFF, 0xFF, 0xFF)
C_BLK = RGBColor(0x00, 0x00, 0x00)
C_GRAY = RGBColor(0x80, 0x80, 0x80)
C_RED = RGBColor(0xC0, 0x00, 0x00)   # index < 100
C_GREEN = RGBColor(0x00, 0x80, 0x00)  # index > 100
C_CMT_FILL = RGBColor(0xFF, 0xF7, 0xE6)   # comments box fill
C_CMT_LINE = RGBColor(0xBF, 0xBF, 0xBF)   # comments box border
C_BORDER = "BFBFBF"
FONT_NAME = "Calibri"
FONT_SIZES = [10, 9.5, 9, 8.5, 8, 7.5, 7]   # auto-shrink ladder (pt)
FOOTNOTE_PT = 7.5
FOOTNOTE_RESERVE = Inches(0.4)              # kept free above the slide bottom
COMMENT_LABEL = "Qualitative comments (KAM):"
COMMENT_WIDTH = Inches(3.0)                 # comments box, right of each table
COMMENT_GAP = Inches(0.15)

PT_PER_EMU = 1.0 / 12700.0


def _emu_to_pt(v):
    return v * PT_PER_EMU


# ---------------------------------------------------------------- manifest

SECTION_KEYS = list(TABLE_SPECS[k][1] for k in TABLE_SPECS)
_META_KEYS = {"Customer", "Fiscal year", "Quarter", "QTRkey", "Run timestamp",
              "Planning period (3b)", "Currency", "Unit"}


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


def snapshot_note(sections) -> str:
    def snap(name, default="n/a"):
        return str(sections.get(name, {}).get("snapshot") or default)
    return (f"Plan snapshot: {snap('01_SuffOutlook')} | "
            f"ERM data: {snap('02_Balance')} | "
            f"Outlook: {snap('03_OutlookHistory')}")


# ---------------------------------------------------------------- number formatting

_MONEY_RE = re.compile(r"\b[MK] (?:LC|USD|EUR)\b")   # e.g. 'cNOS M LC', '(K USD)'
_TEXT_COLS = ("Row", "Category", "Metric", "QTR", "Quarter")
_TOTAL_ROWS = ("all", "fabric care", "home care")   # bold-ready subtotal/total rows


def is_ix_col(col: str) -> bool:
    """Index column (x100, 100 = flat) - color coded red/green vs 100."""
    return "iYA" in col or "(ix)" in col


def is_pct_col(col: str) -> bool:
    return "%" in col and not is_ix_col(col)


def is_money_col(col: str) -> bool:
    return bool(_MONEY_RE.search(col)) or "MMSU" in col or "/SU" in col


def is_num_col(col: str) -> bool:
    return (is_money_col(col) or is_ix_col(col) or is_pct_col(col)
            or any(t in col for t in ("GIV", "NIV", "NOS", "SU", "Value", "Balance"))) \
        and not col.strip().startswith(_TEXT_COLS)


def display_value(col: str, val):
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
    if is_pct_col(col):
        return f"{f:.1%}", True
    if is_money_col(col):
        return f"{f:,.1f}", True
    if is_ix_col(col):
        return f"{f:,.0f}", True
    if is_num_col(col):
        return f"{f:,.0f}", True
    return str(val), False


def index_color(col: str, val):
    """Font color for index columns: red < 100, green > 100, black at 100.
    Comparison is on the displayed (integer-rounded) value so a cell showing
    '100' is always black. None -> default color."""
    if not is_ix_col(col):
        return None
    try:
        f = float(val)
    except (TypeError, ValueError):
        return None
    if math.isnan(f):
        return None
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

def model_generic(df: pd.DataFrame):
    """Sections 2+3: render CSV as-is; 'All' / consolidated rows are totals.

    Returns (headers, rows, aligns, totals, colors); colors[r][c] is an
    RGBColor override or None."""
    headers = list(df.columns)
    rows, totals, colors = [], [], []
    for _, r in df.iterrows():
        disp, crow = [], []
        for c in headers:
            txt, _right = display_value(c, r[c])
            disp.append(txt)
            crow.append(index_color(c, r[c]))
        rows.append(disp)
        colors.append(crow)
        totals.append(str(r.iloc[0]).strip().lower() in _TOTAL_ROWS)
    aligns = ["l" if h.strip().startswith(_TEXT_COLS) else "r" for h in headers]
    return headers, rows, aligns, totals, colors


def model_suff_outlook(df: pd.DataFrame):
    """Section 1: drop the styling column 'Type', relabel 'Row'; monthly total
    rows and the Quarter Total row are styled as totals."""
    types = [str(t).strip().lower() for t in df.get("Type", "")]
    totals = [t in ("quarter total", "month total", "quarter") for t in types]
    df = df.drop(columns=["Type"], errors="ignore").rename(columns={"Row": "Category / Month"})
    headers = list(df.columns)
    rows, colors = [], []
    for _, r in df.iterrows():
        rows.append([display_value(c, r[c])[0] for c in headers])
        colors.append([index_color(c, r[c]) for c in headers])
    aligns = ["l"] + ["r"] * (len(headers) - 1)
    return headers, rows, aligns, totals, colors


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


def _fill_cell(cell, text, size, bold, font_color, fill_color, align):
    cell.fill.solid()
    cell.fill.fore_color.rgb = fill_color
    cell.margin_left = cell.margin_right = Pt(3)
    cell.margin_top = cell.margin_bottom = Pt(1)
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf = cell.text_frame
    tf.word_wrap = True
    para = tf.paragraphs[0]
    para.alignment = PP_ALIGN.RIGHT if align == "r" else PP_ALIGN.LEFT
    run = para.add_run()
    run.text = text
    f = run.font
    f.size = Pt(size)
    f.bold = bold
    f.name = FONT_NAME
    f.color.rgb = font_color
    _set_cell_border(cell)


def render_table(slide, left, top, width, max_bottom, headers, rows, aligns, totals,
                 colors=None):
    """Insert a styled table; auto-shrink font 10->7pt until it fits width/height.

    colors: optional rows x cols matrix of RGBColor font overrides (or None).
    Returns the bottom edge (EMU) of the inserted table.
    """
    avail_w_pt = _emu_to_pt(width)
    avail_h_pt = _emu_to_pt(max_bottom - top)

    def est(text, size, bold):
        # Calibri average glyph width ~0.50em (digits/caps slightly wider when bold)
        return len(text) * size * (0.56 if bold else 0.50) + 8  # + cell padding

    size = FONT_SIZES[-1]
    col_w = None
    for size in FONT_SIZES:
        needed = []
        for c, h in enumerate(headers):
            w = est(h, size, True)
            for row in rows:
                w = max(w, est(row[c], size, False))
            needed.append(w)
        hdr_h = size * 2.1
        row_h = size * 1.75
        total_h = hdr_h + row_h * len(rows)
        if sum(needed) <= avail_w_pt and total_h <= avail_h_pt:
            break
    total_need = sum(needed) or 1.0
    scale = min(1.0, avail_w_pt / total_need)
    col_w = [Emu(int(n * scale / PT_PER_EMU)) for n in needed]
    hdr_h = Emu(int(size * 2.1 / PT_PER_EMU))
    row_h = Emu(int(size * 1.75 / PT_PER_EMU))
    height = Emu(int(hdr_h + row_h * len(rows)))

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
        _fill_cell(table.cell(0, c), h, size, True, C_WHT, C_HDR,
                   "l" if aligns[c] == "l" else "r")
    for r, row in enumerate(rows):
        is_tot = totals[r]
        for c, txt in enumerate(row):
            override = colors[r][c] if colors else None
            _fill_cell(table.cell(r + 1, c), txt, size, is_tot,
                       override if override is not None else C_BLK,
                       C_TOT if is_tot else C_WHT, aligns[c])
    return top + height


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


def add_comment_box(slide, left, top, height):
    """Blank editable comments box to the right of a table - KAMs type directly
    in PowerPoint."""
    box = slide.shapes.add_textbox(left, top, COMMENT_WIDTH, height)
    box.fill.solid()
    box.fill.fore_color.rgb = C_CMT_FILL
    box.line.color.rgb = C_CMT_LINE
    box.line.width = Pt(0.75)
    tf = box.text_frame
    tf.word_wrap = True
    run = tf.paragraphs[0].add_run()
    run.text = COMMENT_LABEL
    run.font.size = Pt(9)
    run.font.bold = True
    run.font.name = FONT_NAME
    run.font.color.rgb = C_GRAY
    for _ in range(6):                      # empty lines, ready to type into
        tf.add_paragraph()
    return box


def add_footnote(slide, slide_w, slide_h, source, snapshot):
    box = slide.shapes.add_textbox(Inches(0.5), slide_h - Inches(0.32),
                                   slide_w - Inches(1.0), Inches(0.25))
    tf = box.text_frame
    tf.word_wrap = True
    run = tf.paragraphs[0].add_run()
    run.text = f"Source: {source} | Snapshot: {snapshot}"
    run.font.size = Pt(FOOTNOTE_PT)
    run.font.name = FONT_NAME
    run.font.color.rgb = C_GRAY


# ---------------------------------------------------------------- section renderers

def render_standard(slide, df, is_suff, left, top, width, max_bottom):
    model = model_suff_outlook(df) if is_suff else model_generic(df)
    return render_table(slide, left, top, width, max_bottom, *model)


# ---------------------------------------------------------------- build

def build_deck(datapack_dir: str, template: str, out_dir: str = None) -> str:
    pack = Path(datapack_dir)
    if not pack.is_dir():
        # allow paths relative to the factory dir
        pack = FACTORY_DIR / datapack_dir
    if not pack.is_dir():
        raise FileNotFoundError(f"data pack folder not found: {datapack_dir}")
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
        "SNAPSHOT_NOTE": snapshot_note(sections),
    }

    prs = Presentation(str(tmpl))
    slide_w, slide_h = prs.slide_width, prs.slide_height
    found = {}   # token -> (slide, shape)

    for slide in prs.slides:
        for tf in iter_text_frames(slide.shapes):
            replace_text_placeholders(tf, mapping)
        for token, shape in find_table_placeholders(slide).items():
            found.setdefault(token, (slide, shape))

    for token, (csv_name, sec_key) in TABLE_SPECS.items():
        if token not in found:
            print(f"  SKIP: template has no {{{{TABLE:{token}}}}} - section {sec_key} skipped")
            continue
        slide, shape = found[token]
        left, top, width = shape.left, shape.top, shape.width
        delete_shape(shape)
        max_bottom = slide_h - FOOTNOTE_RESERVE

        csv_path = pack / csv_name
        df = None
        if csv_path.is_file():
            # keep_default_na=False: literal labels like "N/A" must survive as text
            df = pd.read_csv(csv_path, encoding="utf-8-sig", keep_default_na=False)
            if df.empty:
                df = None
        if df is None:
            warn = sections.get(sec_key, {}).get("warnings")
            reason = warn if warn and warn not in ("none", "") \
                else "no data file found in the data pack"
            add_pending_note(slide, left, top, width, reason)
            print(f"  PENDING: {sec_key} - {reason}")
        else:
            # shrink the table to make room for the KAM comments box on the right
            cmt_left = slide_w - COMMENT_WIDTH - Inches(0.28)
            tbl_width = min(width, cmt_left - COMMENT_GAP - left)
            bottom = render_standard(slide, df, token == "01_SUFFICIENCY_OUTLOOK",
                                     left, top, tbl_width, max_bottom)
            cmt_h = max(min(bottom, max_bottom) - top, Inches(2.5))
            add_comment_box(slide, cmt_left, top, cmt_h)
            print(f"  OK: {sec_key} ({len(df)} rows)")
        sec = sections.get(sec_key, {})
        if sec.get("source"):
            add_footnote(slide, slide_w, slide_h,
                         sec.get("source", "n/a"), sec.get("snapshot", "n/a"))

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
              [f"TABLE:{t}" for t in TABLE_SPECS if t not in found_table]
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
    textbox(s, Inches(0.7), Inches(6.7), Inches(11.9), Inches(0.4),
            "{{SNAPSHOT_NOTE}}", 9, color=C_GRAY)

    # data slides in standard ERM order
    for title, token in [
        ("2. FY / SEMESTER OUTLOOK - LAST 6 QUARTERS", "{{TABLE:03_OUTLOOK_HISTORY}}"),
        ("2b. BASE PLAN - P6M RUN-RATE", "{{TABLE:04_BASE_PLAN}}"),
        ("3. SUFFICIENCY OUTLOOK", "{{TABLE:01_SUFFICIENCY_OUTLOOK}}"),
        ("3b. SUFFICIENCY BALANCE", "{{TABLE:02_BALANCE}}"),
    ]:
        s = prs.slides.add_slide(blank)
        textbox(s, Inches(0.5), Inches(0.35), Inches(12.3), Inches(0.5),
                f"{{{{CUSTOMER}}}} - {title}", 22, True, C_HDR)
        textbox(s, Inches(0.5), Inches(1.0), Inches(12.33), Inches(0.3),
                token, 11)

    # hidden slide: customer balance by FY quarter
    s = prs.slides.add_slide(blank)
    textbox(s, Inches(0.5), Inches(0.35), Inches(12.3), Inches(0.5),
            "{{CUSTOMER}} - 3b DETAIL - BALANCE BY QUARTER (hidden)", 22, True, C_HDR)
    textbox(s, Inches(0.5), Inches(1.0), Inches(12.33), Inches(0.3),
            "{{TABLE:02_BALANCE_BY_QUARTER}}", 11)
    s._element.set("show", "0")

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
