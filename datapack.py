# -*- coding: utf-8 -*-
"""QBR Deck Factory - Build 3: data pack assembler.

Assembles the QBR sections for one customer + quarter into:
  1. One Excel data pack:  data_packs\\<Customer>_<QTRkey>\\QBR_DataPack_<Customer>_<QTRkey>.xlsx
     with sheets 00_Manifest, 01_SuffOutlook, 02_Balance, 02_BalanceByQuarter,
     03_OutlookHistory, 04_BasePlan.
  2. One CSV per table in the same folder (01_SuffOutlook.csv ... 04_BasePlan.csv).
     The deck builder consumes these CSVs, never the DB - this is the decoupling layer.

Month-format boundary (derived here, in one place):
  kam_forecast (section 1 GIV/SD) uses MMYYYY  ('072026')
  gold.*      (sections 1 NOS, 2+3) use YYYYMM ('202607')

The section-1 aggregation (SQL + rollups) is re-implemented in
build_outlook_frames() with the SQL copied verbatim from the validated
sufficiency_outlook.py script; the helpers that script used to provide
(CONN, NUM_COLS, mlabel, list_customers) are inlined below, so the repo is
self-contained and no external file is needed.

Section sources:
  01_SuffOutlook      GIV / SD Value from commercial_model.kam_forecast
                      (build_outlook_frames below; plan types going+promo,
                      latest snapshot per lineup-month). NOS from
                      gold.erm_fact_and_forecast (nos_with_other_sd, latest
                      Current snapshot). Rows: one per category, then monthly
                      total rows, then Quarter Total; iYA indexes vs the same
                      quarter/month of the previous FY.
  02_Balance          modules.section_balance.build(cust, fy, period_months, period)
                      Planning period (H1 or H1+H2) chosen in the app; 3b spec:
                      GIV / GIV iYA / NOS / NOS iYA / Balance / SD %.
  02_BalanceByQuarter modules.section_balance.build_by_quarter(cust, fy) - hidden slide.
  03_OutlookHistory   modules.section_outlook.build_history(cust, fy, quarter) -
                      last 6 quarters cNOS + iYA, cNOS FY, Volume MMSU, uNOS/SU.
  04_BasePlan         modules.section_outlook.build_base_plan(cust, fy, quarter) -
                      P6M running rate vs base plan + Help needed vs cNOS target.

Currency / unit (chosen in the app, passed to every section):
  currency 'LC' (no conversion) / 'USD' / 'EUR' (derived via USD cross-rate -
  gold.masterdata_exchange_rates has no direct LC/EUR rate); unit 'M' / 'K'.
  Column headers carry the choice, e.g. 'cNOS M LC', 'GIV (M USD)', 'uNOS EUR/SU'.

Month-format boundary (derived here, in one place):
  kam_forecast (section 1 GIV/SD) uses MMYYYY  ('072026')
  gold.*      (sections 1 NOS, 2+3) use YYYYMM ('202607')

Fiscal year Jul-Jun: Q1=Jul-Sep, Q2=Oct-Dec, Q3=Jan-Mar, Q4=Apr-Jun.
QTRkey = e.g. 'JAS26'.

Library use:
    from datapack import build_datapack
    pack_dir, manifest = build_datapack("Ahold CZ", "FY26/27", "Q1", period="H1",
                                        currency="LC", unit="M")

CLI:
    python datapack.py --customer "Ahold CZ" --fy FY26/27 --quarter Q1 --period H1
    python datapack.py --list-customers --fy FY26/27

Validation reference (Ahold CZ, FY26/27, Q1 = JAS 26):
  section 1 quarter GIV 340,934,007 / SD 104,530,180 (LC)
  section 2 All approx -50,580 (LC, H1)
"""
import argparse
import re
import sys
from datetime import date, datetime
from pathlib import Path

import numpy as np
import pandas as pd
import pyodbc
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

sys.stdout.reconfigure(encoding="utf-8", errors="replace")

FACTORY_DIR = Path(__file__).resolve().parent        # QBR_DeckFactory\

from modules import section_balance, section_outlook
from modules.section_outlook import CURRENCIES, UNITS, convert, fx_rate, prev_fy

# ---------------------------------------------------------------- section-1 helpers
# Inlined from the validated sufficiency_outlook.py script so the repo is
# self-contained (no external file needed any more).

CONN = ("Driver={ODBC Driver 18 for SQL Server};"
        "Server=sqldb-kiwibirdna-ce.database.windows.net;"
        "Database=gameplannadb;"
        "Authentication=ActiveDirectoryIntegrated;"
        "TrustServerCertificate=yes;Encrypt=yes;")

# numeric kam_forecast columns coerced by the aggregation
NUM_COLS = ["GIV", "QT", "TPR", "EDLP", "EDLP_back", "Back_DD", "EDLP_BACK_ABS",
            "Final_Promo_Front", "Final_EDLP_front", "Final_AA_Front",
            "TT_Front", "TT_back"]

_MONTH_NAMES = ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
                "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]


def mlabel(mmyyyy) -> str:
    """'072026' -> 'Jul-2026'."""
    s = str(mmyyyy).zfill(6)
    mm, yyyy = int(s[:2]), s[2:]
    return f"{_MONTH_NAMES[mm - 1]}-{yyyy}"


def list_customers(fy: str) -> list:
    """Distinct customers with kam_forecast rows for the fiscal year."""
    with pyodbc.connect(CONN) as conn:
        df = pd.read_sql(
            "SELECT DISTINCT CUST FROM commercial_model.kam_forecast "
            "WHERE FY=? ORDER BY CUST", conn, params=[fy])
    return df["CUST"].tolist()

# ---------------------------------------------------------------- quarter mapping

# fiscal year Jul-Jun: quarter -> (month numbers, label abbreviation, uses first FY year?)
QUARTERS = {
    "Q1": ((7, 8, 9), "JAS", True),
    "Q2": ((10, 11, 12), "OND", True),
    "Q3": ((1, 2, 3), "JFM", False),
    "Q4": ((4, 5, 6), "AMJ", False),
}


def quarter_months(fy: str, quarter: str):
    """fy='FY26/27', quarter='Q1'..'Q4' ->
    (months_yyyymm, months_mmyyyy, qtr_label 'JAS 26', qtr_key 'JAS26')."""
    q = quarter.strip().upper()
    if q not in QUARTERS:
        raise ValueError(f"quarter must be one of {sorted(QUARTERS)}, got '{quarter}'")
    y1 = 2000 + int(fy[2:4])
    y2 = 2000 + int(fy[5:7])
    months, abbr, first_year = QUARTERS[q]
    year = y1 if first_year else y2
    yy = str(year)[2:]
    months_yyyymm = [f"{year}{m:02d}" for m in months]
    months_mmyyyy = [f"{m:02d}{year}" for m in months]
    return months_yyyymm, months_mmyyyy, f"{abbr} {yy}", f"{abbr}{yy}"


# ---------------------------------------------------------------- section 1 frames

def build_outlook_frames(cust: str, fy: str, months_mmyyyy: list, required: bool = True):
    """Section 1 computed frames (GIV / SD, in LC).

    Re-implementation of sufficiency_outlook.build_outlook's aggregation: its frames
    are not importable and the validated file must not be edited, so the SQL is
    copied verbatim here (UPDATE_DATE added to the outer SELECT for the manifest
    snapshot field only; the aggregation is unchanged).

    Returns (cat_q, mon, q, info) where:
      cat_q  per-category quarter frame: categ, giv, vol, front, back, sd_val (+ front_lc/back_lc)
      mon    per-month frame indexed by MMYYYY: giv, vol, front, back, sd_val
      q      quarter totals dict: giv, vol, sd_val, front, back
      info   {'snapshot': max UPDATE_DATE (date) or None, 'unmapped_pct': float}
    With required=False (YA pass) empty input returns zeroed frames instead of
    raising.
    """
    months_mmyyyy = [str(m) for m in months_mmyyyy]
    mth_in = ",".join(f"'{m}'" for m in months_mmyyyy)
    with pyodbc.connect(CONN) as conn:
        kam = pd.read_sql(f"""
WITH latest AS (
  SELECT k.*, ROW_NUMBER() OVER (
    PARTITION BY PLAN_LVL, PLAN_TYPE, FY, MTH, CUST, CATEG ORDER BY UPDATE_DATE DESC) rn
  FROM commercial_model.kam_forecast k
  WHERE CUST=? AND FY=? AND MTH IN ({mth_in}) AND PLAN_TYPE IN ('going','promo')
)
SELECT LTRIM(RTRIM(PLAN_LVL)) AS lineup, MTH AS mth, CATEG AS categ,
       GIV, QT, TPR, EDLP, EDLP_back, Back_DD, EDLP_BACK_ABS,
       Final_Promo_Front, Final_EDLP_front, Final_AA_Front, TT_Front, TT_back,
       UPDATE_DATE AS update_date
FROM latest WHERE rn=1""", conn, params=[cust, fy])
        ap = pd.read_sql("SELECT DISTINCT LTRIM(RTRIM(LINEUP)) AS lineup "
                         "FROM commercial_model.active_portfolio WHERE CUST=? AND FY=?",
                         conn, params=[cust, fy])
    if kam.empty:
        if required:
            raise ValueError(f"No kam_forecast rows for '{cust}', {fy}, "
                             f"months {months_mmyyyy}.")
        empty_cat = pd.DataFrame(columns=["categ", "giv", "vol", "front_lc",
                                          "back_lc", "front", "back", "sd_val"])
        empty_mon = pd.DataFrame(0.0, index=pd.Index(months_mmyyyy, name="mth"),
                                 columns=["giv", "vol", "front_lc", "back_lc",
                                          "front", "back", "sd_val"])
        q0 = dict(giv=0.0, vol=0.0, sd_val=0.0, front=0.0, back=0.0)
        return empty_cat, empty_mon, q0, {"snapshot": None, "unmapped_pct": 0.0}

    for c in NUM_COLS:
        kam[c] = pd.to_numeric(kam[c], errors="coerce").fillna(0.0)
    kam["front_lc"] = kam["GIV"] * (kam[["TPR", "Final_Promo_Front"]].max(axis=1)
                                    + kam[["EDLP", "Final_EDLP_front"]].max(axis=1)
                                    + kam["Final_AA_Front"] + kam["TT_Front"])
    kam["back_lc"] = kam["GIV"] * (kam["EDLP_back"] + kam["Back_DD"] + kam["TT_back"]) + kam["EDLP_BACK_ABS"]
    kam["sd_val"] = kam["front_lc"] + kam["back_lc"]

    agg = dict(giv=("GIV", "sum"), qt=("QT", "sum"), front_lc=("front_lc", "sum"),
               back_lc=("back_lc", "sum"), sd_val=("sd_val", "sum"))
    lu = kam.groupby(["categ", "lineup", "mth"], as_index=False).agg(**agg)
    lu["vol"] = np.where(lu["giv"] != 0, lu["qt"], 0.0)

    known = set(ap["lineup"])
    unm = lu.loc[~lu["lineup"].isin(known), "giv"].sum()
    unm_share = unm / lu["giv"].sum() * 100 if lu["giv"].sum() else 0.0

    def roll(df, keys):
        g = df.groupby(keys, as_index=False).agg(
            giv=("giv", "sum"), vol=("vol", "sum"), front_lc=("front_lc", "sum"),
            back_lc=("back_lc", "sum"), sd_val=("sd_val", "sum"))
        nz = g["giv"].replace(0, np.nan)
        g["front"], g["back"] = g["front_lc"] / nz, g["back_lc"] / nz
        return g.fillna(0.0)

    cat_q = roll(lu, "categ").sort_values("categ")
    mon = roll(lu, "mth").set_index("mth").reindex(months_mmyyyy)
    q = dict(giv=cat_q["giv"].sum(), vol=cat_q["vol"].sum(), sd_val=cat_q["sd_val"].sum(),
             front=cat_q["front_lc"].sum() / cat_q["giv"].sum(),
             back=cat_q["back_lc"].sum() / cat_q["giv"].sum())

    snap = kam["update_date"].max()
    snap = snap.date() if hasattr(snap, "date") else snap
    info = {"snapshot": snap, "unmapped_pct": unm_share}
    return cat_q, mon, q, info


# ---------------------------------------------------------------- Excel styling (section-1 visual language)

F_TITLE = Font(bold=True, size=13)
F_SUB = Font(italic=True, size=9, color="555555")
F_HDR = Font(bold=True, color="FFFFFF")
F_BOLD = Font(bold=True)
FILL_HDR = PatternFill("solid", fgColor="1F4E78")
FILL_TOT = PatternFill("solid", fgColor="D9E1F2")
FMT_NUM = "#,##0"
FMT_MONEY = "#,##0.0"
FMT_PCT = "0.0%"

_MONEY_RE = re.compile(r"\b[MK] (?:LC|USD|EUR)\b")


def _col_format(header):
    """Excel number format by column header (mirrors deckbuilder.display_value)."""
    if "iYA" in header or "(ix)" in header:
        return FMT_NUM
    if "%" in header:
        return FMT_PCT
    if _MONEY_RE.search(header) or "MMSU" in header or "/SU" in header:
        return FMT_MONEY
    return None


def _clean(v):
    """NaN/NA/NaT -> None so openpyxl writes an empty cell."""
    if v is None:
        return None
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    if isinstance(v, (np.integer,)):
        return int(v)
    if isinstance(v, (np.floating,)):
        return float(v)
    return v


def _sheet_title(ws, title, note):
    ws["A1"] = title
    ws["A1"].font = F_TITLE
    ws["A2"] = note
    ws["A2"].font = F_SUB


def _write_table(ws, top, headers, rows, formats, total_row_idx=None, col_widths=None,
                 first_col_width=None):
    """Write a header row + data rows with section-1 styling.

    formats: dict col_index(1-based) -> number format.
    total_row_idx: 0-based index (or iterable of indexes) into rows to style as
    totals (bold + D9E1F2).
    Returns the next free row after the table.
    """
    if total_row_idx is None:
        total_row_idx = ()
    elif isinstance(total_row_idx, int):
        total_row_idx = (total_row_idx,)
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=top, column=c, value=h)
        cell.font, cell.fill = F_HDR, FILL_HDR
    r = top + 1
    for i, row in enumerate(rows):
        is_tot = i in total_row_idx
        for c, v in enumerate(row, 1):
            cell = ws.cell(row=r, column=c, value=_clean(v))
            if is_tot:
                cell.font, cell.fill = F_BOLD, FILL_TOT
            if c in formats and v is not None and not (isinstance(v, float) and pd.isna(v)):
                cell.number_format = formats[c]
        r += 1
    if col_widths:
        for c, w in enumerate(col_widths, 1):
            ws.column_dimensions[get_column_letter(c)].width = w
    if first_col_width:
        ws.column_dimensions["A"].width = first_col_width
    ws.freeze_panes = ws.cell(row=top + 1, column=1).coordinate
    return r


# ---------------------------------------------------------------- sheet writers

def _fx_note(currency, country, rate):
    if currency == "LC":
        return "Local currency, no FX conversion."
    return f"{currency} conversion: {country} rate 1 {currency} = {rate:,.4f} LC " \
           "(gold.masterdata_exchange_rates)."


def write_suff_outlook(wb, cust, fy, qtr_label, months_mmyyyy, frames, ya_frames,
                       nos, ya_nos, currency, unit, country, rate):
    """Section 1 sheet + CSV.

    Rows: one per category (quarter aggregates), then one monthly total row per
    month, then the Quarter Total row. Columns:
      Category | GIV | NOS | SD Value | SD % | SD % vs YA (ix) | NOS vs YA (ix)
    GIV / SD Value from kam_forecast (LC, converted); NOS from
    gold.erm_fact_and_forecast. YA = same quarter/month of the previous FY.
    """
    cat_q, mon, q, info = frames
    ya_cat_q, ya_mon, ya_q, _ya_info = ya_frames
    mu = f"{unit} {currency}"
    mlbls = [mlabel(m) for m in months_mmyyyy]
    title_qlabel = f"{mlbls[0][:3]}-{mlbls[-1]}"  # e.g. Jul-Sep 2026

    ws = wb.create_sheet("01_SuffOutlook")
    snap = info["snapshot"]
    _sheet_title(ws,
                 f"Customer {cust} - Sufficiency Outlook | Summary by Category | {title_qlabel}",
                 f"Sources: commercial_model.kam_forecast (GIV / SD Value, latest "
                 f"snapshot per lineup-month, max UPDATE_DATE {snap}) and "
                 f"gold.erm_fact_and_forecast (NOS = nos_with_other_sd, latest "
                 f"Current snapshot). SD % = SD Value / GIV; indexes vs same "
                 f"quarter/month last FY (100 = flat). {_fx_note(currency, country, rate)} "
                 f"Unmapped-lineup share of GIV: {info['unmapped_pct']:.2f}%.")

    headers = ["Category", f"GIV ({mu})", f"NOS ({mu})", f"SD Value ({mu})",
               "SD %", "SD % vs YA (ix)", "NOS vs YA (ix)"]

    # lookups (all LC)
    cat_giv = cat_q.set_index("categ")["giv"] if not cat_q.empty else pd.Series(dtype=float)
    cat_sd = cat_q.set_index("categ")["sd_val"] if not cat_q.empty else pd.Series(dtype=float)
    ya_giv = ya_cat_q.set_index("categ")["giv"] if not ya_cat_q.empty else pd.Series(dtype=float)
    ya_sd = ya_cat_q.set_index("categ")["sd_val"] if not ya_cat_q.empty else pd.Series(dtype=float)
    nos_cat = nos.groupby("category")["nos"].sum() if not nos.empty else pd.Series(dtype=float)
    nos_cat_ya = ya_nos.groupby("category")["nos"].sum() if not ya_nos.empty \
        else pd.Series(dtype=float)

    def make_row(label, giv_lc, sd_lc, nos_lc, ya_giv_lc, ya_sd_lc, ya_nos_lc):
        sd_pct = sd_lc / giv_lc if giv_lc else pd.NA
        ya_sd_pct = ya_sd_lc / ya_giv_lc if ya_giv_lc else pd.NA
        sd_ix = sd_pct / ya_sd_pct * 100 \
            if pd.notna(sd_pct) and pd.notna(ya_sd_pct) and ya_sd_pct else pd.NA
        nos_ix = nos_lc / ya_nos_lc * 100 if ya_nos_lc else pd.NA
        return [label, convert(giv_lc, rate, unit), convert(nos_lc, rate, unit),
                convert(sd_lc, rate, unit), sd_pct, sd_ix, nos_ix]

    rows, types = [], []
    for cat in cat_q["categ"]:
        rows.append(make_row(cat,
                             cat_giv.get(cat, 0.0), cat_sd.get(cat, 0.0),
                             nos_cat.get(cat, 0.0),
                             ya_giv.get(cat, 0.0), ya_sd.get(cat, 0.0),
                             nos_cat_ya.get(cat, 0.0)))
        types.append("Category")

    # monthly totals (NOS by calendar month; YA = same month previous FY)
    nos_mon = nos.groupby("month")["nos"].sum() if not nos.empty else pd.Series(dtype=float)
    ya_nos_mon = ya_nos.groupby("month")["nos"].sum() if not ya_nos.empty \
        else pd.Series(dtype=float)
    for m, lbl in zip(months_mmyyyy, mlbls):
        d = mon.loc[m].fillna(0.0)
        ya_m = f"{m[:2]}{int(m[2:]) - 1}"              # MMYYYY -> same month prev FY
        ya_d = ya_mon.loc[ya_m].fillna(0.0) if ya_m in ya_mon.index else None
        rows.append(make_row(f"{lbl} Total",
                             d["giv"], d["sd_val"],
                             nos_mon.get(mm_to_yyyymm(m), 0.0),
                             ya_d["giv"] if ya_d is not None else 0.0,
                             ya_d["sd_val"] if ya_d is not None else 0.0,
                             ya_nos_mon.get(mm_to_yyyymm(ya_m), 0.0)))
        types.append("Month Total")

    rows.append(make_row("Quarter Total", q["giv"], q["sd_val"], nos["nos"].sum(),
                         ya_q["giv"], ya_q["sd_val"],
                         ya_nos["nos"].sum() if not ya_nos.empty else 0.0))
    types.append("Quarter Total")

    formats = {c: f for c, h in enumerate(headers, 1)
               if (f := _col_format(h)) is not None}
    n_rows = len(rows)
    total_idx = {i for i, t in enumerate(types) if t != "Category"}
    _write_table(ws, 4, headers, rows, formats=formats, total_row_idx=total_idx,
                 col_widths=[20, 13, 13, 13, 9, 13, 13])

    # CSV: Row/Type columns keep it machine-consumable for the deck builder.
    csv_df = pd.DataFrame([[r[0], t] + r[1:] for r, t in zip(rows, types)],
                          columns=["Row", "Type"] + headers[1:])
    return csv_df


def mm_to_yyyymm(mmyyyy: str) -> str:
    """'072026' (MMYYYY, kam format) -> '202607' (YYYYMM, gold format)."""
    return f"{mmyyyy[2:]}{mmyyyy[:2]}"


def write_balance(wb, cust, fy, period, df, stats, currency):
    ws = wb.create_sheet("02_Balance")
    _sheet_title(ws,
                 f"Customer {cust} - Sufficiency Balance | planning period {period} | {fy}",
                 f"Source: gold.erm_fact_and_forecast (flag_status='Current', latest "
                 f"update_month={stats['snapshot']}). Balance = SUM(balance) over the "
                 f"planning-period months; SD % = Balance / SUM(giv_lc); "
                 f"iYA = index vs same period last FY (100 = flat). "
                 + _fx_note(currency, stats.get("country"), stats.get("rate")))
    headers = list(df.columns)
    rows = df.values.tolist()
    formats = {c: f for c, h in enumerate(headers, 1)
               if (f := _col_format(h)) is not None}
    _write_table(ws, 4, headers, rows, formats=formats,
                 total_row_idx=len(rows) - 1,
                 col_widths=[20, 12, 9, 12, 9, 12, 9])
    return df.copy()


def write_balance_by_quarter(wb, cust, fy, df, stats, currency):
    ws = wb.create_sheet("02_BalanceByQuarter")
    _sheet_title(ws,
                 f"Customer {cust} - Sufficiency Balance by Quarter (hidden slide) | {fy}",
                 f"Source: gold.erm_fact_and_forecast (flag_status='Current', latest "
                 f"update_month={stats['snapshot']}). Customer total per FY quarter; "
                 f"SD % = Balance / SUM(giv_lc); iYA = index vs same quarter last FY. "
                 + _fx_note(currency, stats.get("country"), stats.get("rate")))
    headers = list(df.columns)
    rows = df.values.tolist()
    formats = {c: f for c, h in enumerate(headers, 1)
               if (f := _col_format(h)) is not None}
    _write_table(ws, 4, headers, rows, formats=formats,
                 total_row_idx=len(rows) - 1,
                 col_widths=[12, 9, 9, 14, 9])
    return df.copy()


def write_outlook(wb, sheet, title, source_note, df, stats, currency):
    """Shared writer for the two cNOS outlook tables (history / base plan)."""
    ws = wb.create_sheet(sheet)
    _sheet_title(ws, f"Customer {title}",
                 f"{source_note} Snapshot: flag_status='Current', max update_month="
                 f"{stats['snapshot']}. "
                 + _fx_note(currency, stats.get("country"), stats.get("rate")))
    headers = list(df.columns)
    rows = df.values.tolist()
    formats = {c: f for c, h in enumerate(headers, 1)
               if (f := _col_format(h)) is not None}
    _write_table(ws, 4, headers, rows, formats=formats,
                 total_row_idx=len(rows) - 1,
                 first_col_width=20)
    # 'All' row and consolidated subtotal rows (Fabric Care / Home Care, placed
    # below 'All') get total styling too
    for i, row in enumerate(rows):
        if str(row[0]).strip() in ("All", "Fabric Care", "Home Care"):
            for c in range(1, len(headers) + 1):
                cell = ws.cell(row=5 + i, column=c)
                cell.font, cell.fill = F_BOLD, FILL_TOT
    return df.copy()


def write_manifest(wb, meta, sections):
    ws = wb.create_sheet("00_Manifest", 0)
    _sheet_title(ws, f"QBR Data Pack - Manifest | {meta['customer']} | {meta['qtr_label']} | {meta['fy']}",
                 "Audit page: sources, snapshots, row counts and warnings per section. "
                 "The deck builder reads the CSVs in this folder, never the DB.")
    r = 4

    def kv(k, v):
        nonlocal r
        ws.cell(row=r, column=1, value=k).font = F_BOLD
        ws.cell(row=r, column=2, value=_clean(v))
        r += 1

    kv("Customer", meta["customer"])
    kv("Fiscal year", meta["fy"])
    kv("Quarter", f"{meta['quarter']} ({meta['qtr_label']})")
    kv("Planning period (3b)", meta.get("period", "H1"))
    kv("Currency", meta.get("currency", "LC"))
    kv("Unit", meta.get("unit", "M"))
    kv("QTRkey", meta["qtr_key"])
    kv("Months (YYYYMM, gold)", ", ".join(meta["months_yyyymm"]))
    kv("Months (MMYYYY, kam)", ", ".join(meta["months_mmyyyy"]))
    kv("Run timestamp", meta["run_at"])
    r += 1

    s1 = sections["01_SuffOutlook"]
    ws.cell(row=r, column=1, value="Section 1 headline (sanity check)").font = F_BOLD
    ws.cell(row=r, column=1).fill = FILL_TOT
    ws.cell(row=r, column=2).fill = FILL_TOT
    r += 1
    c = ws.cell(row=r, column=1, value="Quarter GIV (LC)")
    ws.cell(row=r, column=2, value=round(s1["headline"]["giv"])).number_format = FMT_NUM
    r += 1
    ws.cell(row=r, column=1, value="Quarter SD value (LC)")
    ws.cell(row=r, column=2, value=round(s1["headline"]["sd_val"])).number_format = FMT_NUM
    r += 1
    ws.cell(row=r, column=1, value="Quarter SD %")
    ws.cell(row=r, column=2, value=s1["headline"]["sd_pct"]).number_format = FMT_PCT
    r += 2

    for name, s in sections.items():
        cell = ws.cell(row=r, column=1, value=name)
        cell.font = F_BOLD
        cell.fill = FILL_TOT
        ws.cell(row=r, column=2).fill = FILL_TOT
        r += 1
        kv("Source table / file", s["source"])
        kv("Snapshot / refresh", s["snapshot"])
        kv("Rows", s["rows"])
        kv("Warnings", "; ".join(s["warnings"]) if s["warnings"] else "none")
        r += 1

    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 100


# ---------------------------------------------------------------- assembler

def build_datapack(cust: str, fy: str, quarter: str, period: str = "H1",
                   currency: str = "LC", unit: str = "M") -> tuple[str, dict]:
    """quarter = 'Q1'..'Q4'; period = 'H1' or 'H1+H2' (3b balance planning period);
    currency = 'LC'/'USD'/'EUR'; unit = 'M' (millions) or 'K' (thousands).
    Returns (data_pack_dir, manifest_stats)."""
    currency, unit = currency.strip().upper(), unit.strip().upper()
    months_yyyymm, months_mmyyyy, qtr_label, qtr_key = quarter_months(fy, quarter)
    period_months, period = section_balance.period_months(fy, period)
    pack_dir = FACTORY_DIR / "data_packs" / f"{cust}_{qtr_key}"
    pack_dir.mkdir(parents=True, exist_ok=True)

    meta = {"customer": cust, "fy": fy, "quarter": quarter.upper(),
            "qtr_label": qtr_label, "qtr_key": qtr_key, "period": period,
            "currency": currency, "unit": unit,
            "months_yyyymm": months_yyyymm, "months_mmyyyy": months_mmyyyy,
            "run_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S")}

    sections = {}
    csv_frames = {}

    # -- section 1: Sufficiency Outlook (GIV/SD: kam_forecast, MMYYYY months;
    #    NOS: gold.erm_fact_and_forecast, YYYYMM months; YA = prev FY)
    ya_fy = prev_fy(fy)
    ya_months_mmyyyy = [f"{m[:2]}{int(m[2:]) - 1}" for m in months_mmyyyy]
    ya_months_yyyymm = [str(int(m) - 100) for m in months_yyyymm]

    cat_q, mon, q, info = build_outlook_frames(cust, fy, months_mmyyyy)
    ya_frames = build_outlook_frames(cust, ya_fy, ya_months_mmyyyy, required=False)
    nos = section_outlook.load_nos(cust, {fy: months_yyyymm,
                                          ya_fy: ya_months_yyyymm})
    nos["month"] = nos["month"].astype(str)
    ya_nos = nos[nos["month"].isin(ya_months_yyyymm)]
    nos = nos[nos["month"].isin(months_yyyymm)]

    with pyodbc.connect(CONN) as conn:
        country, rate, fx_note = fx_rate(conn, cust, currency)

    s1_warnings = []
    if fx_note:
        s1_warnings.append(fx_note)
    if info["unmapped_pct"] > 1:
        s1_warnings.append(f"unmapped GIV share {info['unmapped_pct']:.2f}% above 1% - "
                           "review lineup mapping for this customer")
    if ya_frames[3]["snapshot"] is None:
        s1_warnings.append(f"No kam_forecast rows for the YA quarter ({ya_fy}) - "
                           "SD % vs YA (ix) will be empty.")
    if ya_nos.empty:
        s1_warnings.append(f"No YA ({ya_fy}) ERM rows - NOS vs YA (ix) will be empty.")
    sections["01_SuffOutlook"] = {
        "source": "commercial_model.kam_forecast (GIV/SD, plan types going+promo, "
                  "latest snapshot per lineup-month) + gold.erm_fact_and_forecast "
                  "(NOS, flag_status='Current')",
        "snapshot": f"max UPDATE_DATE {info['snapshot']} (live plan; run date {date.today():%d-%b-%Y})",
        "rows": int(len(cat_q) + len(months_mmyyyy) + 1),
        "warnings": s1_warnings,
        "headline": {"giv": q["giv"], "sd_val": q["sd_val"],
                     "sd_pct": q["sd_val"] / q["giv"] if q["giv"] else 0.0},
        "_frames": ((cat_q, mon, q, info), ya_frames, nos, ya_nos, country, rate),
    }

    # -- section 3b: Sufficiency Balance (planning period H1 or H1+H2)
    bal_df, bal_stats = section_balance.build(cust, fy, period_months, period,
                                              currency, unit)
    sections["02_Balance"] = {
        "source": "gold.erm_fact_and_forecast (flag_status='Current')",
        "snapshot": f"max update_month {bal_stats['snapshot']}",
        "rows": bal_stats["rows"], "warnings": bal_stats["warnings"],
        "_df": bal_df, "_stats": bal_stats,
    }

    # -- section 3b hidden: customer balance by FY quarter
    bq_df, bq_stats = section_balance.build_by_quarter(cust, fy, currency, unit)
    sections["02_BalanceByQuarter"] = {
        "source": "gold.erm_fact_and_forecast (flag_status='Current')",
        "snapshot": f"max update_month {bq_stats['snapshot']}",
        "rows": bq_stats["rows"], "warnings": bq_stats["warnings"],
        "_df": bq_df, "_stats": bq_stats,
    }

    # -- section 2: cNOS outlook (history + base plan)
    oh_df, oh_stats = section_outlook.build_history(cust, fy, quarter, currency, unit)
    sections["03_OutlookHistory"] = {
        "source": "gold.erm_fact_and_forecast + gold.masterdata_exchange_rates",
        "snapshot": f"max update_month {oh_stats['snapshot']}",
        "rows": oh_stats["rows"], "warnings": oh_stats["warnings"],
        "_df": oh_df, "_stats": oh_stats,
    }
    bp_df, bp_stats = section_outlook.build_base_plan(cust, fy, quarter, currency, unit)
    sections["04_BasePlan"] = {
        "source": "gold.erm_fact_and_forecast + gold.masterdata_cnos_targets + "
                  "gold.masterdata_exchange_rates",
        "snapshot": f"max update_month {bp_stats['snapshot']}",
        "rows": bp_stats["rows"], "warnings": bp_stats["warnings"],
        "_df": bp_df, "_stats": bp_stats,
    }

    # -- write Excel + CSVs
    xlsx_path = pack_dir / f"QBR_DataPack_{cust}_{qtr_key}.xlsx"
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    s1 = sections["01_SuffOutlook"]
    frames, ya_frames, nos, ya_nos, country, rate = s1.pop("_frames")
    csv_frames["01_SuffOutlook"] = write_suff_outlook(
        wb, cust, fy, qtr_label, months_mmyyyy, frames, ya_frames, nos, ya_nos,
        currency, unit, country, rate)
    bal_stats = sections["02_Balance"].pop("_stats")
    csv_frames["02_Balance"] = write_balance(
        wb, cust, fy, period, sections["02_Balance"].pop("_df"), bal_stats, currency)
    bq_stats = sections["02_BalanceByQuarter"].pop("_stats")
    csv_frames["02_BalanceByQuarter"] = write_balance_by_quarter(
        wb, cust, fy, sections["02_BalanceByQuarter"].pop("_df"), bq_stats, currency)
    oh_stats = sections["03_OutlookHistory"].pop("_stats")
    csv_frames["03_OutlookHistory"] = write_outlook(
        wb, "03_OutlookHistory",
        f"{cust} - cNOS Outlook | last 6 quarters to {qtr_label} | {fy}",
        "Source: gold.erm_fact_and_forecast (nos_with_other_sd), 6 quarters ending "
        f"{qtr_label}; iYA = review quarter vs same quarter last FY.",
        sections["03_OutlookHistory"].pop("_df"), oh_stats, currency)
    bp_stats = sections["04_BasePlan"].pop("_stats")
    csv_frames["04_BasePlan"] = write_outlook(
        wb, "04_BasePlan",
        f"{cust} - Base plan (P6M run-rate) | {fy}",
        "Source: gold.erm_fact_and_forecast; P6M = 6 calendar months ending at the "
        "snapshot month; Run-rate vs plan = FY run-rate - FY base plan (FY run-rate "
        "= actuals YTD + run-rate x remaining months). Help needed = cNOS target FY "
        "(gold.masterdata_cnos_targets, sum of 4 quarters) - FY base plan.",
        sections["04_BasePlan"].pop("_df"), bp_stats, currency)
    write_manifest(wb, meta, sections)
    wb.save(xlsx_path)

    files = [str(xlsx_path)]
    for name, df in csv_frames.items():
        p = pack_dir / f"{name}.csv"
        df.to_csv(p, index=False, encoding="utf-8-sig")
        files.append(str(p))

    manifest = {"customer": cust, "fy": fy, "quarter": quarter.upper(),
                "qtr_label": qtr_label, "qtr_key": qtr_key, "run_at": meta["run_at"],
                "data_pack_dir": str(pack_dir), "files": files,
                "sections": sections}
    return str(pack_dir), manifest


# ---------------------------------------------------------------- CLI

def main():
    p = argparse.ArgumentParser(description="QBR Deck Factory - build a data pack "
                                            "(Excel + CSVs) for one customer/quarter.")
    p.add_argument("--customer")
    p.add_argument("--fy", default="FY26/27")
    p.add_argument("--quarter", default="Q1", help="Q1..Q4 (fiscal year Jul-Jun)")
    p.add_argument("--period", default="H1", choices=["H1", "H1+H2"],
                   help="3b balance planning period")
    p.add_argument("--currency", default="LC", choices=list(CURRENCIES))
    p.add_argument("--unit", default="M", choices=list(UNITS))
    p.add_argument("--list-customers", action="store_true")
    a = p.parse_args()
    if a.list_customers:
        print("\n".join(list_customers(a.fy)))
        return
    if not a.customer:
        p.error("--customer is required (or use --list-customers)")

    pack_dir, manifest = build_datapack(a.customer, a.fy, a.quarter, period=a.period,
                                        currency=a.currency, unit=a.unit)
    s1 = manifest["sections"]["01_SuffOutlook"]["headline"]
    print(f"Data pack written: {pack_dir}")
    for f in manifest["files"]:
        print(f"  {f}")
    print(f"Section 1 headline: GIV {s1['giv']:,.0f} | SD {s1['sd_val']:,.0f} | "
          f"SD {s1['sd_pct']:.1%} (LC)")
    for name, s in manifest["sections"].items():
        print(f"{name}: rows={s['rows']} | snapshot={s['snapshot']}")
        for w in s["warnings"]:
            print(f"  WARNING: {w}")


if __name__ == "__main__":
    main()
