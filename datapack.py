# -*- coding: utf-8 -*-
"""QBR Deck Factory - Build 3: data pack assembler.

Assembles the QBR sections for one customer + quarter into:
  1. One Excel data pack:  data_packs\\<Customer>_<QTRkey>\\QBR_DataPack_<Customer>_<QTRkey>.xlsx
     with sheets 00_Manifest, 01_SuffOutlook, 02_Balance, 02_BalanceByQuarter,
     03_OutlookHistory.
  2. One CSV per table in the same folder (01_SuffOutlook.csv ...
      03_OutlookUNOS.csv).
     The deck builder consumes these CSVs, never the DB - this is the decoupling layer.

Single data source for all tables: gold.erm_fact_and_forecast (flag_status=
'Current', latest update_month per month/category), so Outlook, Balance and
NOS figures share one snapshot. (commercial_model.kam_forecast is only used
for the app's customer / fiscal-year dropdown lists.)

Section sources:
    01_SuffOutlook      build_outlook_frames below: H1, optional H2, and full-FY
                                            summaries; GIV = giv_lc, SD Value = sd_front_lc + sd_back_lc,
                                            NOS = nos_with_other_sd (Personal Care before trade terms);
                                            indexes vs the matching prior-FY period.
    02_Balance          modules.section_balance.build(cust, fy, period_months, period)
                                            App planning period controls H1, optional H2, and FY groups;
                                            each group has GIV / GIV iYA / Balance / Balance % of GIV.
  02_BalanceByQuarter modules.section_balance.build_by_quarter(cust, fy) - hidden slide.
    03_OutlookHistory   modules.section_outlook.build_history(cust, fy, quarter) -
                                            cNOS, Volume, and uNOS history tables with quarter, H1/H2,
                                            and FY indexes vs YA.

Currency / unit (chosen in the app, passed to every section):
  currency 'LC' (no conversion) / 'USD' / 'EUR' (derived via USD cross-rate -
  gold.masterdata_exchange_rates has no direct LC/EUR rate); unit 'MM' / 'M'.
  Column headers carry the choice, e.g. 'cNOS MM LC', 'GIV (MM USD)', 'uNOS EUR/SU'.

Month formats: gold.* uses YYYYMM ('202607'); MMYYYY ('072026') is kept as
the internal month key for section-1 row labels and the kam_forecast lists.

Fiscal year Jul-Jun: Q1=Jul-Sep, Q2=Oct-Dec, Q3=Jan-Mar, Q4=Apr-Jun.
QTRkey = e.g. 'JAS26'.

Library use:
    from datapack import build_datapack
    pack_dir, manifest = build_datapack("Ahold CZ", "FY26/27", "Q1", period="H1",
                                        currency="LC", cnos_unit="MM",
                                        volume_unit="MM")

CLI:
    python datapack.py --customer "Ahold CZ" --fy FY26/27 --quarter Q1 --period H1
    python datapack.py --list-customers --fy FY26/27

Validation reference (Ahold CZ, FY26/27, Q1 = JAS 26, ERM update_month 202608):
  section 1 quarter GIV approx 239.1 MM / SD approx 107.1 MM (LC)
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
from modules.section_outlook import AGGREGATE_CATS, CURRENCIES, UNITS, convert, fx_rate, prev_fy

# ---------------------------------------------------------------- shared helpers

CONN = ("Driver={ODBC Driver 18 for SQL Server};"
        "Server=sqldb-kiwibirdna-ce.database.windows.net;"
        "Database=gameplannadb;"
        "Authentication=ActiveDirectoryInteractive;"
        "TrustServerCertificate=yes;Encrypt=yes;")

_MONTH_NAMES = ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
                "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
_FY_RE = re.compile(r"^FY(\d{2,4})/(\d{2,4})$")


def format_fiscal_year(start_year: int) -> str:
    """2026 -> 'FY26/27'."""
    return f"FY{start_year % 100:02d}/{(start_year + 1) % 100:02d}"


def current_fiscal_year(today: date = None) -> str:
    """Current Jul-Jun fiscal year label."""
    today = today or date.today()
    start_year = today.year if today.month >= 7 else today.year - 1
    return format_fiscal_year(start_year)


def parse_fiscal_year(fy: str) -> tuple[int, int]:
    """Parse 'FY26/27' or 'FY2026/2027' into full years."""
    m = _FY_RE.match(str(fy).strip())
    if not m:
        raise ValueError(f"fiscal year must look like FY26/27, got '{fy}'")

    start_token, end_token = m.groups()
    start_year = int(start_token) if len(start_token) == 4 else 2000 + int(start_token)
    if len(end_token) == 4:
        end_year = int(end_token)
    else:
        end_year = (start_year // 100) * 100 + int(end_token)
        if end_year <= start_year:
            end_year += 100
    if end_year != start_year + 1:
        raise ValueError(f"fiscal year must span one year, got '{fy}'")
    return start_year, end_year


def fiscal_year_sort_key(fy: str):
    try:
        return parse_fiscal_year(fy)[0]
    except ValueError:
        return -1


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


def list_fiscal_years() -> list:
    """Distinct fiscal years available in the source data, newest first."""
    with pyodbc.connect(CONN) as conn:
        df = pd.read_sql("SELECT DISTINCT FY FROM commercial_model.kam_forecast", conn)
    fys = [str(v).strip() for v in df["FY"].dropna().tolist() if str(v).strip()]
    return sorted(set(fys), key=fiscal_year_sort_key, reverse=True)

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
    y1, y2 = parse_fiscal_year(fy)
    months, abbr, first_year = QUARTERS[q]
    year = y1 if first_year else y2
    yy = str(year)[2:]
    months_yyyymm = [f"{year}{m:02d}" for m in months]
    months_mmyyyy = [f"{m:02d}{year}" for m in months]
    return months_yyyymm, months_mmyyyy, f"{abbr} {yy}", f"{abbr}{yy}"


# ---------------------------------------------------------------- section 1 frames

def build_outlook_frames(cust: str, fy: str, months_mmyyyy: list, required: bool = True):
    """Section 1 computed frames (GIV / SD, in LC) from gold.erm_fact_and_forecast
    - the same source and snapshot rule as the Balance (3b) and NOS figures:
    flag_status='Current', latest update_month per (month, category).
    SD Value = sd_front_lc + sd_back_lc; volume = msu. The fact table's own
    aggregate rows (PGP Fabric / PGP Home) are excluded.

    months_mmyyyy (MMYYYY) is kept as the month key of the returned frames (it
    drives the monthly row labels); the query uses the gold YYYYMM format.

    Returns (cat_q, mon, q, info) where:
      cat_q  per-category quarter frame: categ, giv, vol, front, back, sd_val (+ front_lc/back_lc)
      mon    per-month frame indexed by MMYYYY: giv, vol, front, back, sd_val
      q      quarter totals dict: giv, vol, sd_val, front, back
      info   {'snapshot': max update_month (int) or None}
    With required=False (YA pass) empty input returns zeroed frames instead of
    raising.
    """
    months_mmyyyy = [str(m) for m in months_mmyyyy]
    to_mm = {mm_to_yyyymm(m): m for m in months_mmyyyy}          # YYYYMM -> MMYYYY
    mth_in = ",".join(str(int(m)) for m in to_mm)
    with pyodbc.connect(CONN) as conn:
        fact = pd.read_sql(f"""
WITH ranked AS (
  SELECT category, month, giv_lc, msu, sd_front_lc, sd_back_lc, update_month,
         ROW_NUMBER() OVER (PARTITION BY month, category
                            ORDER BY update_month DESC) rn
  FROM gold.erm_fact_and_forecast
  WHERE gameplan_customer=? AND fy=? AND month IN ({mth_in})
    AND flag_status='Current' AND update_month IS NOT NULL
)
SELECT category AS categ, month, giv_lc AS giv, msu AS vol,
       sd_front_lc AS front_lc, sd_back_lc AS back_lc, update_month
FROM ranked WHERE rn=1""", conn, params=[cust, fy])
    fact = fact[~fact["categ"].isin(AGGREGATE_CATS)]
    if fact.empty:
        if required:
            raise ValueError(f"No gold.erm_fact_and_forecast rows for '{cust}', {fy}, "
                             f"months {list(to_mm)} (flag_status='Current').")
        empty_cat = pd.DataFrame(columns=["categ", "giv", "vol", "front_lc",
                                          "back_lc", "front", "back", "sd_val"])
        empty_mon = pd.DataFrame(0.0, index=pd.Index(months_mmyyyy, name="mth"),
                                 columns=["giv", "vol", "front_lc", "back_lc",
                                          "front", "back", "sd_val"])
        q0 = dict(giv=0.0, vol=0.0, sd_val=0.0, front=0.0, back=0.0)
        return empty_cat, empty_mon, q0, {"snapshot": None}

    fact = fact.copy()
    for c in ("giv", "vol", "front_lc", "back_lc"):
        fact[c] = pd.to_numeric(fact[c], errors="coerce").fillna(0.0)
    fact["sd_val"] = fact["front_lc"] + fact["back_lc"]
    fact["mth"] = fact["month"].map(lambda m: to_mm[str(int(m))])

    def roll(df, keys):
        g = df.groupby(keys, as_index=False).agg(
            giv=("giv", "sum"), vol=("vol", "sum"), front_lc=("front_lc", "sum"),
            back_lc=("back_lc", "sum"), sd_val=("sd_val", "sum"))
        nz = g["giv"].replace(0, np.nan)
        g["front"], g["back"] = g["front_lc"] / nz, g["back_lc"] / nz
        return g.fillna(0.0)

    cat_q = roll(fact, "categ")
    category_order = {category: index
                      for index, category in enumerate(section_outlook.CATEGORY_ORDER)}
    cat_q = cat_q.sort_values(
        "categ",
        key=lambda values: values.map(category_order).fillna(len(category_order)),
        kind="stable",
    )
    mon = roll(fact, "mth").set_index("mth").reindex(months_mmyyyy)
    giv_q = cat_q["giv"].sum()
    q = dict(giv=giv_q, vol=cat_q["vol"].sum(), sd_val=cat_q["sd_val"].sum(),
             front=cat_q["front_lc"].sum() / giv_q if giv_q else 0.0,
             back=cat_q["back_lc"].sum() / giv_q if giv_q else 0.0)

    info = {"snapshot": int(fact["update_month"].max())}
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

_MONEY_RE = re.compile(r"\b(?:MM?|K) (?:LC|USD|EUR)\b")   # MM=millions, M=thousands (K=legacy)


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


def write_suff_outlook(wb, cust, fy, periods, currency, unit, country, rate):
    """Section 1: category summaries for H1, optional H2, and full FY."""
    mu = f"{unit} {currency}"
    ws = wb.create_sheet("01_SuffOutlook")
    latest_snapshot = max((frames[3]["snapshot"] or 0)
                          for _label, frames, _ya, _nos, _ya_nos in periods)
    period_names = ", ".join(label for label, *_ in periods)
    _sheet_title(
        ws, f"Customer {cust} - Sufficiency Outlook | {fy} | {period_names}",
        f"Source: gold.erm_fact_and_forecast (flag_status='Current', latest "
        f"update_month={latest_snapshot}; GIV = giv_lc, SD Value = sd_front_lc + "
        f"sd_back_lc, NOS = nos_with_other_sd; Personal Care before trade terms). "
        f"H1/H2 periods follow the selected "
        f"planning period; FY is the consolidated Jul-Jun year. SD % = SD Value / GIV; "
        f"indexes vs corresponding period last FY (100 = flat). "
        f"{_fx_note(currency, country, rate)}")

    measure_headers = ["GIV", "SD %", "SD% iYA"]
    prepared = []
    all_categories = set()
    for period_label, frames, ya_frames, nos, ya_nos in periods:
        cat_frame, _month_frame, _period_total, _info = frames
        ya_cat_frame, _ya_month_frame, _ya_total, _ya_info = ya_frames
        cat_giv = cat_frame.set_index("categ")["giv"] if not cat_frame.empty \
            else pd.Series(dtype=float)
        cat_sd = cat_frame.set_index("categ")["sd_val"] if not cat_frame.empty \
            else pd.Series(dtype=float)
        ya_giv = ya_cat_frame.set_index("categ")["giv"] if not ya_cat_frame.empty \
            else pd.Series(dtype=float)
        ya_sd = ya_cat_frame.set_index("categ")["sd_val"] if not ya_cat_frame.empty \
            else pd.Series(dtype=float)
        categories = list(cat_frame["categ"])
        all_categories.update(categories)

        def metrics(category_members, cat_giv=cat_giv, cat_sd=cat_sd,
                    ya_giv=ya_giv, ya_sd=ya_sd):
            giv_lc = sum(cat_giv.get(cat, 0.0) for cat in category_members)
            sd_lc = sum(cat_sd.get(cat, 0.0) for cat in category_members)
            ya_giv_lc = sum(ya_giv.get(cat, 0.0) for cat in category_members)
            ya_sd_lc = sum(ya_sd.get(cat, 0.0) for cat in category_members)
            sd_pct = sd_lc / giv_lc if giv_lc else pd.NA
            ya_sd_pct = ya_sd_lc / ya_giv_lc if ya_giv_lc else pd.NA
            sd_ix = sd_pct / ya_sd_pct * 100 \
                if pd.notna(sd_pct) and pd.notna(ya_sd_pct) and ya_sd_pct else pd.NA
            return [convert(giv_lc, rate, unit), sd_pct, sd_ix]

        prepared.append((period_label, categories, metrics))

    categories = sorted(all_categories, key=lambda cat: (
        section_outlook.CATEGORY_ORDER.index(cat)
        if cat in section_outlook.CATEGORY_ORDER else len(section_outlook.CATEGORY_ORDER),
        cat))
    headers = ["Category"] + [f"{label} {measure}"
                                for label, _cats, _metrics in prepared
                                for measure in measure_headers]
    rows, types = [], []
    for category in categories:
        values = []
        for _label, period_categories, metrics in prepared:
            values.extend(metrics([category]) if category in period_categories
                          else [pd.NA] * len(measure_headers))
        rows.append([category] + values)
        types.append("Category")
    total_values = []
    for _label, period_categories, metrics in prepared:
        total_values.extend(metrics(period_categories))
    rows.append(["All"] + total_values)
    types.append("Period Total")

    formats = {c: f for c, h in enumerate(headers, 1)
               if (f := _col_format(h)) is not None}
    total_idx = {i for i, row_type in enumerate(types) if row_type != "Category"}
    _write_table(ws, 4, headers, rows, formats=formats, total_row_idx=total_idx,
                 first_col_width=22)
    csv_rows = [[row_type] + row
                for row, row_type in zip(rows, types)]
    return pd.DataFrame(csv_rows,
                        columns=["Type", "Row"] + headers[1:])


def mm_to_yyyymm(mmyyyy: str) -> str:
    """'072026' (MMYYYY, row-label key) -> '202607' (YYYYMM, gold format)."""
    return f"{mmyyyy[2:]}{mmyyyy[:2]}"


def write_balance(wb, cust, fy, period, df, stats, currency):
    ws = wb.create_sheet("02_Balance")
    _sheet_title(ws,
                 f"Customer {cust} - Sufficiency Balance | {period} | {fy}",
                 f"Source: gold.erm_fact_and_forecast (flag_status='Current', latest "
                 f"update_month={stats['snapshot']}). Period groups show GIV, GIV iYA, "
                 f"Balance = SUM(balance), and Balance % of GIV; iYA compares the "
                 f"same period last FY (100 = flat). "
                 + _fx_note(currency, stats.get("country"), stats.get("rate")))
    headers = list(df.columns)
    rows = df.values.tolist()
    formats = {c: f for c, h in enumerate(headers, 1)
               if (f := _col_format(h)) is not None}
    _write_table(ws, 4, headers, rows, formats=formats,
                 total_row_idx=len(rows) - 1,
                 first_col_width=22)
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
    """Shared writer for outlook metric and base-plan tables."""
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
    kv("cNOS unit", meta.get("cnos_unit", meta.get("unit", "MM")))
    kv("Volume unit", meta.get("volume_unit", "MM"))
    kv("Unit", meta.get("cnos_unit", meta.get("unit", "MM")))
    kv("QTRkey", meta["qtr_key"])
    kv("Months (YYYYMM, gold)", ", ".join(meta["months_yyyymm"]))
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
                   currency: str = "LC", unit: str = "MM",
                   cnos_unit: str = None, volume_unit: str = "MM") -> tuple[str, dict]:
    """quarter = 'Q1'..'Q4'; period = 'H1' or 'H1+H2' (3b balance planning period);
    currency = 'LC'/'USD'/'EUR'; cnos_unit and volume_unit are 'MM' or 'M'.
    The legacy unit argument remains an alias for cnos_unit.
    Returns (data_pack_dir, manifest_stats)."""
    currency = currency.strip().upper()
    cnos_unit = (cnos_unit or unit).strip().upper()
    volume_unit = volume_unit.strip().upper()
    if cnos_unit not in UNITS or volume_unit not in UNITS:
        raise ValueError(f"cnos_unit and volume_unit must be one of {UNITS}")
    months_yyyymm, months_mmyyyy, qtr_label, qtr_key = quarter_months(fy, quarter)
    period_months, period = section_balance.period_months(fy, period)
    pack_dir = FACTORY_DIR / "data_packs" / f"{cust}_{qtr_key}"
    pack_dir.mkdir(parents=True, exist_ok=True)

    meta = {"customer": cust, "fy": fy, "quarter": quarter.upper(),
            "qtr_label": qtr_label, "qtr_key": qtr_key, "period": period,
            "currency": currency, "unit": cnos_unit,
            "cnos_unit": cnos_unit, "volume_unit": volume_unit,
            "months_yyyymm": months_yyyymm, "months_mmyyyy": months_mmyyyy,
            "run_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S")}

    sections = {}
    csv_frames = {}

    # -- section 1: H1, optional H2, and consolidated FY Sufficiency Outlook
    ya_fy = prev_fy(fy)
    fy_quarter_data = {
        q: quarter_months(fy, q)[:2] for q in QUARTERS
    }
    period_quarters = {"H1": ("Q1", "Q2"), "H2": ("Q3", "Q4"),
                       "FY": ("Q1", "Q2", "Q3", "Q4")}
    selected_suff_periods = ["H1"]
    if period == "H1+H2":
        selected_suff_periods.append("H2")
    selected_suff_periods.append("FY")

    all_fy_months = [month for quarter_name in period_quarters["FY"]
                     for month in fy_quarter_data[quarter_name][0]]
    all_fy_ya_months = [str(int(month) - 100) for month in all_fy_months]
    nos_all = section_outlook.load_nos(
        cust, {fy: all_fy_months, ya_fy: all_fy_ya_months})
    nos_all["month"] = nos_all["month"].astype(str)
    nos_all = nos_all[~nos_all["category"].isin(AGGREGATE_CATS)]

    sufficiency_periods = []
    sufficiency_warnings = []
    for label in selected_suff_periods:
        current_months = [month
                          for quarter_name in period_quarters[label]
                          for month in fy_quarter_data[quarter_name][0]]
        current_months_mmyyyy = [month
                                 for quarter_name in period_quarters[label]
                                 for month in fy_quarter_data[quarter_name][1]]
        prior_months = [str(int(month) - 100) for month in current_months]
        prior_months_mmyyyy = [f"{month[:2]}{int(month[2:]) - 1}"
                               for month in current_months_mmyyyy]
        current_frames = build_outlook_frames(cust, fy, current_months_mmyyyy)
        prior_frames = build_outlook_frames(cust, ya_fy, prior_months_mmyyyy,
                                            required=False)
        period_nos = nos_all[nos_all["month"].isin(current_months)]
        period_ya_nos = nos_all[nos_all["month"].isin(prior_months)]
        if prior_frames[3]["snapshot"] is None or period_ya_nos.empty:
            sufficiency_warnings.append(
                f"No YA data for {label} ({ya_fy}) - YA indexes may be empty.")
        sufficiency_periods.append(
            (label, current_frames, prior_frames, period_nos, period_ya_nos))

    with pyodbc.connect(CONN) as conn:
        country, rate, fx_note = fx_rate(conn, cust, currency)

    s1_warnings = []
    if fx_note:
        s1_warnings.append(fx_note)
    s1_warnings.extend(sufficiency_warnings)
    fy_sufficiency_frames = next(
        frames for label, frames, *_ in sufficiency_periods if label == "FY")
    fy_sufficiency_total = fy_sufficiency_frames[2]
    sections["01_SuffOutlook"] = {
        "source": "gold.erm_fact_and_forecast (flag_status='Current'; GIV = giv_lc, "
                  "SD = sd_front_lc + sd_back_lc, NOS = nos_with_other_sd; "
                  "Personal Care before trade terms)",
        "snapshot": f"max update_month {max(frames[3]['snapshot'] or 0 for _, frames, *_ in sufficiency_periods)}",
        "rows": sum(len(frames[0]) + 1 for _, frames, *_ in sufficiency_periods),
        "warnings": s1_warnings,
        "headline": {"giv": fy_sufficiency_total["giv"],
                 "sd_val": fy_sufficiency_total["sd_val"],
                 "sd_pct": fy_sufficiency_total["sd_val"] /
                 fy_sufficiency_total["giv"]
                 if fy_sufficiency_total["giv"] else 0.0},
        "_periods": sufficiency_periods,
        "_country": country, "_rate": rate,
    }

    # -- section 3b: H1, optional H2, and full-FY Sufficiency Balance groups.
    fiscal_quarters = section_balance.quarter_months_yyyymm(fy)
    balance_periods = [("H1", fiscal_quarters[0][1] + fiscal_quarters[1][1])]
    if period == "H1+H2":
        balance_periods.append(("H2", fiscal_quarters[2][1] + fiscal_quarters[3][1]))
    balance_periods.append(("FY", [month for _label, months in fiscal_quarters
                                    for month in months]))

    bal_frames, bal_stats_list = [], []
    for balance_label, balance_months in balance_periods:
        balance_df, balance_stats = section_balance.build(
            cust, fy, balance_months, balance_label, currency, cnos_unit)
        rename = {
            column: f"{balance_label} {column}"
            for column in balance_df.columns if column != "Category"
        }
        bal_frames.append(balance_df.rename(columns=rename).set_index("Category"))
        bal_stats_list.append(balance_stats)
    bal_df = pd.concat(bal_frames, axis=1).reset_index()
    bal_stats = {
        "rows": len(bal_df),
        "snapshot": max(stats["snapshot"] for stats in bal_stats_list),
        "warnings": list(dict.fromkeys(
            warning for stats in bal_stats_list for warning in stats["warnings"])),
        "rate": bal_stats_list[0]["rate"],
        "country": bal_stats_list[0]["country"],
        "currency": currency,
        "unit": unit,
    }
    sections["02_Balance"] = {
        "source": "gold.erm_fact_and_forecast (flag_status='Current')",
        "snapshot": f"max update_month {bal_stats['snapshot']}",
        "rows": bal_stats["rows"], "warnings": bal_stats["warnings"],
        "_df": bal_df, "_stats": bal_stats,
    }

    # -- section 3b hidden: customer balance by FY quarter
    bq_df, bq_stats = section_balance.build_by_quarter(
        cust, fy, currency, cnos_unit)
    sections["02_BalanceByQuarter"] = {
        "source": "gold.erm_fact_and_forecast (flag_status='Current')",
        "snapshot": f"max update_month {bq_stats['snapshot']}",
        "rows": bq_stats["rows"], "warnings": bq_stats["warnings"],
        "_df": bq_df, "_stats": bq_stats,
    }

    # -- section 2: cNOS outlook history
    oh_df, oh_stats = section_outlook.build_history(
        cust, fy, quarter, currency, cnos_unit, period=period,
        volume_unit=volume_unit)
    sections["03_OutlookHistory"] = {
        "source": "gold.erm_fact_and_forecast + gold.masterdata_exchange_rates",
        "snapshot": f"max update_month {oh_stats['snapshot']}",
        "rows": oh_stats["rows"], "warnings": oh_stats["warnings"],
        "_df": oh_df, "_stats": oh_stats,
    }
    # -- write Excel + CSVs
    xlsx_path = pack_dir / f"QBR_DataPack_{cust}_{qtr_key}.xlsx"
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    s1 = sections["01_SuffOutlook"]
    sufficiency_periods = s1.pop("_periods")
    country, rate = s1.pop("_country"), s1.pop("_rate")
    csv_frames["01_SuffOutlook"] = write_suff_outlook(
        wb, cust, fy, sufficiency_periods, currency, unit, country, rate)
    bal_stats = sections["02_Balance"].pop("_stats")
    csv_frames["02_Balance"] = write_balance(
        wb, cust, fy, period, sections["02_Balance"].pop("_df"), bal_stats, currency)
    bq_stats = sections["02_BalanceByQuarter"].pop("_stats")
    csv_frames["02_BalanceByQuarter"] = write_balance_by_quarter(
        wb, cust, fy, sections["02_BalanceByQuarter"].pop("_df"), bq_stats, currency)
    oh_stats = sections["03_OutlookHistory"].pop("_stats")
    csv_frames["03_OutlookHistory"] = write_outlook(
        wb, "03_OutlookHistory",
        f"{cust} - cNOS Outlook | last {len(oh_stats['quarters'])} quarters to {qtr_label} | {fy}",
        "Source: gold.erm_fact_and_forecast (nos_with_other_sd; Personal Care before "
        "trade terms), quarterly cNOS for "
        f"the {period} planning period ending {qtr_label}; quarter iYA covers the "
        f"latest {len(oh_stats['iya_quarters'])} quarters, with H1, H2, and FY iYA "
        "compared with the corresponding periods last FY.",
        sections["03_OutlookHistory"].pop("_df"), oh_stats, currency)
    volume_df = oh_stats.pop("volume_df")
    volume_measure = "MMSU" if volume_unit == "MM" else "MSU"
    csv_frames["03_OutlookVolume"] = write_outlook(
        wb, "03_OutlookVolume",
        f"{cust} - Volume Outlook | last {len(oh_stats['quarters'])} quarters to {qtr_label} | {fy}",
        f"Source: gold.erm_fact_and_forecast (msu, expressed as {volume_measure}); quarterly, "
        "H1, H2, and FY volume iYA compare with the corresponding periods last FY.",
        volume_df, oh_stats, currency)
    unos_df = oh_stats.pop("unos_df")
    csv_frames["03_OutlookUNOS"] = write_outlook(
        wb, "03_OutlookUNOS",
        f"{cust} - uNOS Outlook | last {len(oh_stats['quarters'])} quarters to {qtr_label} | {fy}",
        f"Source: gold.erm_fact_and_forecast; uNOS is cNOS in {currency} per SU. "
        "Quarterly, H1, H2, and FY iYA compare with the corresponding periods last FY.",
        unos_df, oh_stats, currency)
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
    p.add_argument("--fy", default=current_fiscal_year())
    p.add_argument("--quarter", default="Q1", help="Q1..Q4 (fiscal year Jul-Jun)")
    p.add_argument("--period", default="H1", choices=["H1", "H1+H2"],
                   help="3b balance planning period")
    p.add_argument("--currency", default="LC", choices=list(CURRENCIES))
    p.add_argument("--cnos-unit", "--unit", dest="cnos_unit", default="MM",
                   choices=list(UNITS), help="cNOS unit: MM = millions, M = thousands")
    p.add_argument("--volume-unit", default="MM", choices=list(UNITS),
                   help="Volume unit: MM = millions, M = thousands")
    p.add_argument("--list-customers", action="store_true")
    a = p.parse_args()
    if a.list_customers:
        print("\n".join(list_customers(a.fy)))
        return
    if not a.customer:
        p.error("--customer is required (or use --list-customers)")

    pack_dir, manifest = build_datapack(
        a.customer, a.fy, a.quarter, period=a.period, currency=a.currency,
        cnos_unit=a.cnos_unit, volume_unit=a.volume_unit)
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
