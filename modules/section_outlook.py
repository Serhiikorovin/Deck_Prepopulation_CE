# -*- coding: utf-8 -*-
"""QBR Deck Factory - section 2: Outlook metrics (cNOS, volume, uNOS).

Two tables from gold.erm_fact_and_forecast (latest 'Current' snapshot per
customer/month) and gold.masterdata_exchange_rates.
All NOS figures use nos_with_other_sd (Personal Care: before trade terms, see
NOS_SQL), shown in the selected currency/unit.

Currency / unit (chosen in the app, passed in as `currency` / `unit`):
  * currency: 'LC' (local currency, no conversion), 'USD' or 'EUR'.
    USD conversion uses the customer's country rate (LC per USD) from
    gold.masterdata_exchange_rates. EUR is derived via the USD cross-rate
    (LC per EUR = (LC per USD) / (EUR per USD)) - masterdata has no direct
    LC/EUR rate. If no EUR rate row exists, EUR builds fail with a clear error.
    * cNOS unit: 'MM' (millions) or 'M' (thousands); volume independently uses
        MMSU (millions) for 'MM' or MSU (thousands) for 'M'. uNOS is always per SU.

1) build_history(cust, fy, quarter, ...) - H1/H2/FY GIV and NOS, each with
    year-ago indexes. The companion volume and uNOS tables retain recent
    quarterly history and quarter/H1/H2/FY indexes.

Consolidated rows: Fabric Care = Laundry + Fabric Enhancers;
Home Care = Dish Care - ADW + Dish Care - HDW + Surface Care.
Ratios/indexes on consolidated and 'All' rows are recomputed from summed
components (never averaged).

Module API (assembler contract): each builder returns (df, stats) with
stats = {'rows': int, 'snapshot': max update_month used, 'warnings': [str]}.

CLI:
    python section_outlook.py --customer "Ahold CZ" --period H1+H2
    python section_outlook.py --customer "Ahold CZ" --cnos-unit M --volume-unit MM
"""
import argparse
import re
import sys

import pandas as pd
import pyodbc

sys.stdout.reconfigure(encoding="utf-8", errors="replace")

CONN = ("Driver={ODBC Driver 18 for SQL Server};"
        "Server=sqldb-kiwibirdna-ce.database.windows.net;"
        "Database=gameplannadb;"
        "Authentication=ActiveDirectoryInteractive;"
        "TrustServerCertificate=yes;Encrypt=yes;")

CURRENCIES = ("LC", "USD", "EUR")
UNITS = ("MM", "M")                  # millions / thousands
UNIT_DIV = {"MM": 1e6, "M": 1e3}

# Standard ERM category order (member categories only; consolidated subtotal
# rows Fabric Care / Home Care are appended after the 'All' row).
CATEGORY_ORDER = ["Laundry", "Fabric Enhancers", "Dish Care - ADW", "Dish Care - HDW", "Air Care",
                  "Surface Care", "Baby Care", "Fem Care", "Hair Care",
                  "Personal Care", "Oral Care - Other", "Oral Care - POC",
                  "Shave Care", "Braun"]
CONSOLIDATED = {                       # subtotal row -> member categories
    "Fabric Care": ["Laundry", "Fabric Enhancers"],
    "Home Care": ["Dish Care - ADW", "Dish Care - HDW", "Air Care", "Surface Care"],
}
# The fact table stores its own (empty/duplicate) aggregate rows; they are
# recomputed here as the consolidated rows above, so they are excluded.
AGGREGATE_CATS = {"PGP Fabric", "PGP Home"}

# cNOS as in the cNOS dashboard: Personal Care is reported before trade terms.
NOS_SQL = ("CASE WHEN category='Personal Care' "
           "THEN nos_with_other_sd + giv_lc*ISNULL(trade_terms_pct, 0) "
           "ELSE nos_with_other_sd END")

_QUARTERS = [("JAS", (7, 8, 9), True), ("OND", (10, 11, 12), True),
             ("JFM", (1, 2, 3), False), ("AMJ", (4, 5, 6), False)]
def _fy_years(fy: str):
    return 2000 + int(fy[2:4]), 2000 + int(fy[5:7])


def prev_fy(fy: str) -> str:
    """'FY26/27' -> 'FY25/26'."""
    a, b = fy[2:].split("/")
    return f"FY{int(a) - 1}/{int(b) - 1}"


def fy_quarters(fy: str):
    """-> [(fy, qlabel, [yyyymm x3])] in fiscal order."""
    y1, y2 = _fy_years(fy)
    return [(fy, f"{abbr} {str(y1 if first else y2)[2:]}",
             [f"{y1 if first else y2}{m:02d}" for m in months])
            for abbr, months, first in _QUARTERS]


def quarter_window(fy: str, quarter: str, n: int = 6):
    """-> last n quarters (oldest first) ending at (fy, quarter='Q1'..'Q4'),
    each as (fy, qlabel, [yyyymm x3])."""
    q_idx = int(quarter.strip().upper()[1]) - 1          # 0..3
    seq = fy_quarters(prev_fy(prev_fy(fy))) + fy_quarters(prev_fy(fy)) \
        + fy_quarters(fy)                                # 12 quarters
    end = 8 + q_idx
    return seq[end - (n - 1): end + 1]


def _load_fact(cust, months_by_fy):
    """Latest-Current-snapshot fact rows. months_by_fy: {fy: [yyyymm]}.
    Returns frame: category, month, giv, nos, msu, update_month."""
    frames = []
    with pyodbc.connect(CONN) as conn:
        for fy, months in months_by_fy.items():
            if not months:
                continue
            mth_in = ",".join(str(int(m)) for m in months)
            df = pd.read_sql(f"""
WITH ranked AS (
    SELECT category, month, giv_lc AS giv, {NOS_SQL} AS nos, msu, update_month,
         ROW_NUMBER() OVER (PARTITION BY month, category
                            ORDER BY update_month DESC) rn
  FROM gold.erm_fact_and_forecast
  WHERE gameplan_customer=? AND fy=? AND month IN ({mth_in})
    AND flag_status='Current' AND update_month IS NOT NULL
)
SELECT category, month, giv, nos, msu, update_month FROM ranked WHERE rn=1""",
                             conn, params=[cust, fy])
            frames.append(df)
    if not frames:
        return pd.DataFrame(columns=["category", "month", "giv", "nos", "msu",
                         "update_month"])
    return pd.concat(frames, ignore_index=True)


def load_nos(cust, months_by_fy):
    """(category, month, nos) latest-Current-snapshot rows - NOS source for the
    sufficiency outlook table (section 1) in datapack.py."""
    fact = _prep(_load_fact(cust, months_by_fy))
    return fact[["category", "month", "nos"]]


def _usd_rate(conn, cust):
    """LC per USD for the customer's country (gold.masterdata_exchange_rates)."""
    row = conn.cursor().execute("""
SELECT TOP 1 f.country FROM gold.erm_fact_and_forecast f
WHERE f.gameplan_customer=? AND f.country IS NOT NULL""", cust).fetchone()
    if not row:
        raise ValueError(f"Cannot resolve country for '{cust}' "
                         "(no rows in gold.erm_fact_and_forecast).")
    country = row[0]
    fx_row = conn.cursor().execute("""
SELECT TOP 1 fx, current_fx FROM gold.masterdata_exchange_rates
WHERE short=? OR country=(SELECT TOP 1 country FROM gold.masterdata_customer
                          WHERE gameplan_customer=?)""", country, cust).fetchone()
    if not fx_row:
        raise ValueError(f"No FX rate for country '{country}' "
                         "(gold.masterdata_exchange_rates).")
    rate = fx_row[0] or fx_row[1]
    return country, float(rate)


def _eur_per_usd(conn):
    """EUR per USD from gold.masterdata_exchange_rates (any EUR row), else None."""
    row = conn.cursor().execute("""
SELECT TOP 1 fx, current_fx FROM gold.masterdata_exchange_rates
WHERE currency='EUR' AND (fx IS NOT NULL OR current_fx IS NOT NULL)""").fetchone()
    if not row:
        return None
    return float(row[0] or row[1])


def fx_rate(conn, cust, currency: str = "USD"):
    """-> (country, rate, note) where rate = LC per <currency> (divisor for LC
    values). LC: rate 1.0. USD: country rate (LC per USD). EUR: derived via
    the USD cross-rate (no direct LC/EUR rate in masterdata)."""
    ccy = (currency or "USD").strip().upper()
    if ccy not in CURRENCIES:
        raise ValueError(f"currency must be one of {CURRENCIES}, got '{currency}'")
    if ccy == "LC":
        # still resolve the country for manifest/traceability purposes
        row = conn.cursor().execute("""
SELECT TOP 1 f.country FROM gold.erm_fact_and_forecast f
WHERE f.gameplan_customer=? AND f.country IS NOT NULL""", cust).fetchone()
        if not row:
            raise ValueError(f"Cannot resolve country for '{cust}' "
                             "(no rows in gold.erm_fact_and_forecast).")
        return row[0], 1.0, None
    country, usd = _usd_rate(conn, cust)
    if ccy == "USD":
        return country, usd, None
    eur = _eur_per_usd(conn)
    if not eur:
        raise ValueError(
            "No EUR rate in gold.masterdata_exchange_rates - cannot derive the "
            "LC/EUR cross-rate. Pick LC or USD instead.")
    return country, usd / eur, \
        f"EUR derived via USD cross-rate ({usd:.4f} LC/USD / {eur:.4f} EUR/USD)"


def convert(lc, rate, unit: str):
    """LC value -> selected currency/unit. rate = LC per currency unit."""
    return lc / rate / UNIT_DIV[unit]


def _prep(fact):
    fact = fact.copy()
    for c in ("giv", "nos", "msu"):
        fact[c] = pd.to_numeric(fact[c], errors="coerce").fillna(0.0)
    fact["month"] = fact["month"].astype(str)
    return fact


def _member_order(present, warnings):
    """Ordered member categories (no consolidated/aggregate rows)."""
    present = set(present) - AGGREGATE_CATS - set(CONSOLIDATED)
    extra = [c for c in present if c not in CATEGORY_ORDER]
    if extra:
        warnings.append(f"Categories not in standard order appended at end: {extra}")
    return [c for c in CATEGORY_ORDER if c in present] + extra


def _emit_rows(order, present, row_for, total_row):
    """Member rows inline, then 'All', then consolidated subtotals below it."""
    rows = [row_for(cat) for cat in order]
    r = total_row("All", order)
    if r:
        rows.append(r)
    for name, members in CONSOLIDATED.items():
        have = [m for m in members if m in present]
        if have:
            r = total_row(name, have)
            if r:
                rows.append(r)
    return rows


def build_history(cust: str, fy: str, quarter: str,
                  currency: str = "USD", unit: str = "MM",
                  period: str = "H1", volume_unit: str = "MM"):
    """H1/H2/FY GIV and NOS values with year-ago indexes, plus history companions."""
    warnings = []
    period = (period or "H1").strip().upper().replace(" ", "")
    if period not in ("H1", "H1+H2"):
        raise ValueError(f"period must be 'H1' or 'H1+H2', got '{period}'")
    volume_unit = (volume_unit or "MM").strip().upper()
    if volume_unit not in UNITS:
        raise ValueError(f"volume_unit must be one of {UNITS}, got '{volume_unit}'")
    quarter_count = 4 if period == "H1" else 6
    window = quarter_window(fy, quarter, quarter_count)
    months_by_fy = {}
    for wfy, _lbl, wm in window:
        months_by_fy.setdefault(wfy, []).extend(wm)
    # Load both fiscal years for quarter, half-year, and full-year comparisons.
    cur_fy_months = [m for _f, _l, qm in fy_quarters(fy) for m in qm]
    months_by_fy.setdefault(fy, []).extend(cur_fy_months)
    ya_fy = prev_fy(fy)
    ya_fy_months = [str(int(month) - 100) for month in cur_fy_months]
    months_by_fy.setdefault(ya_fy, []).extend(ya_fy_months)
    iya_count = 2 if period == "H1" else 4
    iya_window = window[-iya_count:]
    ya_months_by_label = {}
    for wfy, label, quarter_months in iya_window:
        ya_months = [str(int(month) - 100) for month in quarter_months]
        ya_months_by_label[label] = ya_months
        months_by_fy.setdefault(prev_fy(wfy), []).extend(ya_months)

    fact = _load_fact(cust, months_by_fy)
    if fact.empty:
        raise ValueError(f"No gold.erm_fact_and_forecast rows for '{cust}' "
                 f"in the history window ending {fy} {quarter}.")
    fact = _prep(fact)
    snapshot = int(fact["update_month"].max())

    with pyodbc.connect(CONN) as conn:
        country, rate, fx_note = fx_rate(conn, cust, currency)
    if fx_note:
        warnings.append(fx_note)

    cur_months = set(cur_fy_months)
    prior_fy_months = set(ya_fy_months)

    def agg(mask_months):
        sub = fact[fact["month"].isin(mask_months)]
        return sub.groupby("category").agg(
            giv=("giv", "sum"), nos=("nos", "sum"), msu=("msu", "sum"))

    per_q = {label: agg(set(months)) for _wfy, label, months in window}
    per_q_ya = {label: agg(set(months))
                for label, months in ya_months_by_label.items()}
    g_fy = agg(cur_months)
    g_fy_ya = agg(prior_fy_months)
    fy_quarter_months = [quarter[2] for quarter in fy_quarters(fy)]
    h1_months = set(fy_quarter_months[0] + fy_quarter_months[1])
    h2_months = set(fy_quarter_months[2] + fy_quarter_months[3])
    h1_ya_months = {str(int(month) - 100) for month in h1_months}
    h2_ya_months = {str(int(month) - 100) for month in h2_months}
    g_h1, g_h2 = agg(h1_months), agg(h2_months)
    g_h1_ya, g_h2_ya = agg(h1_ya_months), agg(h2_ya_months)
    for label, ya_data in per_q_ya.items():
        if ya_data.empty:
            warnings.append(f"No YA rows for {label} - outlook iYA will be empty.")
    if g_fy_ya.empty:
        warnings.append(f"No prior-FY rows for {ya_fy} - FY iYA will be empty.")

    present = set(g_fy.index) | set().union(*[set(g.index) for g in per_q.values()])
    order = _member_order(present, warnings)

    mu = f"{unit} {currency}"
    recent_iya_labels = set(ya_months_by_label)

    def order_history_columns(frame, h1_label, h2_label, fy_label, fy_iya_label):
        quarter_labels = [label for _wfy, label, _months in window]
        quarter_iya_labels = [f"{label} iYA" for label in quarter_labels
                              if label in recent_iya_labels]
        columns = (['Category'] + quarter_labels + quarter_iya_labels
                   + [h1_label, h2_label, "H1 iYA", "H2 iYA", fy_label,
                      fy_iya_label])
        return frame[columns]

    def index_value(current, prior, members, metric="nos"):
        current_total = sum((current.loc[member, metric]
                             if member in current.index else 0.0) for member in members)
        prior_total = sum((prior.loc[member, metric]
                           if member in prior.index else 0.0) for member in members)
        return current_total / prior_total * 100 if prior_total else pd.NA

    def metric_total(frame, members, metric):
        return sum((frame.loc[member, metric]
                    if member in frame.index else 0.0) for member in members)

    def row_for(cat):
        members = [cat]
        return [
            cat,
            convert(metric_total(g_h1, members, "giv"), rate, unit),
            convert(metric_total(g_h2, members, "giv"), rate, unit),
            convert(metric_total(g_fy, members, "giv"), rate, unit),
            index_value(g_h1, g_h1_ya, members, "giv"),
            index_value(g_h2, g_h2_ya, members, "giv"),
            index_value(g_fy, g_fy_ya, members, "giv"),
            convert(metric_total(g_h1, members, "nos"), rate, unit),
            convert(metric_total(g_h2, members, "nos"), rate, unit),
            convert(metric_total(g_fy, members, "nos"), rate, unit),
            index_value(g_h1, g_h1_ya, members),
            index_value(g_h2, g_h2_ya, members),
            index_value(g_fy, g_fy_ya, members),
            "", "",
        ]

    def total_row(name, members):
        if not members:
            return None
        return [
            name,
            convert(metric_total(g_h1, members, "giv"), rate, unit),
            convert(metric_total(g_h2, members, "giv"), rate, unit),
            convert(metric_total(g_fy, members, "giv"), rate, unit),
            index_value(g_h1, g_h1_ya, members, "giv"),
            index_value(g_h2, g_h2_ya, members, "giv"),
            index_value(g_fy, g_fy_ya, members, "giv"),
            convert(metric_total(g_h1, members, "nos"), rate, unit),
            convert(metric_total(g_h2, members, "nos"), rate, unit),
            convert(metric_total(g_fy, members, "nos"), rate, unit),
            index_value(g_h1, g_h1_ya, members),
            index_value(g_h2, g_h2_ya, members),
            index_value(g_fy, g_fy_ya, members),
            "", "",
        ]

    rows = _emit_rows(order, present, row_for, total_row)

    df = pd.DataFrame(rows, columns=[
        "Category", f"GIV H1 {mu}", f"GIV H2 {mu}", f"GIV FY {mu}",
        "GIV H1 iYA", "GIV H2 iYA", "GIV FY iYA",
        f"NOS H1 {mu}", f"NOS H2 {mu}", f"NOS FY {mu}",
        "NOS H1 iYA", "NOS H2 iYA", "NOS FY iYA",
        "NOS vs TGT (abs)", "NOS vs TGT (ix)",
    ])

    def metric_value(frame, members, metric):
        if metric == "volume":
            amount = sum((frame.loc[member, "msu"]
                          if member in frame.index else 0.0) for member in members)
            return amount / (1000.0 if volume_unit == "MM" else 1.0)
        nos = sum((frame.loc[member, "nos"]
                   if member in frame.index else 0.0) for member in members)
        msu = sum((frame.loc[member, "msu"]
                   if member in frame.index else 0.0) for member in members)
        return nos / rate / (msu * 1000.0) if msu else pd.NA

    def metric_index(current, prior, members, metric):
        current_value = metric_value(current, members, metric)
        prior_value = metric_value(prior, members, metric)
        return current_value / prior_value * 100 \
            if pd.notna(prior_value) and prior_value else pd.NA

    def make_metric_frame(metric):
        if metric == "volume":
            volume_measure = "MMSU" if volume_unit == "MM" else "MSU"
            h1_label = f"H1 Volume {volume_measure}"
            h2_label = f"H2 Volume {volume_measure}"
            fy_label = f"FY Volume {volume_measure}"
        else:
            h1_label = f"H1 uNOS {currency}/SU"
            h2_label = f"H2 uNOS {currency}/SU"
            fy_label = f"FY uNOS {currency}/SU"
        metric_cols = ["Category"]
        for _wfy, label, _months in window:
            metric_cols.append(label)
            if label in recent_iya_labels:
                metric_cols.append(f"{label} iYA")
        metric_cols.extend([h1_label, "H1 iYA", h2_label, "H2 iYA",
                            fy_label, "FY iYA"])

        def metric_row(category):
            member = [category]
            values = []
            for _wfy, label, _months in window:
                values.append(metric_value(per_q[label], member, metric))
                if label in recent_iya_labels:
                    values.append(metric_index(per_q[label], per_q_ya[label],
                                               member, metric))
            values.extend([
                metric_value(g_h1, member, metric),
                metric_index(g_h1, g_h1_ya, member, metric),
                metric_value(g_h2, member, metric),
                metric_index(g_h2, g_h2_ya, member, metric),
                metric_value(g_fy, member, metric),
                metric_index(g_fy, g_fy_ya, member, metric),
            ])
            return [category] + values

        def metric_total(name, members):
            values = []
            for _wfy, label, _months in window:
                values.append(metric_value(per_q[label], members, metric))
                if label in recent_iya_labels:
                    values.append(metric_index(per_q[label], per_q_ya[label],
                                               members, metric))
            values.extend([
                metric_value(g_h1, members, metric),
                metric_index(g_h1, g_h1_ya, members, metric),
                metric_value(g_h2, members, metric),
                metric_index(g_h2, g_h2_ya, members, metric),
                metric_value(g_fy, members, metric),
                metric_index(g_fy, g_fy_ya, members, metric),
            ])
            return [name] + values

        metric_rows = _emit_rows(order, present, metric_row, metric_total)
        return order_history_columns(
            pd.DataFrame(metric_rows, columns=metric_cols), h1_label, h2_label,
            fy_label, "FY iYA")

    volume_df = make_metric_frame("volume")
    unos_df = make_metric_frame("unos")
    stats = {"rows": len(df), "snapshot": snapshot, "warnings": warnings,
             "rate": rate, "country": country, "currency": currency, "unit": unit,
             "quarters": [label for _wfy, label, _months in window],
             "iya_quarters": [label for _wfy, label, _months in iya_window],
             "period": period, "volume_unit": volume_unit,
             "volume_df": volume_df, "unos_df": unos_df}
    return df, stats


def main():
    p = argparse.ArgumentParser(description="Section 2 - cNOS Outlook tables.")
    p.add_argument("--customer", required=True)
    p.add_argument("--fy", default="FY26/27")
    p.add_argument("--quarter", default="Q1")
    p.add_argument("--period", default="H1", choices=["H1", "H1+H2"])
    p.add_argument("--currency", default="USD", choices=list(CURRENCIES))
    p.add_argument("--cnos-unit", "--unit", dest="cnos_unit", default="MM",
                   choices=list(UNITS))
    p.add_argument("--volume-unit", default="MM", choices=list(UNITS))
    a = p.parse_args()
    try:
        df, stats = build_history(a.customer, a.fy, a.quarter, a.currency,
                                  a.cnos_unit, period=a.period,
                                  volume_unit=a.volume_unit)
    except ValueError as e:
        sys.exit(f"ERROR: {e}")
    show = df.copy()
    money_re = re.compile(r"\b(?:MM?|K) (LC|USD|EUR)\b")
    for c in show.columns:
        if money_re.search(c) or "MSU" in c or "/SU" in c:
            show[c] = show[c].map(lambda v: f"{v:,.1f}" if pd.notna(v) else "n/a")
        elif "iYA" in c:
            show[c] = show[c].map(lambda v: f"{v:,.0f}" if pd.notna(v) else "n/a")
    print(f"Customer {a.customer} - Outlook history | {a.fy} {a.quarter} "
          f"(snapshot update_month={stats['snapshot']}, FX {stats.get('country')}: "
          f"1 {a.currency} = {stats.get('rate'):.4f} LC; cNOS unit={a.cnos_unit}; "
          f"volume unit={a.volume_unit})")
    print(show.to_string(index=False))
    for w in stats["warnings"]:
        print(f"WARNING: {w}")


if __name__ == "__main__":
    main()
