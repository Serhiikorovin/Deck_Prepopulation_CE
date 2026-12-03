# -*- coding: utf-8 -*-
"""QBR Deck Factory - section 2: cNOS Outlook (history + base plan).

Two tables from gold.erm_fact_and_forecast (latest 'Current' snapshot per
customer/month), gold.masterdata_cnos_targets and gold.masterdata_exchange_rates.
All NOS figures use nos_with_other_sd, shown in the selected currency/unit.

Currency / unit (chosen in the app, passed in as `currency` / `unit`):
  * currency: 'LC' (local currency, no conversion), 'USD' or 'EUR'.
    USD conversion uses the customer's country rate (LC per USD) from
    gold.masterdata_exchange_rates. EUR is derived via the USD cross-rate
    (LC per EUR = (LC per USD) / (EUR per USD)) - masterdata has no direct
    LC/EUR rate. If no EUR rate row exists, EUR builds fail with a clear error.
  * unit: 'M' (millions) or 'K' (thousands); uNOS is always per SU (no unit
    scaling) in the selected currency.

1) build_history(cust, fy, quarter, ...) - last 6 quarters ending at the
   review quarter, one row per category; the 'All' row is followed by the
   consolidated subtotal rows (Fabric Care / Home Care):
       Category | <Qlbl> cNOS <U> <CCY>  (x6, oldest -> review quarter)
                | cNOS iYA | cNOS FY <U> <CCY> | Volume MMSU | uNOS <CCY>/SU
   * cNOS iYA     = review-quarter cNOS / same quarter last FY * 100.
   * cNOS FY      = full FY (12 months, actual + forecast).
   * Volume MMSU  = FY SUM(msu) / 1000 (msu is stored in thousand units).
   * uNOS <CCY>/SU = cNOS FY / (FY SUM(msu) * 1000).

2) build_base_plan(cust, fy, quarter, ...) - P6M running rate vs base plan
   plus help needed vs cNOS target:
       Category | P6M cNOS <U> <CCY> | Monthly run-rate <U> <CCY> |
                  FY base plan <U> <CCY> | Run-rate vs plan <U> <CCY> |
                  Help needed <U> <CCY>
   * Actual months = FY months <= snapshot (max update_month of the Current
     snapshot); later FY months are forecast.
   * P6M = the 6 calendar months ending at the snapshot month (may cross into
     the previous FY; pulled from that FY's rows).
   * FY run-rate (internal) = actuals YTD + monthly run-rate x remaining-month
     count; Run-rate vs plan = FY run-rate - FY base plan.
   * FY base plan = actuals YTD + forecast (plan) for the remaining months.
   * Help needed = cNOS target FY - FY base plan, with cNOS target FY =
     SUM(trgt_abs) over the 4 FY quarters / gold.masterdata_cnos_targets.

Consolidated rows: Fabric Care = Laundry + Fabric Enhancers;
Home Care = Dish Care - ADW + Dish Care - HDW + Surface Care.
Ratios/indexes on consolidated and 'All' rows are recomputed from summed
components (never averaged).

Module API (assembler contract): each builder returns (df, stats) with
stats = {'rows': int, 'snapshot': max update_month used, 'warnings': [str]}.

CLI:
    python section_outlook.py --customer "Ahold CZ" --kind history
    python section_outlook.py --customer "Ahold CZ" --kind baseplan --currency EUR --unit K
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
        "Authentication=ActiveDirectoryIntegrated;"
        "TrustServerCertificate=yes;Encrypt=yes;")

CURRENCIES = ("LC", "USD", "EUR")
UNITS = ("M", "K")
UNIT_DIV = {"M": 1e6, "K": 1e3}

# Standard ERM category order (member categories only; consolidated subtotal
# rows Fabric Care / Home Care are appended after the 'All' row).
CATEGORY_ORDER = ["Air Care", "Baby Care", "Braun", "Dish Care - ADW", "Dish Care - HDW",
                  "Fabric Enhancers", "Fem Care", "Hair Care", "Laundry",
                  "Oral Care - Other", "Oral Care - POC", "Personal Care",
                  "Shave Care", "Surface Care"]
CONSOLIDATED = {                       # subtotal row -> member categories
    "Fabric Care": ["Laundry", "Fabric Enhancers"],
    "Home Care": ["Dish Care - ADW", "Dish Care - HDW", "Surface Care"],
}
# The fact table stores its own (empty/duplicate) aggregate rows; they are
# recomputed here as the consolidated rows above, so they are excluded.
AGGREGATE_CATS = {"PGP Fabric", "PGP Home"}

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
    Returns frame: category, month, nos, msu, update_month."""
    frames = []
    with pyodbc.connect(CONN) as conn:
        for fy, months in months_by_fy.items():
            if not months:
                continue
            mth_in = ",".join(str(int(m)) for m in months)
            df = pd.read_sql(f"""
WITH ranked AS (
  SELECT category, month, nos_with_other_sd AS nos, msu, update_month,
         ROW_NUMBER() OVER (PARTITION BY month, category
                            ORDER BY update_month DESC) rn
  FROM gold.erm_fact_and_forecast
  WHERE gameplan_customer=? AND fy=? AND month IN ({mth_in})
    AND flag_status='Current' AND update_month IS NOT NULL
)
SELECT category, month, nos, msu, update_month FROM ranked WHERE rn=1""",
                             conn, params=[cust, fy])
            frames.append(df)
    if not frames:
        return pd.DataFrame(columns=["category", "month", "nos", "msu", "update_month"])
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
    for c in ("nos", "msu"):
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
                  currency: str = "USD", unit: str = "M"):
    """Last-6-quarters history table. Raises ValueError when no data at all."""
    warnings = []
    window = quarter_window(fy, quarter, 6)
    months_by_fy = {}
    for wfy, _lbl, wm in window:
        months_by_fy.setdefault(wfy, []).extend(wm)
    # full current FY for FY columns + YA quarter for iYA
    cur_fy_months = [m for _f, _l, qm in fy_quarters(fy) for m in qm]
    months_by_fy.setdefault(fy, []).extend(cur_fy_months)
    ya_fy = prev_fy(window[-1][0])
    ya_q_months = [str(int(m) - 100) for m in window[-1][2]]
    months_by_fy.setdefault(ya_fy, []).extend(ya_q_months)

    fact = _load_fact(cust, months_by_fy)
    if fact.empty:
        raise ValueError(f"No gold.erm_fact_and_forecast rows for '{cust}' "
                         f"in the 6-quarter window ending {fy} {quarter}.")
    fact = _prep(fact)
    snapshot = int(fact["update_month"].max())

    with pyodbc.connect(CONN) as conn:
        country, rate, fx_note = fx_rate(conn, cust, currency)
    if fx_note:
        warnings.append(fx_note)

    cur_months = set(cur_fy_months)
    q_months = {lbl: set(qm) for _f, lbl, qm in window}
    ya_q_set = set(ya_q_months)

    def agg(mask_months):
        sub = fact[fact["month"].isin(mask_months)]
        return sub.groupby("category").agg(nos=("nos", "sum"), msu=("msu", "sum"))

    per_q = {lbl: agg(qm) for _f, lbl, qm in window}
    g_fy = agg(cur_months)
    g_ya = agg(ya_q_set)
    if g_ya.empty:
        warnings.append(f"No YA rows for the review quarter ({ya_fy}) - "
                        "cNOS iYA will be empty.")

    present = set(g_fy.index) | set().union(*[set(g.index) for g in per_q.values()])
    order = _member_order(present, warnings)

    mu = f"{unit} {currency}"
    cols = ["Category"] + [f"{lbl} cNOS {mu}" for _f, lbl, _m in window] + \
           ["cNOS iYA", f"cNOS FY {mu}", "Volume MMSU", f"uNOS {currency}/SU"]

    def row_for(cat):
        vals = []
        for lbl, g in per_q.items():
            nos = g.loc[cat, "nos"] if cat in g.index else 0.0
            vals.append(convert(nos, rate, unit))
        nos_fy = g_fy.loc[cat, "nos"] if cat in g_fy.index else 0.0
        msu_fy = g_fy.loc[cat, "msu"] if cat in g_fy.index else 0.0
        nos_ya = g_ya.loc[cat, "nos"] if (not g_ya.empty and cat in g_ya.index) else 0.0
        iya = per_q[window[-1][1]].loc[cat, "nos"] / nos_ya * 100 \
            if nos_ya and cat in per_q[window[-1][1]].index else pd.NA
        su = msu_fy * 1000.0
        unos = nos_fy / rate / su if su else pd.NA
        return [cat] + vals + [iya, convert(nos_fy, rate, unit),
                               msu_fy / 1000.0, unos]

    def total_row(name, members):
        if not members:
            return None
        base = [row_for(c) for c in members]
        sub = pd.DataFrame([r[1:] for r in base])
        q_sums = list(sub.iloc[:, :len(window)].sum())
        # recompute iYA/FY/uNOS from summed components
        nos_q = sum((per_q[window[-1][1]].loc[c, "nos"]
                     if c in per_q[window[-1][1]].index else 0.0) for c in members)
        nos_ya = sum((g_ya.loc[c, "nos"]
                      if (not g_ya.empty and c in g_ya.index) else 0.0) for c in members)
        iya = nos_q / nos_ya * 100 if nos_ya else pd.NA
        nos_fy = sum((g_fy.loc[c, "nos"] if c in g_fy.index else 0.0) for c in members)
        msu_fy = sum((g_fy.loc[c, "msu"] if c in g_fy.index else 0.0) for c in members)
        su = msu_fy * 1000.0
        unos = nos_fy / rate / su if su else pd.NA
        return [name] + q_sums + [iya, convert(nos_fy, rate, unit),
                                  msu_fy / 1000.0, unos]

    rows = _emit_rows(order, present, row_for, total_row)

    df = pd.DataFrame(rows, columns=cols)
    stats = {"rows": len(df), "snapshot": snapshot, "warnings": warnings,
             "rate": rate, "country": country, "currency": currency, "unit": unit}
    return df, stats


def _actual_split(fact, fy_months, snapshot):
    """Split FY months into actual (<= snapshot) and forecast (> snapshot)."""
    snap = str(snapshot)
    actual = [m for m in fy_months if m <= snap]
    forecast = [m for m in fy_months if m > snap]
    return actual, forecast


def build_base_plan(cust: str, fy: str, quarter: str,
                    currency: str = "USD", unit: str = "M"):
    """P6M run-rate vs base plan + help-needed table. Raises ValueError when
    no data."""
    warnings = []
    fy_months = [m for _f, _l, qm in fy_quarters(fy) for m in qm]

    # first pass to find the snapshot month
    fact0 = _load_fact(cust, {fy: fy_months})
    if fact0.empty:
        raise ValueError(f"No gold.erm_fact_and_forecast rows for '{cust}', {fy}.")
    fact0 = _prep(fact0)
    snapshot = int(fact0["update_month"].max())

    actual, forecast = _actual_split(fact0, fy_months, snapshot)
    if not forecast:
        warnings.append("No remaining forecast months in the FY - "
                        "run-rate and plan columns will match.")

    # P6M: 6 calendar months ending at the snapshot month (may cross FY)
    snap_y, snap_m = divmod(snapshot, 100)
    p6m = []
    y, m = snap_y, snap_m
    for _ in range(6):
        p6m.append(f"{y}{m:02d}")
        m -= 1
        if m == 0:
            y, m = y - 1, 12
    p6m = sorted(p6m)
    prev_months = [pm for pm in p6m if pm not in fy_months]
    months_by_fy = {fy: fy_months}
    if prev_months:
        months_by_fy[prev_fy(fy)] = prev_months
    fact = _prep(_load_fact(cust, months_by_fy))
    if prev_months:
        have_prev = set(fact["month"]) & set(prev_months)
        missing = [pm for pm in prev_months if pm not in have_prev]
        if missing:
            warnings.append(f"P6M months without data (counted as 0): {missing}")

    with pyodbc.connect(CONN) as conn:
        country, rate, fx_note = fx_rate(conn, cust, currency)
        tgt = pd.read_sql("""
SELECT category, SUM(trgt_abs) AS trgt_abs
FROM gold.masterdata_cnos_targets
WHERE gameplan_customer=? AND fy_short_name=?
GROUP BY category""", conn, params=[cust, fy])
    if fx_note:
        warnings.append(fx_note)
    if tgt.empty:
        warnings.append(f"No cNOS targets for '{cust}', {fy} - "
                        "Help needed column will be empty.")
        tgt = pd.DataFrame(columns=["category", "trgt_abs"])
    tgt = tgt.set_index("category")

    def agg(months):
        sub = fact[fact["month"].isin(set(months))]
        return sub.groupby("category").agg(nos=("nos", "sum"), msu=("msu", "sum"))

    g_act, g_fc, g_p6m = agg(actual), agg(forecast), agg(p6m)
    present = set(fact["category"])
    order = _member_order(present, warnings)

    mu = f"{unit} {currency}"
    cols = ["Category", f"P6M cNOS {mu}", f"Monthly run-rate {mu}",
            f"FY base plan {mu}", f"Run-rate vs plan {mu}", f"Help needed {mu}"]
    n_rem = len(forecast)

    def row_for(cat):
        act = g_act.loc[cat, "nos"] if cat in g_act.index else 0.0
        fc = g_fc.loc[cat, "nos"] if cat in g_fc.index else 0.0
        p6 = g_p6m.loc[cat, "nos"] if cat in g_p6m.index else 0.0
        rr = p6 / 6.0
        fy_rr = act + rr * n_rem        # internal: FY run-rate
        fy_plan = act + fc
        trgt_lc = tgt.loc[cat, "trgt_abs"] if cat in tgt.index else 0.0
        help_v = convert(trgt_lc - fy_plan, rate, unit) if cat in tgt.index else pd.NA
        return [cat, convert(p6, rate, unit), convert(rr, rate, unit),
                convert(fy_plan, rate, unit), convert(fy_rr - fy_plan, rate, unit),
                help_v]

    def total_row(name, members):
        """All value columns summed from members; Help needed recomputed as
        SUM(member targets) - SUM(member plans)."""
        if not members:
            return None
        base = [row_for(c) for c in members]
        sub = pd.DataFrame([r[1:] for r in base])
        trgt_lc = sum((tgt.loc[m, "trgt_abs"] if m in tgt.index else 0.0)
                      for m in members)
        has_t = any(m in tgt.index for m in members)
        plan = sub.iloc[:, 2].sum()                 # FY base plan column
        help_v = convert(trgt_lc, rate, unit) - plan if has_t else pd.NA
        return [name] + list(sub.iloc[:, :4].sum()) + [help_v]

    rows = _emit_rows(order, present, row_for, total_row)

    df = pd.DataFrame(rows, columns=cols)
    stats = {"rows": len(df), "snapshot": snapshot, "warnings": warnings,
             "rate": rate, "country": country, "currency": currency, "unit": unit,
             "actual_months": actual, "forecast_months": forecast, "p6m": p6m}
    return df, stats


def main():
    p = argparse.ArgumentParser(description="Section 2 - cNOS Outlook tables.")
    p.add_argument("--customer", required=True)
    p.add_argument("--fy", default="FY26/27")
    p.add_argument("--quarter", default="Q1")
    p.add_argument("--kind", choices=["history", "baseplan"], default="history")
    p.add_argument("--currency", default="USD", choices=list(CURRENCIES))
    p.add_argument("--unit", default="M", choices=list(UNITS))
    a = p.parse_args()
    fn = {"history": build_history, "baseplan": build_base_plan}[a.kind]
    try:
        df, stats = fn(a.customer, a.fy, a.quarter, a.currency, a.unit)
    except ValueError as e:
        sys.exit(f"ERROR: {e}")
    show = df.copy()
    money_re = re.compile(r"\b[MK] (LC|USD|EUR)\b")
    for c in show.columns:
        if money_re.search(c) or "MMSU" in c or "/SU" in c:
            show[c] = show[c].map(lambda v: f"{v:,.1f}" if pd.notna(v) else "n/a")
        elif "iYA" in c:
            show[c] = show[c].map(lambda v: f"{v:,.0f}" if pd.notna(v) else "n/a")
    print(f"Customer {a.customer} - Outlook {a.kind} | {a.fy} {a.quarter} "
          f"(snapshot update_month={stats['snapshot']}, FX {stats.get('country')}: "
          f"1 {a.currency} = {stats.get('rate'):.4f} LC)")
    print(show.to_string(index=False))
    for w in stats["warnings"]:
        print(f"WARNING: {w}")


if __name__ == "__main__":
    main()
