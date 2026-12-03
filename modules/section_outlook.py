# -*- coding: utf-8 -*-
"""QBR Deck Factory - section 2: cNOS Outlook (history + forward plan).

Three tables from gold.erm_fact_and_forecast (latest 'Current' snapshot per
customer/month), gold.masterdata_cnos_targets and gold.masterdata_exchange_rates.
All NOS figures use nos_with_other_sd converted to USD $MM via the customer's
country FX rate (LC per USD).

1) build_history(cust, fy, quarter) - last 5 quarters ending at the review
   quarter, one row per category (+ Fabric Care / Home Care consolidated
   subtotals + 'All'):
       Category | <Qlbl> cNOS $MM  (x5, oldest -> review quarter)
                | cNOS iYA | cNOS FY $MM | Volume MMSU | uNOS $/SU
   * cNOS iYA      = review-quarter cNOS / same quarter last FY * 100.
   * cNOS FY $MM   = full FY (12 months, actual + forecast).
   * Volume MMSU   = FY SUM(msu) / 1000 (msu is stored in thousand units).
   * uNOS $/SU     = cNOS FY $ / (FY SUM(msu) * 1000).

2) build_base_plan(cust, fy, quarter) - P6M running rate vs base plan:
       Category | P6M cNOS $MM | Monthly run-rate $MM | Remaining plan $MM |
                  FY run-rate $MM | FY base plan $MM | Run-rate vs plan $MM
   * Actual months = FY months <= snapshot (max update_month of the Current
     snapshot); later FY months are forecast.
   * P6M = the 6 calendar months ending at the snapshot month (may cross into
     the previous FY; pulled from that FY's rows).
   * FY run-rate = actuals YTD + monthly run-rate x remaining-month count.
   * FY base plan = actuals YTD + forecast (plan) for the remaining months.

3) build_stretch(cust, fy, quarter) - stretch scenario / help needed:
       Category | FY base plan $MM | cNOS target FY $MM | Help needed $MM |
                  uNOS plan $/SU | uNOS target $/SU | uNOS gap $/SU
   * cNOS target FY = SUM(trgt_abs) over the 4 FY quarters /
     gold.masterdata_cnos_targets, converted to $MM.
   * Help needed = target - plan (positive = gap to close).
   * uNOS target $/SU = FY target $ / FY plan SU.

Consolidated rows: Fabric Care = Laundry + Fabric Enhancers;
Home Care = Dish Care - ADW + Dish Care - HDW + Surface Care.
Ratios/indexes on consolidated and 'All' rows are recomputed from summed
components (never averaged).

Module API (assembler contract): each builder returns (df, stats) with
stats = {'rows': int, 'snapshot': max update_month used, 'warnings': [str]}.

CLI:
    python section_outlook.py --customer "Ahold CZ" --kind history
    python section_outlook.py --customer "Ahold CZ" --kind baseplan
    python section_outlook.py --customer "Ahold CZ" --kind stretch
"""
import argparse
import sys

import pandas as pd
import pyodbc

sys.stdout.reconfigure(encoding="utf-8", errors="replace")

CONN = ("Driver={ODBC Driver 18 for SQL Server};"
        "Server=sqldb-kiwibirdna-ce.database.windows.net;"
        "Database=gameplannadb;"
        "Authentication=ActiveDirectoryIntegrated;"
        "TrustServerCertificate=yes;Encrypt=yes;")

# Standard ERM category order, with consolidated subtotal insertion points.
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
# display order: member categories, subtotal right after its last member
ROW_ORDER = ["Air Care", "Baby Care", "Braun",
             "Dish Care - ADW", "Dish Care - HDW",
             "Fabric Enhancers", "Fem Care", "Hair Care",
             "Laundry", "Fabric Care",
             "Oral Care - Other", "Oral Care - POC", "Personal Care",
             "Shave Care", "Surface Care", "Home Care"]

_QUARTERS = [("JAS", (7, 8, 9), True), ("OND", (10, 11, 12), True),
             ("JFM", (1, 2, 3), False), ("AMJ", (4, 5, 6), False)]


def _fy_years(fy: str):
    return 2000 + int(fy[2:4]), 2000 + int(fy[5:7])


def _prev_fy(fy: str) -> str:
    a, b = fy[2:].split("/")
    return f"FY{int(a) - 1}/{int(b) - 1}"


def fy_quarters(fy: str):
    """-> [(fy, qlabel, [yyyymm x3])] in fiscal order."""
    y1, y2 = _fy_years(fy)
    return [(fy, f"{abbr} {str(y1 if first else y2)[2:]}",
             [f"{y1 if first else y2}{m:02d}" for m in months])
            for abbr, months, first in _QUARTERS]


def quarter_window(fy: str, quarter: str, n: int = 5):
    """-> last n quarters (oldest first) ending at (fy, quarter='Q1'..'Q4'),
    each as (fy, qlabel, [yyyymm x3])."""
    q_idx = int(quarter.strip().upper()[1]) - 1          # 0..3
    seq = fy_quarters(_prev_fy(fy)) + fy_quarters(fy)    # 8 quarters
    end = 4 + q_idx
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


def _fx_rate(conn, cust):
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


def _to_usd_mm(lc, fx):
    return lc / fx / 1e6


def _prep(fact):
    fact = fact.copy()
    for c in ("nos", "msu"):
        fact[c] = pd.to_numeric(fact[c], errors="coerce").fillna(0.0)
    fact["month"] = fact["month"].astype(str)
    return fact


def _ordered_index(present, warnings):
    """ROW_ORDER + any unexpected categories appended; consolidated rows that
    have no members with data are dropped."""
    present = set(present) - AGGREGATE_CATS
    extra = [c for c in present if c not in CATEGORY_ORDER]
    if extra:
        warnings.append(f"Categories not in standard order appended at end: {extra}")
    order = [c for c in ROW_ORDER
             if c in present or c in CATEGORY_ORDER or c in CONSOLIDATED] + extra
    for name, members in CONSOLIDATED.items():
        if name in order and not any(m in present for m in members):
            order.remove(name)
    return order


def build_history(cust: str, fy: str, quarter: str):
    """Last-5-quarters history table. Raises ValueError when no data at all."""
    warnings = []
    window = quarter_window(fy, quarter, 5)
    months_by_fy = {}
    for wfy, _lbl, wm in window:
        months_by_fy.setdefault(wfy, []).extend(wm)
    # full current FY for FY columns + YA quarter for iYA
    cur_fy_months = [m for _f, _l, qm in fy_quarters(fy) for m in qm]
    months_by_fy.setdefault(fy, []).extend(cur_fy_months)
    ya_fy = _prev_fy(window[-1][0])
    ya_q_months = [str(int(m) - 100) for m in window[-1][2]]
    months_by_fy.setdefault(ya_fy, []).extend(ya_q_months)

    fact = _load_fact(cust, months_by_fy)
    if fact.empty:
        raise ValueError(f"No gold.erm_fact_and_forecast rows for '{cust}' "
                         f"in the 5-quarter window ending {fy} {quarter}.")
    fact = _prep(fact)
    snapshot = int(fact["update_month"].max())

    with pyodbc.connect(CONN) as conn:
        country, fx = _fx_rate(conn, cust)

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
    order = _ordered_index(present, warnings)

    cols = ["Category"] + [f"{lbl} cNOS $MM" for _f, lbl, _m in window] + \
           ["cNOS iYA", "cNOS FY $MM", "Volume MMSU", "uNOS $/SU"]
    rows = []

    def row_for(cat):
        vals = []
        for lbl, g in per_q.items():
            nos = g.loc[cat, "nos"] if cat in g.index else 0.0
            vals.append(_to_usd_mm(nos, fx))
        nos_fy = g_fy.loc[cat, "nos"] if cat in g_fy.index else 0.0
        msu_fy = g_fy.loc[cat, "msu"] if cat in g_fy.index else 0.0
        nos_ya = g_ya.loc[cat, "nos"] if (not g_ya.empty and cat in g_ya.index) else 0.0
        iya = per_q[window[-1][1]].loc[cat, "nos"] / nos_ya * 100 \
            if nos_ya and cat in per_q[window[-1][1]].index else pd.NA
        su = msu_fy * 1000.0
        unos = _to_usd_mm(nos_fy, fx) * 1e6 / su if su else pd.NA
        return [cat] + vals + [iya, _to_usd_mm(nos_fy, fx), msu_fy / 1000.0, unos]

    def total_row(name, members):
        base = [row_for(c) for c in members]
        if not base:
            return None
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
        unos = _to_usd_mm(nos_fy, fx) * 1e6 / su if su else pd.NA
        return [name] + q_sums + [iya, _to_usd_mm(nos_fy, fx), msu_fy / 1000.0, unos]

    for cat in order:
        if cat in CONSOLIDATED:
            r = total_row(cat, [m for m in CONSOLIDATED[cat] if m in present])
            if r:
                rows.append(r)
        else:
            rows.append(row_for(cat))
    all_members = [c for c in order if c not in CONSOLIDATED]
    rows.append(total_row("All", all_members))

    df = pd.DataFrame(rows, columns=cols)
    stats = {"rows": len(df), "snapshot": snapshot, "warnings": warnings,
             "fx": fx, "country": country}
    return df, stats


def _actual_split(fact, fy_months, snapshot):
    """Split FY months into actual (<= snapshot) and forecast (> snapshot)."""
    snap = str(snapshot)
    actual = [m for m in fy_months if m <= snap]
    forecast = [m for m in fy_months if m > snap]
    return actual, forecast


def build_base_plan(cust: str, fy: str, quarter: str):
    """P6M run-rate vs base plan table. Raises ValueError when no data."""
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
        months_by_fy[_prev_fy(fy)] = prev_months
    fact = _prep(_load_fact(cust, months_by_fy))
    if prev_months:
        have_prev = set(fact["month"]) & set(prev_months)
        missing = [pm for pm in prev_months if pm not in have_prev]
        if missing:
            warnings.append(f"P6M months without data (counted as 0): {missing}")

    with pyodbc.connect(CONN) as conn:
        country, fx = _fx_rate(conn, cust)

    def agg(months):
        sub = fact[fact["month"].isin(set(months))]
        return sub.groupby("category").agg(nos=("nos", "sum"), msu=("msu", "sum"))

    g_act, g_fc, g_p6m = agg(actual), agg(forecast), agg(p6m)
    present = set(fact["category"])
    order = _ordered_index(present, warnings)

    cols = ["Category", "P6M cNOS $MM", "Monthly run-rate $MM",
            "Remaining plan $MM", "FY run-rate $MM", "FY base plan $MM",
            "Run-rate vs plan $MM"]
    n_rem = len(forecast)

    def row_for(cat):
        act = g_act.loc[cat, "nos"] if cat in g_act.index else 0.0
        fc = g_fc.loc[cat, "nos"] if cat in g_fc.index else 0.0
        p6 = g_p6m.loc[cat, "nos"] if cat in g_p6m.index else 0.0
        rr = p6 / 6.0
        fy_rr = act + rr * n_rem
        fy_plan = act + fc
        return [cat, _to_usd_mm(p6, fx), _to_usd_mm(rr, fx), _to_usd_mm(fc, fx),
                _to_usd_mm(fy_rr, fx), _to_usd_mm(fy_plan, fx),
                _to_usd_mm(fy_rr - fy_plan, fx)]

    def total_row(name, members):
        base = [row_for(c) for c in members]
        if not base:
            return None
        sub = pd.DataFrame([r[1:] for r in base])
        return [name] + list(sub.sum())

    rows = []
    for cat in order:
        if cat in CONSOLIDATED:
            r = total_row(cat, [m for m in CONSOLIDATED[cat] if m in present])
            if r:
                rows.append(r)
        else:
            rows.append(row_for(cat))
    rows.append(total_row("All", [c for c in order if c not in CONSOLIDATED]))

    df = pd.DataFrame(rows, columns=cols)
    stats = {"rows": len(df), "snapshot": snapshot, "warnings": warnings,
             "fx": fx, "country": country, "actual_months": actual,
             "forecast_months": forecast, "p6m": p6m}
    return df, stats


def build_stretch(cust: str, fy: str, quarter: str):
    """Stretch scenario / help-needed table. Raises ValueError when no data."""
    warnings = []
    bp_df, bp_stats = build_base_plan(cust, fy, quarter)
    warnings.extend(bp_stats["warnings"])
    fx, country = bp_stats["fx"], bp_stats["country"]

    # FY SU from the full-FY fact (same snapshot)
    fy_months = [m for _f, _l, qm in fy_quarters(fy) for m in qm]
    fact = _prep(_load_fact(cust, {fy: fy_months}))
    g_su = fact.groupby("category").agg(msu=("msu", "sum"))

    with pyodbc.connect(CONN) as conn:
        tgt = pd.read_sql("""
SELECT category, SUM(trgt_abs) AS trgt_abs
FROM gold.masterdata_cnos_targets
WHERE gameplan_customer=? AND fy_short_name=?
GROUP BY category""", conn, params=[cust, fy])
    if tgt.empty:
        warnings.append(f"No cNOS targets for '{cust}', {fy} - "
                        "target/help-needed columns will be empty.")
        tgt = pd.DataFrame(columns=["category", "trgt_abs"])
    tgt = tgt.set_index("category")

    plan = bp_df.set_index("Category")["FY base plan $MM"]
    present = [c for c in plan.index if c != "All"]

    cols = ["Category", "FY base plan $MM", "cNOS target FY $MM",
            "Help needed $MM", "uNOS plan $/SU", "uNOS target $/SU",
            "uNOS gap $/SU"]
    rows = []

    def row_for(cat, plan_mm, members=None):
        if members is not None:
            trgt_lc = sum((tgt.loc[m, "trgt_abs"] if m in tgt.index else 0.0)
                          for m in members)
            msu = sum((g_su.loc[m, "msu"] if m in g_su.index else 0.0)
                      for m in members)
            has_t = any(m in tgt.index for m in members)
        else:
            trgt_lc = tgt.loc[cat, "trgt_abs"] if cat in tgt.index else 0.0
            msu = g_su.loc[cat, "msu"] if cat in g_su.index else 0.0
            has_t = cat in tgt.index
        trgt_mm = _to_usd_mm(trgt_lc, fx) if has_t else pd.NA
        help_mm = trgt_mm - plan_mm if pd.notna(trgt_mm) else pd.NA
        su = msu * 1000.0
        unos_plan = plan_mm * 1e6 / su if su else pd.NA
        unos_tgt = trgt_mm * 1e6 / su if (su and pd.notna(trgt_mm)) else pd.NA
        unos_gap = unos_tgt - unos_plan \
            if (pd.notna(unos_plan) and pd.notna(unos_tgt)) else pd.NA
        return [cat, plan_mm, trgt_mm, help_mm, unos_plan, unos_tgt, unos_gap]

    for cat in present:
        if cat in CONSOLIDATED:
            members = [m for m in CONSOLIDATED[cat] if m in plan.index]
            rows.append(row_for(cat, plan.loc[cat], members))
        else:
            rows.append(row_for(cat, plan.loc[cat]))
    rows.append(row_for("All", plan.loc["All"],
                        [c for c in present if c not in CONSOLIDATED]))

    df = pd.DataFrame(rows, columns=cols)
    stats = {"rows": len(df), "snapshot": bp_stats["snapshot"],
             "warnings": warnings, "fx": fx, "country": country}
    return df, stats


def main():
    p = argparse.ArgumentParser(description="Section 2 - cNOS Outlook tables.")
    p.add_argument("--customer", required=True)
    p.add_argument("--fy", default="FY26/27")
    p.add_argument("--quarter", default="Q1")
    p.add_argument("--kind", choices=["history", "baseplan", "stretch"],
                   default="history")
    a = p.parse_args()
    fn = {"history": build_history, "baseplan": build_base_plan,
          "stretch": build_stretch}[a.kind]
    try:
        df, stats = fn(a.customer, a.fy, a.quarter)
    except ValueError as e:
        sys.exit(f"ERROR: {e}")
    show = df.copy()
    for c in show.columns:
        if "$MM" in c or "MMSU" in c or "$/SU" in c:
            show[c] = show[c].map(lambda v: f"{v:,.1f}" if pd.notna(v) else "n/a")
        elif "iYA" in c:
            show[c] = show[c].map(lambda v: f"{v:,.0f}" if pd.notna(v) else "n/a")
    print(f"Customer {a.customer} - Outlook {a.kind} | {a.fy} {a.quarter} "
          f"(snapshot update_month={stats['snapshot']}, "
          f"FX {stats.get('country')}={stats.get('fx')})")
    print(show.to_string(index=False))
    for w in stats["warnings"]:
        print(f"WARNING: {w}")


if __name__ == "__main__":
    main()
