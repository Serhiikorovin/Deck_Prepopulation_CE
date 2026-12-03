# -*- coding: utf-8 -*-
"""QBR Deck Factory - section 3b: Sufficiency Balance.

Per-category balance over the chosen planning period (H1 or H1+H2), from
gold.erm_fact_and_forecast (latest 'Current' snapshot per customer/month):

    Category | GIV (<U> <CCY>) | GIV iYA | NOS (<U> <CCY>) | NOS iYA |
               Balance (<U> <CCY>) | SD %

Definitions:
  * Snapshot: flag_status='Current', latest update_month per (month, category);
    rows with update_month IS NULL are ignored.
  * GIV = SUM(giv_lc), NOS = SUM(nos_with_other_sd), Balance = SUM(balance)
    over the planning-period months, converted to the selected currency/unit
    (see modules.section_outlook.fx_rate / convert).
  * YA baseline: same fact table, previous FY, same calendar months.
  * GIV iYA / NOS iYA = value / YA value * 100 (index, 100 = flat on YA).
  * SD % = Balance / GIV, returned as a FRACTION (0.05 = 5%); formatting
    happens downstream.
  * Qualitative comments are typed by KAMs directly in PowerPoint - the deck
    builder adds a comments text box beside every table slide; there is no
    Comment column any more.

Planning period (chosen in the app, passed in as `period_label`):
  * 'H1'     -> 6 months Jul-Dec of the FY's first year.
  * 'H1+H2'  -> all 12 months of the FY.

Hidden-slide variant (customer balance by FY quarter):
    build_by_quarter(cust, fy, ...) -> one row per FY quarter (JAS/OND/JFM/AMJ)
    with the same metrics (customer total, all categories).

Module API (assembler contract):
    df, stats = build("Ahold CZ", "FY26/27", ["202607",...], "H1", "USD", "M")
    qdf, qstats = build_by_quarter("Ahold CZ", "FY26/27", "USD", "M")
    stats = {'rows': int, 'snapshot': max update_month used, 'warnings': [str]}

CLI:
    python section_balance.py --customer "Ahold CZ" --months 202607,202608,202609
    python section_balance.py --customer "Ahold CZ" --by-quarter --currency LC
"""
import argparse
import sys

import pandas as pd
import pyodbc

try:
    from modules.section_outlook import CONN, convert, fx_rate, prev_fy
except ImportError:                      # run as a loose script from modules\
    from section_outlook import CONN, convert, fx_rate, prev_fy

sys.stdout.reconfigure(encoding="utf-8", errors="replace")

# Standard ERM category order (same as section 1; Braun carried with zeros).
CATEGORY_ORDER = ["Air Care", "Baby Care", "Braun", "Dish Care - ADW", "Dish Care - HDW",
                  "Fabric Enhancers", "Fem Care", "Hair Care", "Laundry",
                  "Oral Care - Other", "Oral Care - POC", "Personal Care",
                  "Shave Care", "Surface Care"]


def columns(unit: str, currency: str):
    mu = f"{unit} {currency}"
    return ["Category", f"GIV ({mu})", "GIV iYA", f"NOS ({mu})", "NOS iYA",
            f"Balance ({mu})", "SD %"]


def q_columns(unit: str, currency: str):
    return ["Quarter", "GIV iYA", "NOS iYA", f"Balance ({unit} {currency})", "SD %"]

# FY quarter labels in fiscal order: (abbr, month numbers, uses first FY year?)
_FY_QUARTERS = [("JAS", (7, 8, 9), True), ("OND", (10, 11, 12), True),
                ("JFM", (1, 2, 3), False), ("AMJ", (4, 5, 6), False)]


def fy_years(fy: str):
    """'FY26/27' -> (2026, 2027)."""
    return 2000 + int(fy[2:4]), 2000 + int(fy[5:7])


def quarter_months_yyyymm(fy: str):
    """-> [(qtr_label, [yyyymm x3])] in fiscal order, e.g. ('JAS 26', ['202607',...])."""
    y1, y2 = fy_years(fy)
    out = []
    for abbr, months, first_year in _FY_QUARTERS:
        year = y1 if first_year else y2
        out.append((f"{abbr} {str(year)[2:]}",
                    [f"{year}{m:02d}" for m in months]))
    return out


def period_months(fy: str, period: str):
    """Planning period -> (months_yyyymm, normalized label). 'H1' = Jul-Dec."""
    p = (period or "H1").strip().upper().replace(" ", "")
    qs = quarter_months_yyyymm(fy)
    if p == "H1":
        months = qs[0][1] + qs[1][1]
        return months, "H1"
    if p in ("H1+H2", "FY"):
        months = [m for _lbl, qm in qs for m in qm]
        return months, "H1+H2"
    raise ValueError(f"period must be 'H1' or 'H1+H2', got '{period}'")


def _load_fact(cust, fy, months):
    """Latest-Current-snapshot fact rows for customer/fy/months."""
    mth_in = ",".join(str(int(m)) for m in months)
    with pyodbc.connect(CONN) as conn:
        df = pd.read_sql(f"""
WITH ranked AS (
  SELECT category, month, giv_lc, nos_with_other_sd, balance, update_month,
         ROW_NUMBER() OVER (PARTITION BY month, category
                            ORDER BY update_month DESC) rn
  FROM gold.erm_fact_and_forecast
  WHERE gameplan_customer=? AND fy=? AND month IN ({mth_in})
    AND flag_status='Current' AND update_month IS NOT NULL
)
SELECT category, month, giv_lc, nos_with_other_sd, balance, update_month
FROM ranked WHERE rn=1""", conn, params=[cust, fy])
    return df


def _metrics(cur, ya):
    """cur/ya: frames indexed by category with giv/nos/bal sums.
    -> frame with iYA indexes and SD %."""
    out = cur.join(ya, rsuffix="_ya")
    out["giv_iya"] = out["giv"] / out["giv_ya"].replace(0, pd.NA) * 100
    out["nos_iya"] = out["nos"] / out["nos_ya"].replace(0, pd.NA) * 100
    out["sd_pct"] = out["bal"] / out["giv"].replace(0, pd.NA)
    return out


def _agg(fact):
    for c in ("giv_lc", "nos_with_other_sd", "balance"):
        fact[c] = pd.to_numeric(fact[c], errors="coerce").fillna(0.0)
    return fact.groupby("category", as_index=True).agg(
        giv=("giv_lc", "sum"), nos=("nos_with_other_sd", "sum"),
        bal=("balance", "sum"))


def build(cust: str, fy: str, months: list, period_label: str = "H1",
          currency: str = "USD", unit: str = "M"):
    """Returns (display_df, stats). Raises ValueError when the customer has no data."""
    months = [str(m) for m in months]
    warnings = []
    fact = _load_fact(cust, fy, months)
    if fact.empty:
        raise ValueError(f"No gold.erm_fact_and_forecast rows for '{cust}', {fy}, "
                         f"months {months} (flag_status='Current').")
    snapshot = int(fact["update_month"].max())

    ya_months = [str(int(m) - 100) for m in months]
    ya = _load_fact(cust, prev_fy(fy), ya_months)
    if ya.empty:
        warnings.append(f"No YA ({prev_fy(fy)}) fact rows for '{cust}' - "
                        "iYA columns will be empty.")

    with pyodbc.connect(CONN) as conn:
        country, rate, fx_note = fx_rate(conn, cust, currency)
    if fx_note:
        warnings.append(fx_note)

    cur = _agg(fact)
    prev = _agg(ya) if not ya.empty else pd.DataFrame(
        columns=["giv", "nos", "bal"]).rename_axis("category")

    extra = [c for c in cur.index if c not in CATEGORY_ORDER]
    if extra:
        warnings.append(f"Categories not in standard order appended at end: {extra}")
    missing = [c for c in CATEGORY_ORDER if c not in cur.index]
    if missing:
        warnings.append(f"No fact rows (zeros shown) for: {missing}")

    cur = cur.reindex(CATEGORY_ORDER + extra).fillna(0.0)
    prev = prev.reindex(cur.index).fillna(0.0)
    m = _metrics(cur, prev)

    rows = [[cat, convert(m.loc[cat, "giv"], rate, unit), m.loc[cat, "giv_iya"],
             convert(m.loc[cat, "nos"], rate, unit), m.loc[cat, "nos_iya"],
             convert(m.loc[cat, "bal"], rate, unit), m.loc[cat, "sd_pct"]]
            for cat in m.index]

    tot = {"giv": cur["giv"].sum(), "nos": cur["nos"].sum(), "bal": cur["bal"].sum()}
    tot_ya = {"giv": prev["giv"].sum(), "nos": prev["nos"].sum()}
    rows.append(["All",
                 convert(tot["giv"], rate, unit),
                 tot["giv"] / tot_ya["giv"] * 100 if tot_ya["giv"] else pd.NA,
                 convert(tot["nos"], rate, unit),
                 tot["nos"] / tot_ya["nos"] * 100 if tot_ya["nos"] else pd.NA,
                 convert(tot["bal"], rate, unit),
                 tot["bal"] / tot["giv"] if tot["giv"] else pd.NA])

    df = pd.DataFrame(rows, columns=columns(unit, currency))
    stats = {"rows": len(df), "snapshot": snapshot, "warnings": warnings,
             "rate": rate, "country": country, "currency": currency, "unit": unit}
    return df, stats


def build_by_quarter(cust: str, fy: str, currency: str = "USD", unit: str = "M"):
    """Hidden-slide table: customer balance (all categories) per FY quarter.

    Returns (df, stats) with q_columns. Quarters with no data are still listed
    (empty metrics) so the slide always shows the full FY skeleton.
    """
    warnings = []
    qtrs = quarter_months_yyyymm(fy)
    all_months = [m for _lbl, qm in qtrs for m in qm]
    fact = _load_fact(cust, fy, all_months)
    if fact.empty:
        raise ValueError(f"No gold.erm_fact_and_forecast rows for '{cust}', {fy} "
                         "(flag_status='Current').")
    snapshot = int(fact["update_month"].max())

    ya_months = [str(int(m) - 100) for m in all_months]
    ya = _load_fact(cust, prev_fy(fy), ya_months)
    if ya.empty:
        warnings.append(f"No YA ({prev_fy(fy)}) fact rows for '{cust}' - "
                        "iYA columns will be empty.")

    with pyodbc.connect(CONN) as conn:
        country, rate, fx_note = fx_rate(conn, cust, currency)
    if fx_note:
        warnings.append(fx_note)

    for c in ("giv_lc", "nos_with_other_sd", "balance"):
        fact[c] = pd.to_numeric(fact[c], errors="coerce").fillna(0.0)
        if not ya.empty:
            ya[c] = pd.to_numeric(ya[c], errors="coerce").fillna(0.0)

    fact["month"] = fact["month"].astype(str)
    if not ya.empty:
        ya["month"] = ya["month"].astype(str)

    rows = []
    for lbl, qm in qtrs:
        cur_q = fact[fact["month"].isin(qm)]
        ya_q = ya[ya["month"].isin([str(int(m) - 100) for m in qm])] if not ya.empty else None
        giv, nos, bal = (cur_q["giv_lc"].sum(), cur_q["nos_with_other_sd"].sum(),
                         cur_q["balance"].sum())
        giv_ya = ya_q["giv_lc"].sum() if ya_q is not None else 0.0
        nos_ya = ya_q["nos_with_other_sd"].sum() if ya_q is not None else 0.0
        if not len(cur_q):
            warnings.append(f"No fact rows for quarter {lbl} - zeros shown.")
        rows.append([lbl,
                     giv / giv_ya * 100 if giv_ya else pd.NA,
                     nos / nos_ya * 100 if nos_ya else pd.NA,
                     convert(bal, rate, unit), bal / giv if giv else pd.NA])

    giv_t = fact["giv_lc"].sum()
    nos_t = fact["nos_with_other_sd"].sum()
    bal_t = fact["balance"].sum()
    giv_ya_t = ya["giv_lc"].sum() if not ya.empty else 0.0
    nos_ya_t = ya["nos_with_other_sd"].sum() if not ya.empty else 0.0
    rows.append(["All",
                 giv_t / giv_ya_t * 100 if giv_ya_t else pd.NA,
                 nos_t / nos_ya_t * 100 if nos_ya_t else pd.NA,
                 convert(bal_t, rate, unit), bal_t / giv_t if giv_t else pd.NA])

    df = pd.DataFrame(rows, columns=q_columns(unit, currency))
    stats = {"rows": len(df), "snapshot": snapshot, "warnings": warnings,
             "rate": rate, "country": country, "currency": currency, "unit": unit}
    return df, stats


def main():
    p = argparse.ArgumentParser(description="Section 3b - Sufficiency Balance table.")
    p.add_argument("--customer", required=True)
    p.add_argument("--fy", default="FY26/27")
    p.add_argument("--months", default="202607,202608,202609,202610,202611,202612",
                   help="planning-period YYYYMM codes, comma-separated")
    p.add_argument("--period", default="H1", help="planning period label, e.g. H1 / H1+H2")
    p.add_argument("--currency", default="USD", choices=["LC", "USD", "EUR"])
    p.add_argument("--unit", default="M", choices=["M", "K"])
    p.add_argument("--by-quarter", action="store_true",
                   help="hidden-slide variant: customer balance per FY quarter")
    a = p.parse_args()
    try:
        if a.by_quarter:
            df, stats = build_by_quarter(a.customer, a.fy, a.currency, a.unit)
        else:
            months = [m.strip() for m in a.months.split(",")]
            df, stats = build(a.customer, a.fy, months, a.period,
                              a.currency, a.unit)
    except ValueError as e:
        sys.exit(f"ERROR: {e}")
    show = df.copy()
    mu = f"{a.unit} {a.currency}"
    for c in (f"GIV ({mu})", f"NOS ({mu})"):
        if c in show.columns:
            show[c] = show[c].map("{:,.1f}".format)
    for c in ("GIV iYA", "NOS iYA"):
        show[c] = show[c].map(lambda v: f"{v:,.0f}" if pd.notna(v) else "n/a")
    show[f"Balance ({mu})"] = show[f"Balance ({mu})"].map("{:,.1f}".format)
    show["SD %"] = show["SD %"].map(lambda v: f"{v:.1%}" if pd.notna(v) else "n/a")
    print(f"Customer {a.customer} - Sufficiency Balance | {a.fy} "
          f"(snapshot update_month={stats['snapshot']})")
    print(show.to_string(index=False))
    for w in stats["warnings"]:
        print(f"WARNING: {w}")


if __name__ == "__main__":
    main()
