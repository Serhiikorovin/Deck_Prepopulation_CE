# QBR Deck Factory — Placeholder Map (template contract)

This is the **contract** between `deckbuilder.py` and any ERM deck template PPTX.
The builder never touches slide masters/layouts — it only fills these placeholders,
so any corporate template works as long as the placeholders below are present.
A slide/placeholder that is missing is logged and skipped, never a hard failure.

Validate any template with:

```
python deckbuilder.py --check-template --template "templates\Standard_ERM_Deck.pptx"
```

## Text placeholders

May appear in any text frame (titles, subtitles, text boxes), multiple times, mixed
with other text. Replaced in place, keeping the surrounding run formatting.

| Placeholder | Replaced with | Example |
|---|---|---|
| `{{CUSTOMER}}` | Customer name from the data pack manifest | `Ahold CZ` |
| `{{QUARTER_LABEL}}` | Quarter label | `JAS 26` |
| `{{FY}}` | Fiscal year | `FY26/27` |
| `{{RUN_DATE}}` | Data pack run date | `11-Sep-2026` |
| `{{SNAPSHOT_NOTE}}` | One-line snapshot summary (sources/dates per section) | `Plan snapshot: max UPDATE_DATE 2026-09-07 \| ERM data: max update_month 202608 \| Outlook: max update_month 202608` |

## Table placeholders

An **empty-formatting text box whose entire text is exactly one token** below.
The builder deletes the box and inserts a native `python-pptx` table at the box's
left/top, sized to the box's width, with rows fitted above the slide bottom
(0.4" reserved for the footnote).

| Placeholder | Data pack CSV | Content |
|---|---|---|
| `{{TABLE:01_SUFFICIENCY_OUTLOOK}}` | `01_SuffOutlook.csv` | Category rows + monthly totals + bold Quarter row. The `Type` column drives styling and is not rendered. |
| `{{TABLE:02_BALANCE}}` | `02_Balance.csv` | 3b sufficiency balance over the planning period (H1 or H1+H2): one row per category + bold `All` row, columns GIV iYA / NOS iYA / Balance (LC) / SD % / Comment. Free-text comments are merged from `balance_comments.json` in the data pack at build time. |
| `{{TABLE:02_BALANCE_BY_QUARTER}}` | `02_BalanceByQuarter.csv` | Hidden slide: customer balance per FY quarter (JAS/OND/JFM/AMJ + bold `All` row). The slide carries `show="0"` in the template. |
| `{{TABLE:03_OUTLOOK_HISTORY}}` | `03_OutlookHistory.csv` | Last 5 quarters to the review quarter: cNOS $MM per quarter + cNOS iYA, cNOS FY $MM, Volume MMSU, uNOS $/SU. Category rows + bold consolidated subtotals (Fabric Care = Laundry + Fabric Enhancers; Home Care = Dish ADW + Dish HDW + Surface Care) + bold `All` row. USD via `gold.masterdata_exchange_rates`. |
| `{{TABLE:04_BASE_PLAN}}` | `04_BasePlan.csv` | P6M running rate vs base plan: P6M cNOS $MM, monthly run-rate, remaining plan, FY run-rate, FY base plan, run-rate vs plan. Same row structure as history. |
| `{{TABLE:05_STRETCH}}` | `05_Stretch.csv` | Stretch scenario: FY base plan vs cNOS FY target, Help needed $MM (= target − plan), uNOS plan/target/gap $/SU. Same row structure as history. |

Recommended deck order (standard ERM): Title → Executive summary → Agenda →
§2 Outlook history → §2b Base plan → §2c Stretch (help needed) →
§3 Sufficiency outlook → §3b Sufficiency balance → §3b detail by quarter
(hidden) → Hot topics.

## Styling applied by the builder (matches the data pack visual language)

- Header row: bold white on `1F4E78`.
- Total / `All` / `Quarter` rows: bold on `D9E1F2`.
- Thin light borders (`BFBFBF`, 0.5pt), no row banding.
- Number formats by column name: `(LC)` / `GIV` / `NIV` / `NOS` / `SU` / value
  columns → `#,##0`; columns containing `%` → `0.0%`; `iYA` index columns →
  integer; USD columns (`$MM`, `MMSU`, `$/SU`) → `#,##0.0`.
- Font auto-shrinks from 10pt down to 7pt until the table fits the placeholder width.
- Footnote on every data slide, 7.5pt gray at the bottom:
  `Source: <manifest source> | Snapshot: <manifest snapshot>`.

## Missing table behaviour

If a section CSV is absent or empty, the placeholder is
replaced by light-gray italic text: `Section pending — <reason>`, where the reason
comes from the data pack manifest warnings (or "no data file found in the data pack").
The build exits 0 regardless.

## Mock template

`python deckbuilder.py --make-mock-template` generates
`templates\Mock_ERM_Deck.pptx` (title slide + the 6 data slides above, with the
balance-by-quarter slide hidden) following this spec. Swapping in the real
corporate template needs **zero code changes** — just pass it via `--template`.
