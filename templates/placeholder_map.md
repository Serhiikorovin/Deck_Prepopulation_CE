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
| `{{QUARTER_MONTHS}}` *(optional)* | Calendar months of the review quarter | `Jul-Sep 2026` |
| `{{PERIOD_DESC}}` *(optional)* | 3b planning period label (no months) | `H1` / `H1+H2` |

## Table placeholders

An **empty-formatting text box whose entire text is exactly one token** below.
The builder deletes the box and inserts a native `python-pptx` table at the box's
left/top, sized to the box's width, with rows fitted above the slide bottom
(0.4" reserved for the footnote).

| Placeholder | Data pack CSV | Content |
|---|---|---|
| `{{TABLE:01_SUFFICIENCY_OUTLOOK}}` | `01_SuffOutlook.csv` | One row per category with adjacent H1, optional H2 (when selected), and consolidated full-FY column groups. Each group contains GIV, SD %, and SD% iYA; absolute NOS, NOS vs YA, and SD Value columns are omitted. Unit/currency are explained in the slide note, not repeated in the headers. Metric columns share equal widths and are kept to one line. A final `All` row consolidates categories. The `Type` column drives styling and is not rendered. The template's “4. Topline Outlook - H1 / H2 / FY” source slide is removed from the generated deck. The builder adds “4. SUFFICIENCY OUTLOOK” with side-by-side “BASE PLAN” and “STRETCH PLAN” tables. The left table includes Category and both tables show H1, H2, and FY balance and balance % of GIV; until separate stretch data is available, both tables use the same balance values. H2 is derived from FY less H1 when the pack does not contain explicit H2 values. |
| `{{TABLE:02_BALANCE}}` | `02_Balance.csv` | One row per category + bold `All` row, with adjacent H1 and FY column groups; H1+H2 planning selection also includes H2. Each group has GIV / GIV iYA / Balance / Balance % of GIV. Balance % is red when negative and green when positive. |
| `{{TABLE:03_OUTLOOK_HISTORY}}` | `03_OutlookHistory.csv` | H1, H2, and FY GIV and NOS, with matching iYA columns. The slide columns are ordered: Category; GIV H1, GIV H2, GIV FY; GIV H1 iYA, GIV H2 iYA, GIV FY iYA; NOS H1, NOS H2, NOS FY; NOS H1 iYA, NOS H2 iYA, NOS FY iYA; NOS vs TGT (abs); NOS vs TGT (ix). The two target comparison columns are currently blank. The builder adds two companion slides using `03_OutlookVolume.csv` (quarter, half-year, and FY volume in MMSU for volume unit MM or MSU for M, with iYA) and `03_OutlookUNOS.csv` (quarter, half-year, and FY uNOS in selected currency/SU with iYA). All three slides share the same category/total row structure. |
| `{{TABLE:03_OUTLOOK_HISTORY_STRETCH}}` | `03_OutlookHistory.csv` | Renders the same cNOS outlook history on the adjacent STRETCH scenario slide. Until separate stretch data is available, the BASE SCENARIO and STRETCH slides show the same values. |

All money columns carry the selected unit + currency in the header, e.g.
`cNOS MM LC`, `GIV (M USD)`, `uNOS EUR/SU` (uNOS is per-SU, so currency only).
Units: **MM = millions, M = thousands**.

Recommended deck order (standard ERM): Title → Executive summary → Agenda →
Objectives → §1 Actual performance analysis (blank) → §2 FY / Semester Outlook - cNOS →
§3 Key Growth Drivers Overview → 4a JAS Gold Initiative Overview →
§4 SUFFICIENCY OUTLOOK → §5 Hot Topics / Other → APPENDIX (hidden).
The volume, uNOS, and data-availability slides remain hidden at the end.

## Comments boxes (added by the builder, not the template)

On table slides the builder shrinks the table and inserts a blank, editable
text box on the right labeled `Qualitative comments (KAM):` — KAMs type their
comments directly in PowerPoint. There is no Comment column and no
`balance_comments.json` any more.
The §4 SUFFICIENCY OUTLOOK summary is the exception: it has matching Base Plan
and Stretch Plan tables side by side, without a KAM comments box.

## Slides and notes added by the builder (not the template)

- **Slide titles**: the sufficiency-outlook slide title is set to
  `… SUFFICIENCY OUTLOOK - H1 / FY` or `… H1 / H2 / FY` according to the
  planning period, and the balance slide to
  `… SUFFICIENCY BALANCE - <H1 | H1+H2>` (any leading section number from the
  template title is kept). The FY / Semester Outlook slide is titled
  `2. FY / SEMESTER OUTLOOK - cNOS` and has a bottom-left note explaining the
  selected unit and currency.
- **Self-explanatory column headers** (no footnotes): index columns carry
  `(100 = flat)`, `SD %` becomes `SD % of GIV` on the outlook slide and
  `Balance % of GIV` on the balance slides (it is Balance / GIV there),
  `SD % vs YA (ix)` becomes `SD rate vs YA (ix, 100 = flat)`, the balance column is
  `Balance (<unit>) [+ = underspent, - = overspent]`. The CSVs keep the original short headers; relabeling
  happens at render time (`relabel_headers`).
- **LPNP confirmation slide**: `4c. Stewardship: LPNP Confirmation`, placed
  right before Hot Topics. It has Control point, Confirmation / evidence, and
  KAM / TL Inputs columns, plus an editable Insert > Object > Create from File
  job aid for embedding the commercial model workbook.
- **Data availability slide** (appended at the end, `DATA AVAILABILITY - <QTR>`):
  one row per section —
  OK / OK with notes / PENDING / NOT IN TEMPLATE — so missing or partial
  customer data is called out explicitly.
- **Gold Initiative Overview** (after the sufficiency outlook slide 13): editable overview
  table for the example and six initiatives, followed by S2S discussion prompts
  and the retailer-discretion disclaimer.
- Both builder slides reuse the template's table-slide layout (title
  placeholder, background, logo) and the table-placeholder position.

## Styling applied by the builder (matches the data pack visual language)

- Header row: bold white on `1F4E78`.
- Total / `All` / `Quarter` rows: bold on `D9E1F2`.
- Thin light borders (`BFBFBF`, 0.5pt), no row banding.
- Number formats by column name: money columns (`MM/M + LC/USD/EUR`, `MMSU`,
  `/SU`) → 1 decimal; columns containing `%` → `0.0%`; index columns (`iYA`,
  `vs YA (ix)`) → integer.
- Color coding: index columns (`iYA`, `vs YA (ix)`) render **red below 100,
  green above 100, black at 100**.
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
`templates\Mock_ERM_Deck.pptx` (title slide + the 4 data slides above, with the
balance-by-quarter slide hidden) following this spec. Swapping in the real
corporate template needs **zero code changes** — just pass it via `--template`.
