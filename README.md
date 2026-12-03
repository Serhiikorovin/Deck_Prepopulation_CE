# QBR Deck Builder

Builds Quarterly Business Review / ERM PowerPoint decks from database extracts.

**This is the live code repository.** The app is developed here — clone it, edit the code, run it, and push changes. **No build step is needed after cloning**: the app runs directly from source with Python.

## Getting started

```powershell
git clone https://github.com/procter-gamble/Deck_Prepopulation.git
cd Deck_Prepopulation
python qbr_app.py          # that's it — the app runs as-is
```

Requirements: Python 3.x, corporate network/VPN, DB rights, and "ODBC Driver 18 for SQL Server" — the app warns at startup if the connection fails.

## Repo layout

- `qbr_app.py` — main GUI app and batch orchestration
- `datapack.py` — pulls DB data into per-customer data packs
- `deckbuilder.py` — renders decks from a data pack (no DB needed)
- `modules/` — individual deck sections (e.g. balance, outlook)
- `templates/` — PowerPoint template + placeholder map
- `prepare_template.py` / `update_template.py` — template maintenance scripts

## Making changes (typical workflow)

1. Edit the code (e.g. `modules\section_*.py` for deck content).
2. Test from source: `python qbr_app.py`.
3. Commit and push: `git add -A; git commit -m "..."; git push`.
4. Done — colleagues get your changes with `git pull` and run immediately.

## User guide (running the app)

1. Start the app with `python qbr_app.py`.
2. Pick the fiscal year and quarter (e.g. FY26/27, Q2 = Oct–Dec 2026 for the OND 26 ERM), and the **planning period** (H1 or H1+H2). It selects the sufficiency-balance period and the Outlook history window (4 quarters for H1, 8 quarters for H1+H2).
3. Pick the **currency** (LC = local currency, USD, EUR), **cNOS unit**, and **volume unit**. Each unit can independently be MM (millions) or M (thousands). cNOS uses its selected scale (e.g. `cNOS MM LC`); volume displays as MMSU for MM or MSU for M. uNOS remains in the selected currency per SU. USD uses the country rate (LC per USD) from `gold.masterdata_exchange_rates`; LC skips conversion; EUR is derived via the USD cross-rate (masterdata has no direct LC/EUR rate — the pack logs a warning saying so).
4. Select one or more customers (Ctrl-click), or tick **All customers**.
5. Leave all section checkboxes on unless you want a section to show "pending" in the deck.
6. Click **1. Build data packs** — pulls the DB, writes `data_packs\<Customer>_<QTR>\` (Excel + CSVs). Watch the progress log; a summary pops up at the end.
7. Click **2. Build decks** — writes finished decks to `decks\<Customer>_<QTR>_ERM.pptx` using `templates\Standard_ERM_Deck.pptx`. If the template is missing you get an error pointing at `templates\placeholder_map.md`. If you ever replace the template with a fresh corporate one, run `python prepare_template.py` once to inject the placeholders (original is backed up), then `python update_template.py` to apply the current section set.
8. **3. Open output folder** opens `decks\`.
9. Per-customer failures are logged and listed in the summary — the batch continues.
10. The visible deck contains the title, executive summary, agenda, objectives, actual-performance divider, cNOS outlook history, growth-drivers divider, Gold Initiative overview, **4. SUFFICIENCY OUTLOOK**, LPNP confirmation, and Hot Topics. The sufficiency summary shows side-by-side Base Plan and Stretch Plan tables with H1, H2, and FY Balance and Balance % of GIV; both use the same values until separate stretch data is available. The blue **APPENDIX** divider follows Hot Topics and is hidden. Volume, uNOS, and Data Availability slides are also retained hidden at the end.
11. Table slides get a blank **"Qualitative comments (KAM):"** text box on the right, except the sufficiency summary, which has the two balance tables and no KAM comments box. KAMs type comments directly in PowerPoint; there is no Comment column or comments dialog any more.
12. Upload the finished decks to the central **CE ERM SharePoint library** (link: <placeholder>) with Customer/Quarter metadata — the upload triggers the manager sign-off flow.
13. Rebuild any deck without the DB: `python deckbuilder.py --datapack "data_packs\<Customer>_<QTR>"`.

## Testing

- Headless smoke test: `python qbr_app.py --selftest "Ahold CZ" "Rossmann CZ"` (exit code 0 = all built; add `--quarter Q2`, `--currency EUR --cnos-unit M --volume-unit MM` etc. to vary).
- Batch-resilience test: `python qbr_app.py --debug-bogus` adds a bogus customer; the batch must complete with the failure logged.
