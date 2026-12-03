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
2. Pick the fiscal year and quarter (e.g. FY26/27, Q1 = Jul–Sep 2026), and the **3b planning period** (H1 or H1+H2) used for the sufficiency balance.
3. Select one or more customers (Ctrl-click), or tick **All customers**.
4. Leave all section checkboxes on unless you want a section to show "pending" in the deck.
5. Click **1. Build data packs** — pulls the DB, writes `data_packs\<Customer>_<QTR>\` (Excel + CSVs). Watch the progress log; a summary pops up at the end.
6. (Optional) Click **Balance comments (3b)...** with exactly one customer selected to type a free-text comment per category. Saved as `balance_comments.json` in the data pack folder and merged into the 3b table when the deck is built.
7. Click **2. Build decks** — writes finished decks to `decks\<Customer>_<QTR>_ERM.pptx` using `templates\Standard_ERM_Deck.pptx`. If the template is missing you get an error pointing at `templates\placeholder_map.md`. If you ever replace the template with a fresh corporate one, run `python prepare_template.py` once to inject the placeholders (original is backed up), then `python update_template.py` to apply the current section set.
8. **3. Open output folder** opens `decks\`.
9. Per-customer failures are logged and listed in the summary — the batch continues.
10. The deck contains: 5-quarter cNOS outlook history, base plan (P6M run-rate), stretch scenario (help needed), sufficiency outlook, 3b sufficiency balance, and a **hidden** "3b balance by quarter" detail slide (unhide in PowerPoint if needed). USD figures use the country FX rate from `gold.masterdata_exchange_rates`.
11. Upload the finished decks to the central **CE ERM SharePoint library** (link: <placeholder>) with Customer/Quarter metadata — the upload triggers the manager sign-off flow.
12. Rebuild any deck without the DB: `python deckbuilder.py --datapack "data_packs\<Customer>_<QTR>"`.

