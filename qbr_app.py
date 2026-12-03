# -*- coding: utf-8 -*-
"""QBR Deck Factory - Build 5: tkinter GUI runner + exe entry point.

Runs the whole pipeline for one or many customers in one go:
    1. Build data packs  -> datapack.build_datapack(cust, fy, quarter, period,
                                                    currency, cnos_unit, volume_unit) per customer
  2. Build decks       -> deckbuilder.build_deck(pack_dir, template, decks_dir)
  3. Open output folder

Currency (LC / USD / EUR), cNOS unit (MM / M), and volume unit (MM / M) are
picked independently before building.

Extends the sufficiency-exe pattern (Handoff_Prompt_Sufficiency_Exe.md): stdlib
tkinter GUI, DB work on a worker thread (GUI never freezes), PyInstaller onefile.

Run as script:   python qbr_app.py
Debug flag:      python qbr_app.py --debug-bogus   (adds a bogus customer to the list
                 to prove batch resilience: batch completes, failure is logged)
Headless test:   qbr_app.py --selftest "Ahold CZ" "Rossmann CZ" [--fy FY26/27]
                 [--quarter Q1] [--currency LC] [--cnos-unit MM] [--volume-unit MM]
                 - runs packs+decks without the GUI, exit code 0/1.

Frozen exe: output goes next to the exe (data_packs\\, decks\\); the template is
expected at <exe folder>\\templates\\Standard_ERM_Deck.pptx (only needed for decks).
"""
import argparse
import os
import queue
import sys
import threading
from datetime import date, datetime
from pathlib import Path

# -- windowed PyInstaller exes have sys.stdout == None; datapack/deckbuilder call
#    sys.stdout.reconfigure() at import time, so give them a sink before importing.
if sys.stdout is None:
    sys.stdout = open(os.devnull, "w", encoding="utf-8", errors="replace")
if sys.stderr is None:
    sys.stderr = open(os.devnull, "w", encoding="utf-8", errors="replace")

if getattr(sys, "frozen", False):
    # onefile exe: __file__ of bundled modules points into the temp _MEIPASS dir,
    # so datapack/deckbuilder FACTORY_DIR would write output into a throwaway
    # folder. Anchor everything to the exe's folder instead.
    BASE_DIR = Path(sys.executable).resolve().parent
else:
    BASE_DIR = Path(__file__).resolve().parent          # QBR_DeckFactory\
    if str(BASE_DIR) not in sys.path:
        sys.path.insert(0, str(BASE_DIR))

import datapack
import deckbuilder
from deckbuilder import TABLE_SPECS

import tkinter as tk
from tkinter import messagebox, scrolledtext, ttk

if getattr(sys, "frozen", False):
    datapack.FACTORY_DIR = BASE_DIR
    deckbuilder.FACTORY_DIR = BASE_DIR

DATA_PACKS_DIR = BASE_DIR / "data_packs"
DECKS_DIR = BASE_DIR / "decks"
TEMPLATE = BASE_DIR / "templates" / "Standard_ERM_Deck.pptx"
PLACEHOLDER_MAP = BASE_DIR / "templates" / "placeholder_map.md"

QUARTERS = ["Q1", "Q2", "Q3", "Q4"]
PERIOD_CHOICES = ["H1", "H1+H2"]          # balance period + Outlook history window
CURRENCY_CHOICES = ["LC", "USD", "EUR"]   # LC = local currency (no FX conversion)
UNIT_CHOICES = ["MM", "M"]               # millions / thousands
SECTION_LABELS = [                        # (checkbox label, manifest/CSV section key)
    ("Sufficiency Outlook", "01_SuffOutlook"),
    ("Balance (3b)", "02_Balance"),
    ("Balance by quarter (hidden)", "02_BalanceByQuarter"),
    ("Outlook - cNOS, volume & uNOS", "03_OutlookHistory"),
]
ODBC_HELP = ("Could not connect to the database.\n\n"
             "Install 'ODBC Driver 18 for SQL Server', connect to the "
             "corporate network/VPN, and complete the Entra ID sign-in "
             "popup (a browser/MFA prompt may appear behind this window), "
             "then restart the app.")
TEMPLATE_HELP = ("The standard deck template is missing:\n  {tpl}\n\n"
                 "Ask for 'Standard_ERM_Deck.pptx' and place it in the templates\\ "
                 "folder.\nPlaceholder spec: {spec}")
SECTION_LABEL_BY_KEY = {key: label for label, key in SECTION_LABELS}


def quarter_label(fy: str, quarter: str) -> str:
    """'Q1 (Jul-Sep 2026)' style dropdown label for the chosen FY."""
    _, months_mmyyyy, _, _ = datapack.quarter_months(fy, quarter)
    first, last = datapack.mlabel(months_mmyyyy[0]), datapack.mlabel(months_mmyyyy[-1])
    return f"{quarter} ({first[:3]}-{last.replace('-', ' ')})"   # e.g. Q1 (Jul-Sep 2026)


def count_warnings(manifest: dict) -> int:
    return sum(len(s.get("warnings", [])) for s in manifest.get("sections", {}).values())


def fallback_fiscal_years(span_back: int = 4, span_forward: int = 2) -> list:
    today = date.today()
    start_year = today.year if today.month >= 7 else today.year - 1
    return [datapack.format_fiscal_year(start_year + offset)
            for offset in range(span_forward, -span_back - 1, -1)]


def preferred_fiscal_year(fiscal_years: list[str]) -> str:
    current = datapack.current_fiscal_year()
    if current in fiscal_years:
        return current
    return fiscal_years[0] if fiscal_years else current


def apply_section_exclusions(pack_dir: str, excluded: list, log):
    """Honor the section checkboxes without touching the validated datapack module:
    unchecked sections get a headers-only CSV, so the deck builder renders its
    standard 'Section pending' note for them. The Excel pack keeps full data;
    rebuilding the pack restores the full CSVs."""
    if not excluded:
        return
    import pandas as pd
    csv_by_key = {sec_key: csv_name for csv_name, sec_key in TABLE_SPECS.values()}
    for sec_key in excluded:
        csv_names = [csv_by_key[sec_key]]
        for csv_name in csv_names:
            csv_path = Path(pack_dir) / csv_name
            if csv_path.is_file():
                hdr = pd.read_csv(csv_path, encoding="utf-8-sig", nrows=0)
                hdr.to_csv(csv_path, index=False, encoding="utf-8-sig")
        label = SECTION_LABEL_BY_KEY.get(sec_key, sec_key)
        log(f"    {label} | pending | excluded by user")


class QbrApp:
    def __init__(self, root, debug_bogus=False):
        self.root = root
        self.debug_bogus = debug_bogus
        self.q = queue.Queue()
        self.results = {}          # (cust, qtr_key) -> {"pack":, "deck":, "warnings":, "error":}
        self.customers = []
        self.busy = False
        self.fy_choices = fallback_fiscal_years()

        root.title("QBR Deck Builder")
        root.geometry("860x640")

        # -- top row: FY + quarter
        top = ttk.Frame(root, padding=6)
        top.pack(fill="x")
        ttk.Label(top, text="Fiscal year:").pack(side="left")
        self.fy_var = tk.StringVar(value=preferred_fiscal_year(self.fy_choices))
        self.fy_box = ttk.Combobox(top, textvariable=self.fy_var, values=self.fy_choices,
                       state="readonly", width=9)
        self.fy_box.pack(side="left", padx=(4, 16))
        self.fy_box.bind("<<ComboboxSelected>>", lambda _e: self.on_fy_change())
        ttk.Label(top, text="Last quarter:").pack(side="left")
        self.q_var = tk.StringVar()
        self.q_box = ttk.Combobox(top, textvariable=self.q_var, state="readonly", width=20)
        self.q_box.pack(side="left", padx=4)
        self.refresh_quarter_labels()
        ttk.Label(top, text="Planning period:").pack(side="left")
        self.period_var = tk.StringVar(value=PERIOD_CHOICES[0])
        ttk.Combobox(top, textvariable=self.period_var, values=PERIOD_CHOICES,
                     state="readonly", width=7).pack(side="left", padx=4)

        # -- second row: currency + independent cNOS and volume units
        cur_row = ttk.Frame(root, padding=(6, 0, 6, 0))
        cur_row.pack(fill="x")
        ttk.Label(cur_row, text="Currency:").pack(side="left")
        self.currency_var = tk.StringVar(value=CURRENCY_CHOICES[0])
        ttk.Combobox(cur_row, textvariable=self.currency_var, values=CURRENCY_CHOICES,
                     state="readonly", width=6).pack(side="left", padx=(4, 16))
        ttk.Label(cur_row, text="cNOS unit:").pack(side="left")
        self.cnos_unit_var = tk.StringVar(value=UNIT_CHOICES[0])
        ttk.Combobox(cur_row, textvariable=self.cnos_unit_var, values=UNIT_CHOICES,
                 state="readonly", width=4).pack(side="left", padx=(4, 12))
        ttk.Label(cur_row, text="Volume unit:").pack(side="left")
        self.volume_unit_var = tk.StringVar(value=UNIT_CHOICES[0])
        ttk.Combobox(cur_row, textvariable=self.volume_unit_var, values=UNIT_CHOICES,
                 state="readonly", width=4).pack(side="left", padx=4)
        ttk.Label(cur_row, text="   (LC = local; MM = millions, M = thousands)").pack(side="left")

        # -- middle: customers + sections
        mid = ttk.Frame(root, padding=6)
        mid.pack(fill="both", expand=False)

        cust_frame = ttk.LabelFrame(mid, text="Customers", padding=6)
        cust_frame.pack(side="left", fill="both", expand=True)
        self.all_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(cust_frame, text="All customers", variable=self.all_var,
                        command=self.on_all_toggle).pack(anchor="w")
        lb_frame = ttk.Frame(cust_frame)
        lb_frame.pack(fill="both", expand=True)
        self.listbox = tk.Listbox(lb_frame, selectmode=tk.MULTIPLE, height=9,
                                  exportselection=False)
        sb = ttk.Scrollbar(lb_frame, orient="vertical", command=self.listbox.yview)
        self.listbox.configure(yscrollcommand=sb.set)
        self.listbox.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.listbox.bind("<<ListboxSelect>>", lambda _e: self.update_buttons())
        ttk.Button(cust_frame, text="Reload customer list",
                   command=self.load_customers).pack(anchor="w", pady=(4, 0))

        sec_frame = ttk.LabelFrame(mid, text="Sections", padding=6)
        sec_frame.pack(side="left", fill="y", padx=(10, 0))
        self.sec_vars = {}
        for label, key in SECTION_LABELS:
            v = tk.BooleanVar(value=True)
            self.sec_vars[key] = v
            ttk.Checkbutton(sec_frame, text=label, variable=v).pack(anchor="w")

        # -- buttons
        btn = ttk.Frame(root, padding=6)
        btn.pack(fill="x")
        self.btn_packs = ttk.Button(btn, text="1. Build data packs",
                                    command=self.on_build_packs)
        self.btn_packs.pack(side="left", padx=(0, 6))
        self.btn_decks = ttk.Button(btn, text="2. Build decks",
                                    command=self.on_build_decks)
        self.btn_decks.pack(side="left", padx=(0, 6))
        self.btn_open = ttk.Button(btn, text="3. Open output folder",
                                   command=self.on_open_output)
        self.btn_open.pack(side="left")

        # -- log pane
        log_frame = ttk.LabelFrame(root, text="Progress", padding=4)
        log_frame.pack(fill="both", expand=True, padx=6, pady=(0, 6))
        self.log_text = scrolledtext.ScrolledText(log_frame, height=16, state="disabled",
                                                  wrap="word")
        self.log_text.pack(fill="both", expand=True)

        DATA_PACKS_DIR.mkdir(parents=True, exist_ok=True)
        DECKS_DIR.mkdir(parents=True, exist_ok=True)

        self.root.after(100, self.poll_queue)
        self.run_worker(self._startup_checks, done_summary=None)

    # ---------------------------------------------------------------- helpers

    def log(self, msg):
        self.q.put(("log", msg))

    def _append_log(self, msg):
        self.log_text.configure(state="normal")
        self.log_text.insert("end", msg + "\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def poll_queue(self):
        try:
            while True:
                item = self.q.get_nowait()
                kind = item[0]
                if kind == "log":
                    self._append_log(item[1])
                elif kind == "fiscal_years":
                    self.set_fiscal_years(item[1], item[2])
                elif kind == "customers":
                    self.set_customers(item[1])
                elif kind == "summary":
                    self.show_summary(item[1], item[2])
                elif kind == "errorbox":
                    messagebox.showerror(item[1], item[2])
                elif kind == "done":
                    self.set_busy(False)
        except queue.Empty:
            pass
        self.root.after(100, self.poll_queue)

    def set_busy(self, busy):
        self.busy = busy
        state = "disabled" if busy else "normal"
        self.btn_packs.configure(state=state)
        self.btn_open.configure(state=state)
        self.update_buttons()

    def update_buttons(self):
        """'Build decks' is enabled only when a data pack exists for at least one
        selected customer at the current FY/quarter."""
        if self.busy:
            self.btn_decks.configure(state="disabled")
            return
        _, _, _, qtr_key = datapack.quarter_months(self.fy_var.get(), self.quarter())
        has_pack = any(deckbuilder.has_datapack_files(
                   DATA_PACKS_DIR / f"{c}_{qtr_key}")
                       for c in self.selected_customers())
        self.btn_decks.configure(state="normal" if has_pack else "disabled")

    def run_worker(self, fn, done_summary="packs"):
        self.set_busy(True)

        def target():
            summary = None
            try:
                summary = fn()
            except Exception as exc:
                self.log(f"Operation failed: {exc}")
                self.q.put(("errorbox", "Operation failed", str(exc)))
            finally:
                if summary and done_summary:
                    self.q.put(("summary", summary[0], summary[1]))
                self.q.put(("done", None))

        threading.Thread(target=target, daemon=True).start()

    def refresh_quarter_labels(self):
        fy = self.fy_var.get()
        labels = [quarter_label(fy, q) for q in QUARTERS]
        self.q_box.configure(values=labels)
        self.q_var.set(labels[0])

    def quarter(self):
        return self.q_var.get().split(" ", 1)[0]   # "Q1 (Jul-Sep 2026)" -> "Q1"

    def set_fiscal_years(self, fiscal_years, selected=None):
        self.fy_choices = fiscal_years or fallback_fiscal_years()
        chosen = selected if selected in self.fy_choices else preferred_fiscal_year(self.fy_choices)
        self.fy_box.configure(values=self.fy_choices)
        self.fy_var.set(chosen)
        self.refresh_quarter_labels()

    def on_fy_change(self):
        self.refresh_quarter_labels()
        self.load_customers()
        self.update_buttons()

    def on_all_toggle(self):
        self.update_buttons()

    def selected_customers(self):
        if self.all_var.get():
            return list(self.customers)
        return [self.customers[i] for i in self.listbox.curselection()]

    def set_customers(self, customers):
        self.customers = customers
        if self.debug_bogus:
            self.customers.append("ZZZ Bogus Customer (debug)")
        self.listbox.delete(0, "end")
        for c in self.customers:
            self.listbox.insert("end", c)
        self.update_buttons()

    def selected_sections(self):
        return [key for _label, key in SECTION_LABELS if self.sec_vars[key].get()]

    def excluded_sections(self):
        return [key for _label, key in SECTION_LABELS if not self.sec_vars[key].get()]

    # ---------------------------------------------------------------- startup

    def _startup_checks(self):
        """First-run ODBC check + customer list load (worker thread)."""
        import pyodbc
        self.log("Checking database connection...")
        try:
            with pyodbc.connect(datapack.CONN, timeout=15):
                pass
        except Exception as exc:
            self.log(f"DB connection failed: {exc}")
            self.q.put(("errorbox", "Database connection", ODBC_HELP))
            return None
        fiscal_years = datapack.list_fiscal_years()
        chosen_fy = preferred_fiscal_year(fiscal_years)
        self.q.put(("fiscal_years", fiscal_years, chosen_fy))
        self.log(f"Database connection OK. Loading customers for {chosen_fy}...")
        custs = datapack.list_customers(chosen_fy)
        self.q.put(("customers", custs))
        self.log(f"Loaded {len(custs)} customers for {chosen_fy}.")
        return None

    def load_customers(self):
        self.run_worker(self._load_customers, done_summary=None)

    def _load_customers(self):
        try:
            custs = datapack.list_customers(self.fy_var.get())
        except Exception as exc:
            self.log(f"Could not load customers: {exc}")
            self.q.put(("errorbox", "Customer list",
                        f"Could not load the customer list.\n\n{exc}\n\n{ODBC_HELP}"))
            return None
        self.q.put(("customers", custs))
        self.log(f"Loaded {len(custs)} customers for {self.fy_var.get()}.")
        return None

    # ---------------------------------------------------------------- actions

    def on_build_packs(self):
        customers = self.selected_customers()
        if not customers:
            self._append_log("Select at least one customer (or tick 'All customers').")
            return
        self.run_worker(lambda: self._build_packs(customers), done_summary="packs")

    def _build_packs(self, customers):
        fy, quarter = self.fy_var.get(), self.quarter()
        period = self.period_var.get()
        currency = self.currency_var.get()
        cnos_unit = self.cnos_unit_var.get()
        volume_unit = self.volume_unit_var.get()
        _, _, _, qtr_key = datapack.quarter_months(fy, quarter)
        excluded = self.excluded_sections()
        self.log(f"=== Building data packs: {len(customers)} customer(s), "
                 f"{fy} {quarter}, 3b period {period}, cNOS {cnos_unit} {currency}, "
                 f"volume {volume_unit} ===")
        failures = []
        for i, cust in enumerate(customers, 1):
            self.log(f"[{i}/{len(customers)}] {cust}")
            try:
                pack_dir, manifest = datapack.build_datapack(
                    cust, fy, quarter, period=period, currency=currency,
                    cnos_unit=cnos_unit, volume_unit=volume_unit)
                apply_section_exclusions(pack_dir, excluded, self.log)
                warns = count_warnings(manifest)
                key = (cust, qtr_key)
                self.results.setdefault(key, {}).update(
                    pack=pack_dir, warnings=warns, error=None)
                self.log(f"    {cust} | data pack ready | warnings: {warns}")
            except Exception as exc:
                self.results.setdefault((cust, qtr_key), {}).update(error=str(exc))
                failures.append((cust, str(exc)))
                self.log(f"    {cust} | failed | {exc}")
        return self._summary("Data packs finished", customers, failures)

    def on_build_decks(self):
        customers = self.selected_customers()
        if not customers:
            self._append_log("Select at least one customer (or tick 'All customers').")
            return
        if not TEMPLATE.is_file():
            messagebox.showerror("Template missing",
                                 TEMPLATE_HELP.format(tpl=TEMPLATE, spec=PLACEHOLDER_MAP))
            return
        self.run_worker(lambda: self._build_decks(customers), done_summary="decks")

    def _build_decks(self, customers):
        fy, quarter = self.fy_var.get(), self.quarter()
        _, _, _, qtr_key = datapack.quarter_months(fy, quarter)
        self.log(f"=== Building decks: {len(customers)} customer(s), {fy} {quarter} ===")
        failures = []
        for i, cust in enumerate(customers, 1):
            pack_dir = DATA_PACKS_DIR / f"{cust}_{qtr_key}"
            if not pack_dir.is_dir() or not deckbuilder.has_datapack_files(pack_dir):
                self.log(f"[{i}/{len(customers)}] {cust}")
                reason = (f"data pack for {qtr_key} is empty; build the data pack first"
                          if pack_dir.is_dir() else f"no data pack for {qtr_key}")
                self.log(f"    {cust} | skipped | {reason}")
                failures.append((cust, reason))
                continue
            self.log(f"[{i}/{len(customers)}] {cust}")
            try:
                out = deckbuilder.build_deck(
                    str(pack_dir),
                    str(TEMPLATE),
                    str(DECKS_DIR),
                    progress=lambda idx, total, sec_key, status, detail, cust=cust:
                        self.log_deck_progress(cust, idx, total, sec_key, status, detail),
                )
                key = (cust, qtr_key)
                self.results.setdefault(key, {}).update(deck=out, error=None)
                self.log(f"    {cust} | deck ready")
            except Exception as exc:
                self.results.setdefault((cust, qtr_key), {}).update(error=str(exc))
                failures.append((cust, str(exc)))
                self.log(f"    {cust} | failed | {exc}")
        return self._summary("Decks finished", customers, failures)

    def log_deck_progress(self, cust, index, total, sec_key, status, detail):
        label = SECTION_LABEL_BY_KEY.get(sec_key, sec_key)
        msg = f"    {cust} | slide {index}/{total} | {label} | {status}"
        if detail and status in {"pending", "skipped"}:
            msg += f" | {detail}"
        self.log(msg)

    def on_open_output(self):
        DECKS_DIR.mkdir(parents=True, exist_ok=True)
        os.startfile(str(DECKS_DIR))

    # ---------------------------------------------------------------- summary

    def _summary(self, title, customers, failures):
        fy, quarter = self.fy_var.get(), self.quarter()
        _, _, _, qtr_key = datapack.quarter_months(fy, quarter)
        lines = [f"{fy} {quarter} ({qtr_key})", ""]
        for cust in customers:
            rec = self.results.get((cust, qtr_key), {})
            lines.append(cust)
            if rec.get("error"):
                lines.append(f"  FAILED: {rec['error']}")
            else:
                if rec.get("pack"):
                    lines.append(f"  pack: {rec['pack']}")
                if rec.get("deck"):
                    lines.append(f"  deck: {rec['deck']}")
                if "warnings" in rec:
                    lines.append(f"  warnings: {rec['warnings']}")
        if failures:
            lines += ["", f"Failures ({len(failures)}) - batch continued:"]
            for cust, err in failures:
                lines.append(f"  {cust}: {err}")
        else:
            lines += ["", "No failures."]
        return title, "\n".join(lines)

    def show_summary(self, title, text):
        dlg = tk.Toplevel(self.root)
        dlg.title(title)
        dlg.geometry("720x420")
        st = scrolledtext.ScrolledText(dlg, wrap="word")
        st.pack(fill="both", expand=True, padx=6, pady=6)
        st.insert("end", text)
        st.configure(state="disabled")
        ttk.Button(dlg, text="OK", command=dlg.destroy).pack(pady=(0, 6))


# ---------------------------------------------------------------- headless self-test

def selftest(customers, fy, quarter, currency="LC", cnos_unit="MM", volume_unit="MM"):
    """Run packs + decks without the GUI (used to smoke-test the exe).
    Also writes selftest_log.txt next to the exe, since a --windowed exe
    has no console to print to."""
    log_path = BASE_DIR / "selftest_log.txt"

    def out(msg):
        print(msg)
        with open(log_path, "a", encoding="utf-8") as fh:
            fh.write(msg + "\n")

    out(f"=== QBRDeckBuilder selftest {datetime.now():%Y-%m-%d %H:%M:%S} "
        f"| {fy} {quarter} | cNOS {cnos_unit} {currency}, volume {volume_unit} "
        f"| customers: {', '.join(customers)}")
    if not TEMPLATE.is_file():
        out(TEMPLATE_HELP.format(tpl=TEMPLATE, spec=PLACEHOLDER_MAP))
        return 1
    failures = 0
    for cust in customers:
        out(f"--- {cust}: data pack ({fy} {quarter})")
        try:
            pack_dir, manifest = datapack.build_datapack(cust, fy, quarter,
                currency=currency, cnos_unit=cnos_unit, volume_unit=volume_unit)
            out(f"    pack: {pack_dir}  warnings: {count_warnings(manifest)}")
        except Exception as exc:
            out(f"    PACK FAILED: {exc}")
            failures += 1
            continue
        try:
            deck = deckbuilder.build_deck(str(pack_dir), str(TEMPLATE), str(DECKS_DIR))
            out(f"    deck: {deck}")
        except Exception as exc:
            out(f"    DECK FAILED: {exc}")
            failures += 1
    out(f"selftest done, failures={failures}")
    return 0 if failures == 0 else 1


def main():
    p = argparse.ArgumentParser(description="QBR Deck Factory - GUI runner")
    p.add_argument("--debug-bogus", action="store_true",
                   help="append a bogus customer to the list to test batch resilience")
    p.add_argument("--selftest", nargs="+", metavar="CUSTOMER",
                   help="headless: build packs+decks for the given customers, no GUI")
    p.add_argument("--fy", default=datapack.current_fiscal_year())
    p.add_argument("--quarter", default="Q1")
    p.add_argument("--currency", default="LC", choices=["LC", "USD", "EUR"])
    p.add_argument("--cnos-unit", "--unit", dest="cnos_unit", default="MM",
                   choices=["MM", "M"], help="cNOS unit: MM = millions, M = thousands")
    p.add_argument("--volume-unit", default="MM", choices=["MM", "M"],
                   help="Volume unit: MM = millions, M = thousands")
    a = p.parse_args()

    if a.selftest:
        return selftest(a.selftest, a.fy, a.quarter, a.currency,
                        a.cnos_unit, a.volume_unit)

    root = tk.Tk()
    QbrApp(root, debug_bogus=a.debug_bogus)
    root.mainloop()
    return 0


if __name__ == "__main__":
    sys.exit(main())
