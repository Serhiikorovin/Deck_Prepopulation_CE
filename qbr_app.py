# -*- coding: utf-8 -*-
"""QBR Deck Factory - Build 5: tkinter GUI runner + exe entry point.

Runs the whole pipeline for one or many customers in one go:
  1. Build data packs  -> datapack.build_datapack(cust, fy, quarter) per customer
  2. Build decks       -> deckbuilder.build_deck(pack_dir, template, decks_dir)
  3. Open output folder

Extends the sufficiency-exe pattern (Handoff_Prompt_Sufficiency_Exe.md): stdlib
tkinter GUI, DB work on a worker thread (GUI never freezes), PyInstaller onefile.

Run as script:   python qbr_app.py
Debug flag:      python qbr_app.py --debug-bogus   (adds a bogus customer to the list
                 to prove batch resilience: batch completes, failure is logged)
Headless test:   qbr_app.py --selftest "Ahold CZ" "Rossmann CZ" [--fy FY26/27]
                 [--quarter Q1]  - runs packs+decks without the GUI, exit code 0/1.

Frozen exe: output goes next to the exe (data_packs\\, decks\\); the template is
expected at <exe folder>\\templates\\Standard_ERM_Deck.pptx (only needed for decks).
"""
import argparse
import contextlib
import os
import queue
import sys
import threading
import traceback
from datetime import datetime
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
    for p in (str(BASE_DIR), str(BASE_DIR.parent)):
        if p not in sys.path:
            sys.path.insert(0, p)

import datapack
import deckbuilder
from deckbuilder import TABLE_SPECS
import sufficiency_outlook as so

import tkinter as tk
from tkinter import messagebox, scrolledtext, ttk

if getattr(sys, "frozen", False):
    datapack.FACTORY_DIR = BASE_DIR
    deckbuilder.FACTORY_DIR = BASE_DIR

DATA_PACKS_DIR = BASE_DIR / "data_packs"
DECKS_DIR = BASE_DIR / "decks"
TEMPLATE = BASE_DIR / "templates" / "Standard_ERM_Deck.pptx"
PLACEHOLDER_MAP = BASE_DIR / "templates" / "placeholder_map.md"

FY_CHOICES = ["FY26/27", "FY25/26"]
QUARTERS = ["Q1", "Q2", "Q3", "Q4"]
PERIOD_CHOICES = ["H1", "H1+H2"]          # 3b balance planning period
SECTION_LABELS = [                        # (checkbox label, manifest/CSV section key)
    ("Sufficiency Outlook", "01_SuffOutlook"),
    ("Balance (3b)", "02_Balance"),
    ("Balance by quarter (hidden)", "02_BalanceByQuarter"),
    ("Outlook - 5-quarter history", "03_OutlookHistory"),
    ("Outlook - base plan (P6M run-rate)", "04_BasePlan"),
    ("Outlook - stretch (help needed)", "05_Stretch"),
]
ODBC_HELP = ("Could not connect to the database.\n\n"
             "Install 'ODBC Driver 18 for SQL Server' and connect to the "
             "corporate network/VPN, then restart the app.")
TEMPLATE_HELP = ("The standard deck template is missing:\n  {tpl}\n\n"
                 "Ask for 'Standard_ERM_Deck.pptx' and place it in the templates\\ "
                 "folder.\nPlaceholder spec: {spec}")


def quarter_label(fy: str, quarter: str) -> str:
    """'Q1 (Jul-Sep 2026)' style dropdown label for the chosen FY."""
    _, months_mmyyyy, _, _ = datapack.quarter_months(fy, quarter)
    first, last = so.mlabel(months_mmyyyy[0]), so.mlabel(months_mmyyyy[-1])
    return f"{quarter} ({first[:3]}-{last.replace('-', ' ')})"   # e.g. Q1 (Jul-Sep 2026)


def count_warnings(manifest: dict) -> int:
    return sum(len(s.get("warnings", [])) for s in manifest.get("sections", {}).values())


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
        csv_path = Path(pack_dir) / csv_by_key[sec_key]
        if csv_path.is_file():
            hdr = pd.read_csv(csv_path, encoding="utf-8-sig", nrows=0)
            hdr.to_csv(csv_path, index=False, encoding="utf-8-sig")
            log(f"  section {sec_key} excluded by user -> deck slide will show "
                "'Section pending'")


class _LogWriter:
    """File-like object routing print() output from worker threads into the GUI log."""
    def __init__(self, q):
        self.q = q

    def write(self, text):
        text = text.rstrip()
        if text:
            self.q.put(("log", text))

    def flush(self):
        pass


class QbrApp:
    def __init__(self, root, debug_bogus=False):
        self.root = root
        self.debug_bogus = debug_bogus
        self.q = queue.Queue()
        self.results = {}          # (cust, qtr_key) -> {"pack":, "deck":, "warnings":, "error":}
        self.customers = []
        self.busy = False

        root.title("QBR Deck Builder")
        root.geometry("860x640")

        # -- top row: FY + quarter
        top = ttk.Frame(root, padding=6)
        top.pack(fill="x")
        ttk.Label(top, text="Fiscal year:").pack(side="left")
        self.fy_var = tk.StringVar(value=FY_CHOICES[0])
        fy_box = ttk.Combobox(top, textvariable=self.fy_var, values=FY_CHOICES,
                              state="readonly", width=9)
        fy_box.pack(side="left", padx=(4, 16))
        fy_box.bind("<<ComboboxSelected>>", lambda _e: self.on_fy_change())
        ttk.Label(top, text="Quarter:").pack(side="left")
        self.q_var = tk.StringVar()
        self.q_box = ttk.Combobox(top, textvariable=self.q_var, state="readonly", width=20)
        self.q_box.pack(side="left", padx=4)
        self.refresh_quarter_labels()
        ttk.Label(top, text="   3b planning period:").pack(side="left")
        self.period_var = tk.StringVar(value=PERIOD_CHOICES[0])
        ttk.Combobox(top, textvariable=self.period_var, values=PERIOD_CHOICES,
                     state="readonly", width=7).pack(side="left", padx=4)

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
        self.btn_comments = ttk.Button(btn, text="Balance comments (3b)...",
                                       command=self.on_edit_comments)
        self.btn_comments.pack(side="left", padx=(0, 6))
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
        self.btn_comments.configure(state=state)
        self.btn_open.configure(state=state)
        self.update_buttons()

    def update_buttons(self):
        """'Build decks' is enabled only when a data pack exists for at least one
        selected customer at the current FY/quarter."""
        if self.busy:
            self.btn_decks.configure(state="disabled")
            return
        _, _, _, qtr_key = datapack.quarter_months(self.fy_var.get(), self.quarter())
        has_pack = any((DATA_PACKS_DIR / f"{c}_{qtr_key}").is_dir()
                       for c in self.selected_customers())
        self.btn_decks.configure(state="normal" if has_pack else "disabled")

    def run_worker(self, fn, done_summary="packs"):
        self.set_busy(True)
        writer = _LogWriter(self.q)

        def target():
            summary = None
            try:
                with contextlib.redirect_stdout(writer), \
                     contextlib.redirect_stderr(writer):
                    summary = fn()
            except Exception:
                self.log(traceback.format_exc())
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
            with pyodbc.connect(so.CONN, timeout=15):
                pass
        except Exception as exc:
            self.log(f"DB connection failed: {exc}")
            self.q.put(("errorbox", "Database connection", ODBC_HELP))
            return None
        self.log("Database connection OK. Loading customers...")
        self._load_customers()
        return None

    def load_customers(self):
        self.run_worker(self._load_customers, done_summary=None)

    def _load_customers(self):
        try:
            custs = so.list_customers(self.fy_var.get())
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
        _, _, _, qtr_key = datapack.quarter_months(fy, quarter)
        excluded = self.excluded_sections()
        self.log(f"=== Building data packs: {len(customers)} customer(s), "
                 f"{fy} {quarter}, 3b period {period} ===")
        lines, failures = [], []
        for i, cust in enumerate(customers, 1):
            self.log(f"[{i}/{len(customers)}] {cust} ...")
            try:
                pack_dir, manifest = datapack.build_datapack(cust, fy, quarter,
                                                             period=period)
                apply_section_exclusions(pack_dir, excluded, self.log)
                warns = count_warnings(manifest)
                key = (cust, qtr_key)
                self.results.setdefault(key, {}).update(
                    pack=pack_dir, warnings=warns, error=None)
                self.log(f"  pack: {pack_dir}  (warnings: {warns})")
                for name, s in manifest["sections"].items():
                    for w in s.get("warnings", []):
                        self.log(f"  WARNING [{name}]: {w}")
            except Exception as exc:
                self.results.setdefault((cust, qtr_key), {}).update(error=str(exc))
                failures.append((cust, str(exc)))
                self.log(f"  FAILED: {exc}")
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
        lines, failures = [], []
        for i, cust in enumerate(customers, 1):
            pack_dir = DATA_PACKS_DIR / f"{cust}_{qtr_key}"
            if not pack_dir.is_dir():
                self.log(f"[{i}/{len(customers)}] {cust}: no data pack for {qtr_key} - "
                         "run '1. Build data packs' first. Skipped.")
                failures.append((cust, f"no data pack for {qtr_key}"))
                continue
            self.log(f"[{i}/{len(customers)}] {cust} ...")
            try:
                out = deckbuilder.build_deck(str(pack_dir), str(TEMPLATE), str(DECKS_DIR))
                key = (cust, qtr_key)
                self.results.setdefault(key, {}).update(deck=out, error=None)
                self.log(f"  deck: {out}")
            except Exception as exc:
                self.results.setdefault((cust, qtr_key), {}).update(error=str(exc))
                failures.append((cust, str(exc)))
                self.log(f"  FAILED: {exc}")
        return self._summary("Decks finished", customers, failures)

    def on_open_output(self):
        DECKS_DIR.mkdir(parents=True, exist_ok=True)
        os.startfile(str(DECKS_DIR))

    # ---------------------------------------------------------------- 3b comments

    def on_edit_comments(self):
        """Free-text 3b balance comments per category, saved into the data pack
        folder (balance_comments.json) and merged into the deck at build time."""
        import json
        import pandas as pd
        customers = self.selected_customers()
        if len(customers) != 1:
            messagebox.showinfo("Balance comments",
                                "Select exactly one customer to edit comments.")
            return
        cust = customers[0]
        _, _, _, qtr_key = datapack.quarter_months(self.fy_var.get(), self.quarter())
        pack_dir = DATA_PACKS_DIR / f"{cust}_{qtr_key}"
        csv_path = pack_dir / "02_Balance.csv"
        if not csv_path.is_file():
            messagebox.showinfo("Balance comments",
                                f"No data pack for {cust} {qtr_key} yet - "
                                "run '1. Build data packs' first.")
            return
        cats = [c for c in pd.read_csv(csv_path, encoding="utf-8-sig")["Category"]
                if str(c).strip().lower() != "all"]
        json_path = pack_dir / "balance_comments.json"
        existing = {}
        if json_path.is_file():
            try:
                existing = json.loads(json_path.read_text(encoding="utf-8"))
            except ValueError:
                pass

        dlg = tk.Toplevel(self.root)
        dlg.title(f"3b balance comments - {cust} {qtr_key}")
        dlg.geometry("640x520")
        dlg.transient(self.root)
        canvas = tk.Canvas(dlg, highlightthickness=0)
        sb = ttk.Scrollbar(dlg, orient="vertical", command=canvas.yview)
        inner = ttk.Frame(canvas, padding=8)
        inner.bind("<Configure>",
                   lambda _e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=inner, anchor="nw")
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        entries = {}
        for cat in cats:
            row = ttk.Frame(inner)
            row.pack(fill="x", pady=2)
            ttk.Label(row, text=str(cat), width=20).pack(side="left")
            e = ttk.Entry(row, width=60)
            e.insert(0, str(existing.get(str(cat), "")))
            e.pack(side="left", fill="x", expand=True, padx=(6, 0))
            entries[str(cat)] = e

        def save():
            data = {cat: e.get().strip() for cat, e in entries.items()}
            data = {k: v for k, v in data.items() if v}
            json_path.write_text(json.dumps(data, ensure_ascii=False, indent=2),
                                 encoding="utf-8")
            self.log(f"  comments saved: {json_path} ({len(data)} categories)")
            dlg.destroy()

        ttk.Button(inner, text="Save comments", command=save).pack(anchor="e",
                                                                   pady=(10, 0))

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

def selftest(customers, fy, quarter):
    """Run packs + decks without the GUI (used to smoke-test the exe).
    Also writes selftest_log.txt next to the exe, since a --windowed exe
    has no console to print to."""
    log_path = BASE_DIR / "selftest_log.txt"

    def out(msg):
        print(msg)
        with open(log_path, "a", encoding="utf-8") as fh:
            fh.write(msg + "\n")

    out(f"=== QBRDeckBuilder selftest {datetime.now():%Y-%m-%d %H:%M:%S} "
        f"| {fy} {quarter} | customers: {', '.join(customers)}")
    if not TEMPLATE.is_file():
        out(TEMPLATE_HELP.format(tpl=TEMPLATE, spec=PLACEHOLDER_MAP))
        return 1
    failures = 0
    for cust in customers:
        out(f"--- {cust}: data pack ({fy} {quarter})")
        try:
            pack_dir, manifest = datapack.build_datapack(cust, fy, quarter)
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
    p.add_argument("--fy", default="FY26/27")
    p.add_argument("--quarter", default="Q1")
    a = p.parse_args()

    if a.selftest:
        return selftest(a.selftest, a.fy, a.quarter)

    root = tk.Tk()
    QbrApp(root, debug_bogus=a.debug_bogus)
    root.mainloop()
    return 0


if __name__ == "__main__":
    sys.exit(main())
