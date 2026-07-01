"""Bank Statement Analyzer - desktop app.

Double-click to launch. Pick an Excel/PDF bank statement, click Analyze, and
get an Excel file with a Beneficiary / Sender Name column (translated to
English, with Bank Charges / Salary Payable / Reversal labels).
"""

from __future__ import annotations

import os
import sys
import threading
import traceback

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

# Allow running both as a script and from a frozen (PyInstaller) bundle.
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from bank_analyzer.core import analyze  # noqa: E402

import utils.transport
import utils.session
APP_TITLE = "Bank Statement Analyzer"
BG = "#0f1b2d"
CARD = "#16263d"
ACCENT = "#2d7ff9"
TEXT = "#e8eef7"
MUTED = "#9fb2cc"


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("640x460")
        self.minsize(560, 440)
        self.configure(bg=BG)

        self.input_path = tk.StringVar()
        self.translate_var = tk.BooleanVar(value=True)
        self.status = tk.StringVar(value="Choose a bank statement to begin.")
        self._busy = False

        self._build_ui()

    # ----- UI ---------------------------------------------------------------
    def _build_ui(self):
        header = tk.Frame(self, bg=BG)
        header.pack(fill="x", padx=24, pady=(22, 8))
        tk.Label(
            header, text="Bank Statement Analyzer", bg=BG, fg=TEXT,
            font=("Helvetica", 20, "bold"),
        ).pack(anchor="w")
        tk.Label(
            header,
            text="Excel or PDF in  →  beneficiary / sender names out (Arabic auto-translated).",
            bg=BG, fg=MUTED, font=("Helvetica", 11),
        ).pack(anchor="w", pady=(2, 0))

        card = tk.Frame(self, bg=CARD)
        card.pack(fill="both", expand=True, padx=24, pady=12)

        # File picker
        tk.Label(card, text="1.  Bank statement file", bg=CARD, fg=TEXT,
                 font=("Helvetica", 12, "bold")).pack(anchor="w", padx=18, pady=(18, 6))
        pick = tk.Frame(card, bg=CARD)
        pick.pack(fill="x", padx=18)
        self.path_entry = tk.Entry(
            pick, textvariable=self.input_path, font=("Helvetica", 11),
            bg="#0c1626", fg=TEXT, insertbackground=TEXT, relief="flat",
        )
        self.path_entry.pack(side="left", fill="x", expand=True, ipady=7, padx=(0, 8))
        tk.Button(
            pick, text="Browse…", command=self.browse, bg=ACCENT, fg="white",
            relief="flat", font=("Helvetica", 11, "bold"), padx=16, cursor="hand2",
        ).pack(side="left")

        # Options
        tk.Label(card, text="2.  Options", bg=CARD, fg=TEXT,
                 font=("Helvetica", 12, "bold")).pack(anchor="w", padx=18, pady=(18, 6))
        tk.Checkbutton(
            card, text="Translate Arabic to English (uses the internet)",
            variable=self.translate_var, bg=CARD, fg=TEXT, selectcolor=CARD,
            activebackground=CARD, activeforeground=TEXT, font=("Helvetica", 11),
        ).pack(anchor="w", padx=18)

        # Run
        tk.Label(card, text="3.  Run", bg=CARD, fg=TEXT,
                 font=("Helvetica", 12, "bold")).pack(anchor="w", padx=18, pady=(18, 6))
        self.run_btn = tk.Button(
            card, text="Analyze  ▶", command=self.run_clicked, bg="#22c55e",
            fg="white", relief="flat", font=("Helvetica", 13, "bold"),
            padx=24, pady=10, cursor="hand2",
        )
        self.run_btn.pack(anchor="w", padx=18)

        self.progress = ttk.Progressbar(card, mode="determinate", maximum=100)
        self.progress.pack(fill="x", padx=18, pady=(16, 4))

        tk.Label(card, textvariable=self.status, bg=CARD, fg=MUTED,
                 font=("Helvetica", 10), wraplength=540, justify="left").pack(
            anchor="w", padx=18, pady=(2, 14))

        tk.Label(
            self, text="Output is saved next to your input file as ‘<name>_analyzed.xlsx’.",
            bg=BG, fg=MUTED, font=("Helvetica", 9),
        ).pack(pady=(0, 12))

    # ----- Actions ----------------------------------------------------------
    def browse(self):
        path = filedialog.askopenfilename(
            title="Choose a bank statement",
            filetypes=[
                ("Bank statements", "*.xlsx *.xlsm *.xls *.pdf"),
                ("Excel files", "*.xlsx *.xlsm *.xls"),
                ("PDF files", "*.pdf"),
                ("All files", "*.*"),
            ],
        )
        if path:
            self.input_path.set(path)
            self.status.set(f"Ready: {os.path.basename(path)}")

    def run_clicked(self):
        if self._busy:
            return
        path = self.input_path.get().strip()
        if not path:
            messagebox.showwarning(APP_TITLE, "Please choose a bank statement file first.")
            return
        if not os.path.exists(path):
            messagebox.showerror(APP_TITLE, "That file does not exist.")
            return

        base, _ = os.path.splitext(path)
        out_path = base + "_analyzed.xlsx"

        self._busy = True
        self.run_btn.config(state="disabled", text="Working…")
        self.progress.config(value=0)
        self.status.set("Reading file…")

        thread = threading.Thread(
            target=self._worker, args=(path, out_path, self.translate_var.get()), daemon=True
        )
        thread.start()

    def _worker(self, path, out_path, translate_enabled):
        def progress(done, total, name):
            pct = int(done / max(total, 1) * 100)
            self.after(0, lambda: self._update_progress(pct, done, total))

        try:
            summary = analyze(path, out_path, translate_enabled=translate_enabled, progress=progress)
            self.after(0, lambda: self._done(summary))
        except Exception as exc:  # noqa: BLE001
            tb = traceback.format_exc()
            self.after(0, lambda: self._failed(exc, tb))

    def _update_progress(self, pct, done, total):
        self.progress.config(value=pct)
        self.status.set(f"Processing transactions…  {done}/{total}")

    def _done(self, summary):
        self._busy = False
        self.run_btn.config(state="normal", text="Analyze  ▶")
        self.progress.config(value=100)
        self.status.set(
            f"Done. {summary['rows']} rows · {summary['named']} names · "
            f"{summary['bank_charges']} bank charges · {summary['reversals']} reversals."
        )
        if messagebox.askyesno(
            APP_TITLE,
            f"Saved:\n{summary['output_path']}\n\nOpen the output file now?",
        ):
            self._open_file(summary["output_path"])

    def _failed(self, exc, tb):
        self._busy = False
        self.run_btn.config(state="normal", text="Analyze  ▶")
        self.progress.config(value=0)
        self.status.set(f"Error: {exc}")
        messagebox.showerror(APP_TITLE, f"Something went wrong:\n\n{exc}\n\n{tb}")

    @staticmethod
    def _open_file(path):
        try:
            if sys.platform.startswith("darwin"):
                os.system(f'open "{path}"')
            elif os.name == "nt":
                os.startfile(path)  # type: ignore[attr-defined]
            else:
                os.system(f'xdg-open "{path}"')
        except Exception:
            pass


if __name__ == "__main__":
    App().mainloop()
