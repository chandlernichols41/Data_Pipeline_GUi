#!/usr/bin/env python3
"""
Pipeline GUI
============
Unified launcher for three behavioural data pipelines:
  1. Hamberger Naming Task (HNT)
  2. Self-Paced Reading (SPR)
  3. PsyToolKit Executive Function tasks

Each pipeline has a REDCap API upload toggle and a global switcher for
Test vs. Production REDCap.

Requires: tkinter (built-in), openpyxl, requests
Optional: pip install tkinterdnd2   (enables drag-and-drop)
"""

import importlib.util
import io
import os
import sys
import threading
import traceback
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk

# ── Drag-and-drop (optional) ──────────────────────────────────────────────────
try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    _DND = True
except ImportError:
    _DND = False

# ── Pipeline script paths ─────────────────────────────────────────────────────
_BASE = str(Path(__file__).resolve().parent)

_SCRIPTS = {
    "hamb": os.path.join(_BASE, "ABCHamberger", "Hamberger_code",
                         "Hamberger_raw_to_results_wAPI.py"),
    "spr":  os.path.join(_BASE, "ABCself_paced_reading", "SPR_code",
                         "spr_pipeline_wAPI.py"),
    "psy":  os.path.join(_BASE, "ABC_Psytoolkit_March", "Psytoolkit_code",
                         "updated_psytoolkitparser_chandler.py"),
}

# ── REDCap credentials (loaded from redcap_config.txt) ───────────────────────
_RC_CONFIG_PATH = Path(__file__).resolve().parent / "redcap_config.txt"

if not _RC_CONFIG_PATH.exists():
    sys.exit(
        f"ERROR: Config file not found at {_RC_CONFIG_PATH}\n"
        "Copy redcap_config.txt.example to redcap_config.txt and fill in your tokens.\n"
        "NEVER commit redcap_config.txt to version control."
    )

_rc = {}
for _line in _RC_CONFIG_PATH.read_text().splitlines():
    _line = _line.strip()
    if "=" in _line and not _line.startswith("#"):
        _k, _v = _line.split("=", 1)
        _rc[_k.strip()] = _v.strip()

for _key in ("redcap_api_url", "test_token", "production_token"):
    if _key not in _rc:
        sys.exit(f"ERROR: '{_key}' missing from {_RC_CONFIG_PATH}")

REDCAP_API_URL = _rc["redcap_api_url"]

REDCAP_ENVS = {
    "test": {
        "label":   "Test REDCap Project",
        "token":   _rc["test_token"],
        "bar_bg":  "#2e7d32",   # dark green  → safe / practice
        "bar_fg":  "#ffffff",
        "tag":     "TEST",
    },
    "production": {
        "label":   "Production REDCap Project",
        "token":   _rc["production_token"],
        "bar_bg":  "#b85c00",   # amber/orange → caution
        "bar_fg":  "#ffffff",
        "tag":     "LIVE",
    },
}

# Module-level StringVar set in main(); tabs read it to get the active token.
_redcap_env: tk.StringVar | None = None

def _active_token() -> str:
    env = _redcap_env.get() if _redcap_env else "test"
    return REDCAP_ENVS[env]["token"]

# ── Colours / fonts ───────────────────────────────────────────────────────────
ACCENT  = "#1f6aa5"
BG      = "#f2f2f2"
ENTRY   = "#ddeeff"
SUCCESS = "#27ae60"
ERR     = "#c0392b"
FONT    = ("Segoe UI", 10)
BOLD    = ("Segoe UI", 10, "bold")
MONO    = ("Consolas", 9)


# ── Helpers ───────────────────────────────────────────────────────────────────

def _strip_dnd(raw: str) -> str:
    """tkinterdnd2 wraps paths with spaces in { } on Windows."""
    raw = raw.strip()
    if raw.startswith("{") and raw.endswith("}"):
        raw = raw[1:-1]
    return raw


def _load_module(key: str):
    """Load a pipeline script as a module without executing the __main__ block."""
    path = _SCRIPTS[key]
    spec = importlib.util.spec_from_file_location(f"_abc_{key}_{id(path)}", path)
    mod  = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


class _Tee(io.TextIOBase):
    """Redirect stdout/stderr to a GUI callback (called from worker thread)."""
    def __init__(self, cb):
        self._cb = cb

    def write(self, s):
        if s:
            self._cb(s)
        return len(s)

    def flush(self):
        pass


# ── REDCap environment banner ─────────────────────────────────────────────────

class _RedcapBar(tk.Frame):
    """
    A full-width banner below the header that lets the user switch between
    the test and production REDCap projects.  Background colour changes to
    clearly signal which environment is active.
    """

    def __init__(self, parent, env_var: tk.StringVar, **kw):
        super().__init__(parent, **kw)
        self._var = env_var
        self._var.trace_add("write", lambda *_: self._refresh())
        self._build()
        self._refresh()

    def _build(self):
        # Left label
        self._left = tk.Label(
            self, text="REDCap Target:",
            font=("Segoe UI", 9, "bold"), padx=12, pady=6,
        )
        self._left.pack(side="left")

        # Radio buttons
        for key, cfg in REDCAP_ENVS.items():
            rb = tk.Radiobutton(
                self,
                text=f"  [{cfg['tag']}]  {cfg['label']}",
                variable=self._var,
                value=key,
                font=("Segoe UI", 9, "bold"),
                relief="flat",
                padx=10,
                pady=4,
                cursor="hand2",
            )
            rb.pack(side="left", padx=6)
            # store refs so we can recolour them on refresh
            setattr(self, f"_rb_{key}", rb)

        # Right-side warning label (only visible in production)
        self._warn = tk.Label(
            self,
            text="⚠  LIVE DATABASE — changes are permanent",
            font=("Segoe UI", 9, "bold"),
            padx=14,
        )
        self._warn.pack(side="right")

    def _refresh(self):
        env = self._var.get()
        cfg = REDCAP_ENVS[env]
        bg  = cfg["bar_bg"]
        fg  = cfg["bar_fg"]

        self.configure(bg=bg)
        self._left.configure(bg=bg, fg=fg)
        self._warn.configure(
            bg=bg, fg=fg,
            text="⚠  LIVE DATABASE — changes are permanent" if env == "production" else "",
        )

        for key in REDCAP_ENVS:
            rb = getattr(self, f"_rb_{key}", None)
            if rb:
                rb.configure(
                    bg=bg, fg=fg,
                    activebackground=bg, activeforeground=fg,
                    selectcolor=bg,
                )


# ── Reusable drop-zone widget ─────────────────────────────────────────────────

class _DropEntry(tk.Frame):
    """Entry field with optional drag-and-drop and a Browse button."""

    def __init__(self, parent, label: str, pick_file: bool = False,
                 filetypes=None, **kwargs):
        super().__init__(parent, bg=BG, **kwargs)
        self._pick_file = pick_file
        self._filetypes = filetypes or [("All files", "*.*")]
        self.var = tk.StringVar()

        tk.Label(self, text=label, font=BOLD, bg=BG, fg="#333").pack(anchor="w")

        row = tk.Frame(self, bg=BG)
        row.pack(fill="x")

        self._entry = tk.Entry(
            row, textvariable=self.var, font=MONO,
            bg=ENTRY, relief="flat", width=62,
        )
        self._entry.pack(side="left", fill="x", expand=True, ipady=5)

        if _DND:
            self._entry.drop_target_register(DND_FILES)
            self._entry.dnd_bind("<<Drop>>", self._on_drop)

        tk.Button(
            row, text="Browse…", font=FONT, relief="flat",
            bg="#cccccc", cursor="hand2", command=self._browse,
        ).pack(side="left", padx=(6, 0))

    def _on_drop(self, event):
        self.var.set(_strip_dnd(event.data))

    def _browse(self):
        if self._pick_file:
            p = filedialog.askopenfilename(filetypes=self._filetypes)
        else:
            p = filedialog.askdirectory()
        if p:
            self.var.set(p)

    def get(self) -> str:
        return self.var.get().strip()


# ── Base tab ──────────────────────────────────────────────────────────────────

class _PipelineTab(tk.Frame):

    TITLE = "Pipeline"
    DESC  = ""

    def __init__(self, parent, **kw):
        super().__init__(parent, bg=BG, **kw)
        self._use_redcap = tk.BooleanVar(value=False)
        self._running    = False
        self._build()

    # Subclasses override these ------------------------------------------------

    def _build_inputs(self, body: tk.Frame):
        raise NotImplementedError

    def _validate(self) -> bool:
        return True

    def _run_pipeline(self, use_redcap: bool):
        raise NotImplementedError

    # Internal -----------------------------------------------------------------

    def _build(self):
        pad = dict(padx=16, pady=4)

        tk.Label(self, text=self.TITLE, font=("Segoe UI", 13, "bold"),
                 bg=BG, fg="#1a1a1a").pack(anchor="w", padx=16, pady=(14, 0))

        if self.DESC:
            tk.Label(self, text=self.DESC, font=("Segoe UI", 9), bg=BG,
                     fg="#666", wraplength=620, justify="left"
                     ).pack(anchor="w", padx=16, pady=(2, 8))

        ttk.Separator(self, orient="horizontal").pack(fill="x", padx=16, pady=4)

        body = tk.Frame(self, bg=BG)
        body.pack(fill="x", padx=16, pady=4)
        self._build_inputs(body)

        # REDCap upload toggle
        rc = tk.Frame(self, bg=BG)
        rc.pack(anchor="w", **pad)
        tk.Checkbutton(
            rc, text=" Upload results to REDCap",
            variable=self._use_redcap,
            font=FONT, bg=BG, activebackground=BG, fg="#333",
            selectcolor="#ddeeff",
        ).pack(side="left")
        tk.Label(rc, text="(uses the REDCap target selected above)",
                 font=("Segoe UI", 9), bg=BG, fg="#999").pack(side="left", padx=6)

        # Run button
        self._run_btn = tk.Button(
            self, text="▶   Run Pipeline",
            font=("Segoe UI", 11, "bold"),
            bg=ACCENT, fg="white", relief="flat",
            padx=16, pady=8, cursor="hand2",
            command=self._on_run,
        )
        self._run_btn.pack(anchor="w", **pad)

        # Log
        tk.Label(self, text="Output Log", font=BOLD, bg=BG, fg="#333"
                 ).pack(anchor="w", padx=16, pady=(10, 0))
        self._log = scrolledtext.ScrolledText(
            self, font=MONO, height=16, bg="#1e1e1e", fg="#d4d4d4",
            insertbackground="white", relief="flat", wrap="word",
            state="disabled",
        )
        self._log.pack(fill="both", expand=True, padx=16, pady=(4, 14))
        self._log.tag_config("err",  foreground=ERR)
        self._log.tag_config("ok",   foreground=SUCCESS)
        self._log.tag_config("hdr",  foreground="#4ec9b0")
        self._log.tag_config("warn", foreground="#f0a500")

    def _on_run(self):
        if self._running:
            return
        if not self._validate():
            return

        use_redcap = self._use_redcap.get()
        env        = _redcap_env.get() if _redcap_env else "test"

        # Extra confirmation before writing to the live database
        if use_redcap and env == "production":
            if not messagebox.askyesno(
                "Confirm LIVE upload",
                f"You are about to upload to the LIVE REDCap project:\n\n"
                f"  {REDCAP_ENVS['production']['label']}\n\n"
                f"This will permanently modify the database.\n\n"
                f"Continue?",
                icon="warning",
            ):
                return

        self._running = True
        self._run_btn.config(state="disabled", text="⏳   Running…")
        self._log_clear()
        self._log_append("hdr", f"=== {self.TITLE} ===\n")

        if use_redcap:
            env_cfg = REDCAP_ENVS[env]
            tag     = "warn" if env == "production" else "ok"
            self._log_append(tag,
                f"REDCap target : [{env_cfg['tag']}] {env_cfg['label']}\n\n")
        else:
            self._log_append("hdr", "REDCap upload : disabled\n\n")

        threading.Thread(target=self._worker, daemon=True).start()

    def _worker(self):
        old_out, old_err = sys.stdout, sys.stderr
        sys.stdout = _Tee(lambda s: self._log_append("", s))
        sys.stderr = _Tee(lambda s: self._log_append("err", s))
        try:
            self._run_pipeline(self._use_redcap.get())
            self._log_append("ok", "\n✔  Pipeline completed successfully.\n")
        except Exception:
            self._log_append("err", f"\n✘  Error:\n{traceback.format_exc()}\n")
        finally:
            sys.stdout, sys.stderr = old_out, old_err
            self.after(0, self._on_done)

    def _on_done(self):
        self._running = False
        self._run_btn.config(state="normal", text="▶   Run Pipeline")

    # Log helpers (thread-safe via after()) -----------------------------------

    def _log_clear(self):
        def _do():
            self._log.config(state="normal")
            self._log.delete("1.0", "end")
            self._log.config(state="disabled")
        self.after(0, _do)

    def _log_append(self, tag: str, text: str):
        def _do():
            self._log.config(state="normal")
            if tag:
                self._log.insert("end", text, tag)
            else:
                self._log.insert("end", text)
            self._log.see("end")
            self._log.config(state="disabled")
        self.after(0, _do)

    # Shared REDCap patch helper -----------------------------------------------

    def _patch_redcap(self, mod, use_redcap: bool):
        """
        Apply the correct REDCap token (or no-op the upload function) on mod.
        Call this in every subclass _run_pipeline before invoking the pipeline.
        """
        if use_redcap:
            mod.REDCAP_API_TOKEN = _active_token()
        else:
            mod.import_to_redcap = lambda records: print(
                f"  [REDCap upload skipped — {len(records)} record(s) not sent]"
            )


# ── Hamberger tab ─────────────────────────────────────────────────────────────

class HambergerTab(_PipelineTab):

    TITLE = "Hamberger Naming Task (HNT)"
    DESC  = ("Drop (or browse to) the folder that contains the participant subfolders "
             "of raw HNT .txt files — typically Hamberger_raw_data.  "
             "Scored result files and a combined Excel summary are written into "
             "the same folder.  Norms and demographics are loaded automatically "
             "from their standard locations.")

    def _build_inputs(self, body):
        self._folder = _DropEntry(
            body,
            label="Raw Data Folder  (contains participant subfolders with _HNT_ .txt files)",
        )
        self._folder.pack(fill="x", pady=4)

    def _validate(self) -> bool:
        p = self._folder.get()
        if not p:
            messagebox.showwarning("No folder", "Please select the raw data folder.")
            return False
        if not os.path.isdir(p):
            messagebox.showerror("Not found", f"Folder not found:\n{p}")
            return False
        return True

    def _run_pipeline(self, use_redcap: bool):
        mod = _load_module("hamb")
        mod.LONG_DIR = self._folder.get()
        mod.OUT_DIR  = self._folder.get()
        self._patch_redcap(mod, use_redcap)
        mod.main()


# ── SPR tab ───────────────────────────────────────────────────────────────────

class SPRTab(_PipelineTab):

    TITLE = "Self-Paced Reading (SPR)"
    DESC  = ("Drop (or browse to) the folder that contains raw SPR .txt files.  "
             "Cleaned files are saved to a cleaned/ subfolder; result files and a "
             "merged Excel summary go to a results/ subfolder — both created "
             "automatically inside the folder you select.")

    def _build_inputs(self, body):
        self._folder = _DropEntry(
            body,
            label="Raw Data Folder  (contains raw .txt subject files)",
        )
        self._folder.pack(fill="x", pady=4)

        hl_frame = tk.Frame(body, bg=BG)
        hl_frame.pack(anchor="w", pady=(6, 2))
        tk.Label(hl_frame, text="Header lines to skip:", font=FONT, bg=BG,
                 fg="#333").pack(side="left")
        self._header = tk.IntVar(value=4)
        for val, lbl in [(4, "4 — original data"), (8, "8 — Year 5 data")]:
            tk.Radiobutton(
                hl_frame, text=lbl, variable=self._header, value=val,
                font=FONT, bg=BG, activebackground=BG,
            ).pack(side="left", padx=10)

    def _validate(self) -> bool:
        p = self._folder.get()
        if not p:
            messagebox.showwarning("No folder", "Please select the raw data folder.")
            return False
        if not os.path.isdir(p):
            messagebox.showerror("Not found", f"Folder not found:\n{p}")
            return False
        return True

    def _run_pipeline(self, use_redcap: bool):
        mod = _load_module("spr")
        self._patch_redcap(mod, use_redcap)
        mod.run_pipeline(
            data_folder=self._folder.get(),
            header_lines=self._header.get(),
        )


# ── PsyToolKit tab ────────────────────────────────────────────────────────────

class PsyTab(_PipelineTab):

    TITLE = "PsyToolKit Executive Function"
    DESC  = ("Drop (or browse to) the master CSV file and the experiment_data folder.  "
             "The master CSV lists participant IDs and their task filenames.  "
             "Individual task data files (Stroop, Flanker, Go/No-Go, Pattern "
             "Comparison) must be in the experiment_data folder.")

    def _build_inputs(self, body):
        self._csv = _DropEntry(
            body,
            label="Master CSV File  (master_*.csv)",
            pick_file=True,
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")],
        )
        self._csv.pack(fill="x", pady=4)

        self._data_folder = _DropEntry(
            body,
            label="Experiment Data Folder  (contains individual task .txt files)",
        )
        self._data_folder.pack(fill="x", pady=4)

        self._out_folder = _DropEntry(
            body,
            label="Output Folder  (results.csv and per-participant .txt files)",
        )
        self._out_folder.var.set(
            os.path.join(_BASE, "ABC_Psytoolkit_March", "output")
        )
        self._out_folder.pack(fill="x", pady=4)

    def _validate(self) -> bool:
        csv_p  = self._csv.get()
        data_p = self._data_folder.get()
        out_p  = self._out_folder.get()

        if not csv_p:
            messagebox.showwarning("No CSV", "Please select the master CSV file.")
            return False
        if not os.path.isfile(csv_p):
            messagebox.showerror("Not found", f"CSV file not found:\n{csv_p}")
            return False
        if not data_p:
            messagebox.showwarning("No data folder",
                                   "Please select the experiment_data folder.")
            return False
        if not os.path.isdir(data_p):
            messagebox.showerror("Not found", f"Data folder not found:\n{data_p}")
            return False
        if not out_p:
            messagebox.showwarning("No output folder",
                                   "Please select an output folder.")
            return False
        return True

    def _run_pipeline(self, use_redcap: bool):
        mod = _load_module("psy")
        mod.fileLoc    = self._data_folder.get()
        mod.outfileLoc = self._out_folder.get()
        mod.fileName   = self._csv.get()
        self._patch_redcap(mod, use_redcap)
        mod.main(self._csv.get())


# ── REDCap Compare tab ───────────────────────────────────────────────────────

def _fetch_records(token: str) -> list[dict]:
    """Export all records from a REDCap project as a list of flat dicts."""
    import requests
    resp = requests.post(
        REDCAP_API_URL,
        data={
            "token":         token,
            "content":       "record",
            "format":        "json",
            "type":          "flat",
            "returnFormat":  "json",
        },
        timeout=60,
    )
    resp.raise_for_status()
    data = resp.json()
    if isinstance(data, dict) and "error" in data:
        raise RuntimeError(f"REDCap API error: {data['error']}")
    return data


def _build_diff(prod: list[dict], test: list[dict],
                id_field: str, skip_empty: bool) -> tuple[list[tuple], dict]:
    """
    Compare two lists of REDCap records field by field.

    Returns
    -------
    rows  : list of (participant, field, prod_value, test_value, status)
    stats : summary dict
    """
    def keyed(records):
        out = {}
        for r in records:
            k = str(r.get(id_field, "")).strip().upper()
            if k:
                out[k] = r
        return out

    prod_d = keyed(prod)
    test_d = keyed(test)

    only_prod = set(prod_d) - set(test_d)
    only_test = set(test_d) - set(prod_d)
    common    = set(prod_d) & set(test_d)

    rows = []
    n_mismatch = 0

    # Participants only in production
    for pid in sorted(only_prod):
        rows.append((pid, "(record)", "— exists —", "MISSING", "ONLY IN PROD"))
        n_mismatch += 1

    # Participants only in test
    for pid in sorted(only_test):
        rows.append((pid, "(record)", "MISSING", "— exists —", "ONLY IN TEST"))
        n_mismatch += 1

    # Field-by-field comparison for common participants
    for pid in sorted(common):
        pr = prod_d[pid]
        tr = test_d[pid]
        all_fields = sorted(set(pr) | set(tr))
        for field in all_fields:
            if field == id_field:
                continue
            pv = str(pr.get(field, "")).strip()
            tv = str(tr.get(field, "")).strip()
            if skip_empty and pv == "" and tv == "":
                continue
            status = "MATCH" if pv == tv else "MISMATCH"
            if status == "MISMATCH":
                n_mismatch += 1
            rows.append((pid, field, pv, tv, status))

    stats = {
        "prod_total":  len(prod_d),
        "test_total":  len(test_d),
        "common":      len(common),
        "only_prod":   len(only_prod),
        "only_test":   len(only_test),
        "n_mismatch":  n_mismatch,
        "n_rows":      len(rows),
    }
    return rows, stats


class CompareTab(tk.Frame):
    """
    Fetch all records from both REDCap environments and diff them
    field by field so pipeline output can be validated against
    production data.
    """

    def __init__(self, parent, **kw):
        super().__init__(parent, bg=BG, **kw)
        self._running  = False
        self._all_rows = []   # full unfiltered diff
        self._build()

    # ── UI ───────────────────────────────────────────────────────────────────

    def _build(self):
        pad = dict(padx=16, pady=4)

        tk.Label(self, text="REDCap Compare", font=("Segoe UI", 13, "bold"),
                 bg=BG, fg="#1a1a1a").pack(anchor="w", padx=16, pady=(14, 0))
        tk.Label(
            self,
            text=("Fetches all records from both REDCap projects and compares them "
                  "field by field.  Production is the ground truth; Test shows what "
                  "your pipelines uploaded.  Mismatches reveal scoring or mapping bugs."),
            font=("Segoe UI", 9), bg=BG, fg="#666", wraplength=680, justify="left",
        ).pack(anchor="w", padx=16, pady=(2, 6))

        ttk.Separator(self, orient="horizontal").pack(fill="x", padx=16, pady=4)

        # ── Options row ──────────────────────────────────────────────────────
        opt = tk.Frame(self, bg=BG)
        opt.pack(fill="x", **pad)

        tk.Label(opt, text="Join field:", font=FONT, bg=BG, fg="#333").pack(side="left")
        self._id_field = tk.StringVar(value="subject_id")
        id_entry = tk.Entry(opt, textvariable=self._id_field, font=MONO,
                            bg=ENTRY, relief="flat", width=18)
        id_entry.pack(side="left", padx=(4, 16), ipady=3)

        self._skip_empty = tk.BooleanVar(value=True)
        tk.Checkbutton(opt, text="Skip fields where both values are empty",
                       variable=self._skip_empty, font=FONT,
                       bg=BG, activebackground=BG, fg="#333",
                       selectcolor="#ddeeff").pack(side="left")

        # ── Action row ───────────────────────────────────────────────────────
        act = tk.Frame(self, bg=BG)
        act.pack(anchor="w", **pad)

        self._fetch_btn = tk.Button(
            act, text="⟳   Fetch & Compare",
            font=("Segoe UI", 11, "bold"),
            bg="#6a1fb8", fg="white", relief="flat",
            padx=14, pady=7, cursor="hand2",
            command=self._on_fetch,
        )
        self._fetch_btn.pack(side="left")

        self._mismatch_only = tk.BooleanVar(value=True)
        tk.Checkbutton(act, text="  Show mismatches only",
                       variable=self._mismatch_only, font=FONT,
                       bg=BG, activebackground=BG, fg="#333",
                       selectcolor="#ddeeff",
                       command=self._apply_filter).pack(side="left", padx=12)

        tk.Label(act, text="Filter participant:", font=FONT,
                 bg=BG, fg="#333").pack(side="left", padx=(12, 4))
        self._filter_var = tk.StringVar()
        self._filter_var.trace_add("write", lambda *_: self._apply_filter())
        tk.Entry(act, textvariable=self._filter_var, font=MONO,
                 bg=ENTRY, relief="flat", width=12,
                 ).pack(side="left", ipady=3)

        self._export_btn = tk.Button(
            act, text="Export to Excel…",
            font=FONT, relief="flat", bg="#cccccc",
            cursor="hand2", command=self._export,
            state="disabled",
        )
        self._export_btn.pack(side="left", padx=16)

        # ── Summary label ─────────────────────────────────────────────────────
        self._summary = tk.Label(
            self, text="", font=("Segoe UI", 9, "bold"),
            bg=BG, fg="#333", anchor="w",
        )
        self._summary.pack(fill="x", padx=16, pady=(4, 0))

        # ── Treeview ──────────────────────────────────────────────────────────
        tree_frame = tk.Frame(self, bg=BG)
        tree_frame.pack(fill="both", expand=True, padx=16, pady=(4, 14))

        cols = ("participant", "field", "production", "test", "status")
        self._tree = ttk.Treeview(
            tree_frame, columns=cols, show="headings",
            selectmode="browse",
        )
        col_cfg = [
            ("participant", "Participant",  110, "w"),
            ("field",       "Field",        230, "w"),
            ("production",  "Production",   140, "w"),
            ("test",        "Test",         140, "w"),
            ("status",      "Status",        90, "center"),
        ]
        for cid, hdr_text, width, anchor in col_cfg:
            self._tree.heading(cid, text=hdr_text,
                               command=lambda c=cid: self._sort(c))
            self._tree.column(cid, width=width, anchor=anchor, stretch=True)

        # Row colour tags
        self._tree.tag_configure("MISMATCH",    background="#fde8e8", foreground="#7b0000")
        self._tree.tag_configure("MATCH",        background="#ffffff", foreground="#222")
        self._tree.tag_configure("ONLY IN PROD", background="#fff8dc", foreground="#7a5000")
        self._tree.tag_configure("ONLY IN TEST", background="#e8f0fe", foreground="#003399")

        vsb = ttk.Scrollbar(tree_frame, orient="vertical",   command=self._tree.yview)
        hsb = ttk.Scrollbar(tree_frame, orient="horizontal", command=self._tree.xview)
        self._tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self._tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        tree_frame.rowconfigure(0, weight=1)
        tree_frame.columnconfigure(0, weight=1)

        self._sort_col = None
        self._sort_rev = False

    # ── Actions ───────────────────────────────────────────────────────────────

    def _on_fetch(self):
        if self._running:
            return
        self._running = True
        self._fetch_btn.config(state="disabled", text="⟳   Fetching…")
        self._summary.config(text="Fetching records from both REDCap environments…")
        self._all_rows = []
        self._clear_tree()
        threading.Thread(target=self._worker, daemon=True).start()

    def _worker(self):
        try:
            prod_token = REDCAP_ENVS["production"]["token"]
            test_token = REDCAP_ENVS["test"]["token"]
            id_field   = self._id_field.get().strip() or "subject_id"
            skip_empty = self._skip_empty.get()

            self.after(0, lambda: self._summary.config(
                text="Fetching production records…"))
            prod = _fetch_records(prod_token)

            self.after(0, lambda: self._summary.config(
                text=f"Got {len(prod)} production records — fetching test records…"))
            test = _fetch_records(test_token)

            self.after(0, lambda: self._summary.config(
                text=f"Got {len(prod)} production + {len(test)} test records — comparing…"))

            rows, stats = _build_diff(prod, test, id_field, skip_empty)
            self._all_rows = rows

            self.after(0, lambda: self._finish(stats))

        except Exception:
            msg = traceback.format_exc()
            self.after(0, lambda: self._summary.config(
                text=f"Error: {msg.splitlines()[-1]}",
                fg=ERR))
            self.after(0, self._on_done)

    def _finish(self, stats: dict):
        n_mm = stats["n_mismatch"]
        mm_colour = ERR if n_mm else SUCCESS
        self._summary.config(
            text=(
                f"Production: {stats['prod_total']} records   |   "
                f"Test: {stats['test_total']} records   |   "
                f"Common: {stats['common']}   |   "
                f"Only in prod: {stats['only_prod']}   |   "
                f"Only in test: {stats['only_test']}   |   "
                f"Mismatches: {n_mm}"
            ),
            fg=mm_colour,
        )
        self._apply_filter()
        self._export_btn.config(state="normal")
        self._on_done()

    def _on_done(self):
        self._running = False
        self._fetch_btn.config(state="normal", text="⟳   Fetch & Compare")

    # ── Filtering / display ────────────────────────────────────────────────────

    def _apply_filter(self):
        self._clear_tree()
        mismatch_only = self._mismatch_only.get()
        pid_filter    = self._filter_var.get().strip().upper()

        shown = 0
        for row in self._all_rows:
            pid, *_, status = row
            if mismatch_only and status == "MATCH":
                continue
            if pid_filter and pid_filter not in pid.upper():
                continue
            self._tree.insert("", "end", values=row, tags=(status,))
            shown += 1

        if self._all_rows:
            cur = self._summary.cget("text").split("  |  Showing:")[0]
            self._summary.config(text=f"{cur}   |   Showing: {shown} rows")

    def _clear_tree(self):
        for item in self._tree.get_children():
            self._tree.delete(item)

    def _sort(self, col: str):
        items = [(self._tree.set(iid, col), iid)
                 for iid in self._tree.get_children("")]
        rev = (self._sort_col == col) and (not self._sort_rev)
        items.sort(reverse=rev)
        for idx, (_, iid) in enumerate(items):
            self._tree.move(iid, "", idx)
        self._sort_col = col
        self._sort_rev = rev

    # ── Export ────────────────────────────────────────────────────────────────

    def _export(self):
        if not self._all_rows:
            return
        path = filedialog.asksaveasfilename(
            title="Save comparison",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx"), ("CSV", "*.csv")],
        )
        if not path:
            return
        try:
            if path.endswith(".csv"):
                import csv
                with open(path, "w", newline="", encoding="utf-8") as f:
                    w = csv.writer(f)
                    w.writerow(["Participant", "Field", "Production",
                                "Test", "Status"])
                    w.writerows(self._all_rows)
            else:
                import openpyxl
                from openpyxl.styles import PatternFill
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.title = "REDCap Comparison"
                ws.append(["Participant", "Field", "Production",
                            "Test", "Status"])
                fills = {
                    "MISMATCH":    PatternFill("solid", fgColor="FFCCCC"),
                    "ONLY IN PROD": PatternFill("solid", fgColor="FFF8DC"),
                    "ONLY IN TEST": PatternFill("solid", fgColor="CCE0FF"),
                    "MATCH":        None,
                }
                for row in self._all_rows:
                    ws.append(list(row))
                    fill = fills.get(row[4])
                    if fill:
                        for cell in ws[ws.max_row]:
                            cell.fill = fill
                wb.save(path)
            messagebox.showinfo("Exported", f"Saved to:\n{path}")
        except Exception as e:
            messagebox.showerror("Export error", str(e))


# ── Help tab ──────────────────────────────────────────────────────────────────

class HelpTab(tk.Frame):

    def __init__(self, parent, **kw):
        super().__init__(parent, bg=BG, **kw)
        self._build()

    def _build(self):
        tk.Label(self, text="Help & Documentation",
                 font=("Segoe UI", 13, "bold"), bg=BG, fg="#1a1a1a",
                 ).pack(anchor="w", padx=16, pady=(14, 0))
        tk.Label(self,
                 text="Everything you need to set up and run the pipelines.",
                 font=("Segoe UI", 9), bg=BG, fg="#666",
                 ).pack(anchor="w", padx=16, pady=(2, 8))

        ttk.Separator(self, orient="horizontal").pack(fill="x", padx=16, pady=4)

        txt = scrolledtext.ScrolledText(
            self, font=("Segoe UI", 10), bg="#ffffff", fg="#1a1a1a",
            relief="flat", wrap="word", padx=18, pady=12,
        )
        txt.pack(fill="both", expand=True, padx=16, pady=(4, 14))

        txt.tag_config("h1",     font=("Segoe UI", 13, "bold"), foreground=ACCENT,
                       spacing1=16, spacing3=4)
        txt.tag_config("h2",     font=("Segoe UI", 11, "bold"), foreground="#1a1a1a",
                       spacing1=10, spacing3=2)
        txt.tag_config("body",   font=("Segoe UI", 10),         foreground="#333333",
                       spacing1=2,  spacing3=2)
        txt.tag_config("bullet", font=("Segoe UI", 10),         foreground="#333333",
                       lmargin1=20, lmargin2=36, spacing1=2)
        txt.tag_config("code",   font=("Consolas", 9),          foreground="#0a3060",
                       background="#e8f0ff")
        txt.tag_config("warn",   font=("Segoe UI", 10, "bold"), foreground="#b85c00")

        def h1(t):     txt.insert("end", t + "\n",       "h1")
        def h2(t):     txt.insert("end", t + "\n",       "h2")
        def body(t):   txt.insert("end", t + "\n",       "body")
        def bullet(t): txt.insert("end", "  •  " + t + "\n", "bullet")
        def code(t):   txt.insert("end", "    " + t + "\n",  "code")
        def warn(t):   txt.insert("end", t + "\n",       "warn")
        def blank():   txt.insert("end", "\n")

        # ── Overview ─────────────────────────────────────────────────────────
        h1("Overview")
        body(
            "Pipeline Runner is a desktop GUI for running three behavioural data processing "
            "pipelines. Each pipeline reads raw task output files, scores them, and optionally "
            "uploads results directly to a REDCap database. All three pipelines are loaded "
            "from companion scripts at runtime — the GUI handles file selection, environment "
            "switching, and REDCap integration so the scripts themselves don't need to be "
            "touched for normal use."
        )
        blank()

        # ── First-time setup ─────────────────────────────────────────────────
        h1("First-Time Setup")

        h2("1. Install Python dependencies")
        body("Open a terminal and run:")
        code("pip install openpyxl requests")
        body("Optional — enables drag-and-drop file support (see Drag-and-Drop section below):")
        code("pip install tkinterdnd2")
        blank()

        h2("2. Create redcap_config.txt")
        body(
            "The app loads your REDCap API tokens from a local config file — they are never "
            "stored in the source code. Copy redcap_config.txt.example (in the same folder as "
            "pipeline_gui.py) to redcap_config.txt, then fill in your credentials:"
        )
        code("redcap_api_url=https://redcap.yourinstitution.edu/api/")
        code("test_token=YOUR_TEST_PROJECT_TOKEN")
        code("production_token=YOUR_PRODUCTION_PROJECT_TOKEN")
        warn("⚠  Never share or commit redcap_config.txt — it contains your API tokens.")
        blank()

        h2("3. Run the app")
        body("From a terminal in the same folder as pipeline_gui.py:")
        code("python pipeline_gui.py")
        body("Or from anywhere using the full path:")
        code('python "C:\\path\\to\\ABC\\pipeline_gui.py"')
        blank()

        # ── REDCap bar ───────────────────────────────────────────────────────
        h1("REDCap Environment Bar")
        body(
            "The coloured bar directly below the header controls which REDCap project "
            "receives uploaded data. Always confirm the correct environment is selected "
            "before running a pipeline with upload enabled."
        )
        bullet(
            "GREEN  [TEST] — the test/copy project.  Safe for checking pipeline output "
            "without affecting real data.  This is the default on every launch."
        )
        bullet(
            "AMBER  [LIVE] — the production project.  All uploads are permanent.  "
            "A confirmation dialog appears before any data is sent."
        )
        warn("⚠  Always start in TEST and only switch to LIVE when you are confident the output is correct.")
        blank()

        # ── Pipeline tabs ────────────────────────────────────────────────────
        h1("Pipeline Tabs")
        blank()

        h2("Hamberger Naming Task (HNT)")
        body(
            "Scores raw naming task .txt files collected per participant and produces a "
            "combined Excel summary across all participants."
        )
        bullet(
            "Raw Data Folder — select the folder that contains individual participant "
            "subfolders (e.g. ABC0001/, ABC0002/, …), each holding their _HNT_ .txt file."
        )
        bullet(
            "Norms and demographics are found automatically from their standard locations "
            "relative to that folder — no extra selection needed."
        )
        bullet(
            "Output (individual scored files + combined Excel workbook) is written "
            "into the same folder you selected."
        )
        blank()

        h2("Self-Paced Reading (SPR)")
        body(
            "Cleans raw reading-time .txt files and computes per-participant results "
            "and a merged summary across participants."
        )
        bullet(
            "Raw Data Folder — the folder containing the participant .txt files "
            "(not subfolders — the files themselves sit directly in this folder)."
        )
        bullet(
            "Header lines to skip — choose 4 for original data, 8 for Year 5 data. "
            "The format of the raw files changed between collection waves; picking the "
            "wrong value will produce empty or garbled output."
        )
        bullet(
            "Cleaned files are saved to a cleaned/ subfolder; results go to a results/ "
            "subfolder — both are created automatically inside the folder you selected."
        )
        blank()

        h2("PsyToolKit Executive Function")
        body(
            "Parses four executive function tasks — Stroop, Flanker, Go/No-Go, and "
            "Pattern Comparison — from PsyToolKit output files."
        )
        bullet(
            "Master CSV — the master_*.csv file that lists participant IDs alongside "
            "the filenames of their individual task data files."
        )
        bullet(
            "Experiment Data Folder — the folder containing all individual task .txt files "
            "referenced in the master CSV."
        )
        bullet(
            "Output Folder — where results.csv and per-participant summary files are written. "
            "Defaults to the standard output location; change it if you want results elsewhere."
        )
        blank()

        # ── Upload toggle ────────────────────────────────────────────────────
        h1("REDCap Upload Toggle")
        body(
            "Each pipeline tab has a checkbox labelled 'Upload results to REDCap'. "
            "When checked, scored output is sent to whichever environment is active in the "
            "bar at the top. When unchecked the pipeline runs identically but no data is sent — "
            "useful for inspecting output files before committing to a live upload."
        )
        blank()

        # ── Compare tab ──────────────────────────────────────────────────────
        h1("REDCap Compare Tab")
        body(
            "Fetches every record from both REDCap environments and diffs them field by field. "
            "Use this to verify that a pipeline upload landed correctly, or to find discrepancies "
            "between test and production data."
        )
        bullet("Join field — the REDCap field name used to match records across projects (default: subject_id).")
        bullet("Skip fields where both are empty — hides fields that are blank in both projects.")
        bullet("Show mismatches only — hides identical rows so the table focuses on differences.")
        bullet("Filter participant — type a participant ID to restrict the table to that person.")
        bullet("Export — saves the full diff (not just the filtered view) to Excel or CSV.")
        body("Row colours:  RED = mismatch   |   YELLOW = only in production   |   BLUE = only in test   |   WHITE = match.")
        blank()

        # ── Drag and drop ────────────────────────────────────────────────────
        h1("Drag-and-Drop")
        body(
            "If tkinterdnd2 is installed, you can drag a file or folder from Windows Explorer "
            "and drop it directly onto any path entry field instead of using Browse. "
            "If the package is not installed, a small reminder appears in the top-right corner "
            "of the header bar."
        )
        blank()

        # ── Output log ───────────────────────────────────────────────────────
        h1("Output Log")
        body(
            "Each pipeline tab has a dark log panel that streams all output printed by the "
            "pipeline as it runs. The pipeline executes in a background thread so the window "
            "stays responsive. Colour coding:"
        )
        bullet("Teal — section headers and pipeline start messages")
        bullet("Green — success confirmations")
        bullet("Red — errors and full tracebacks")
        bullet("Orange — warnings (e.g. LIVE environment reminder)")
        body("The log is cleared each time you press Run Pipeline.")
        blank()

        # ── Troubleshooting ──────────────────────────────────────────────────
        h1("Troubleshooting")

        h2("'Config file not found' error on launch")
        body(
            "redcap_config.txt is missing from the same folder as pipeline_gui.py. "
            "Copy redcap_config.txt.example to redcap_config.txt and fill in your REDCap tokens."
        )
        blank()

        h2("Pipeline errors immediately after clicking Run")
        body(
            "The GUI loads pipeline scripts at runtime using their expected file paths. "
            "Confirm that the pipeline subfolders (ABCHamberger/, ABCself_paced_reading/, "
            "ABC_Psytoolkit_March/) exist next to pipeline_gui.py and contain the expected "
            "script files. Check the log panel — the full traceback is shown there."
        )
        blank()

        h2("REDCap upload fails or returns an error")
        body(
            "Verify that the token in redcap_config.txt corresponds to the project you are "
            "targeting — test and production tokens are not interchangeable. "
            "Also confirm your institution's REDCap API URL is correct and that your token "
            "has API Import/Export rights enabled in REDCap."
        )
        blank()

        h2("Wrong header lines in SPR — output is empty or garbled")
        body(
            "Switch the 'Header lines to skip' selector to the other option (4 or 8) "
            "and run again. The raw file format changed between collection waves; "
            "choosing the wrong value causes the parser to misread every row."
        )

        txt.config(state="disabled")


# ── Application window ────────────────────────────────────────────────────────

def main():
    global _redcap_env

    if _DND:
        root = TkinterDnD.Tk()
    else:
        root = tk.Tk()

    root.title("Pipeline Runner")
    root.geometry("760x760")
    root.minsize(680, 600)
    root.configure(bg=BG)

    # Shared REDCap environment variable (defaults to test/safe)
    _redcap_env = tk.StringVar(value="test")

    # ── Header bar ────────────────────────────────────────────────────────────
    hdr = tk.Frame(root, bg=ACCENT)
    hdr.pack(fill="x")
    tk.Label(
        hdr, text="Pipeline Runner",
        font=("Segoe UI", 14, "bold"), bg=ACCENT, fg="white",
    ).pack(side="left", padx=18, pady=10)

    if not _DND:
        tk.Label(
            hdr, text="pip install tkinterdnd2  to enable drag-and-drop",
            font=("Segoe UI", 8), bg=ACCENT, fg="#aaccff",
        ).pack(side="right", padx=14)

    # ── REDCap environment switcher ───────────────────────────────────────────
    _RedcapBar(root, _redcap_env).pack(fill="x")

    # ── Notebook ──────────────────────────────────────────────────────────────
    style = ttk.Style()
    style.theme_use("clam")
    style.configure("TNotebook",     background=BG, borderwidth=0)
    style.configure("TNotebook.Tab", font=("Segoe UI", 10, "bold"),
                    padding=[14, 6])
    style.map("TNotebook.Tab",
              background=[("selected", ACCENT)],
              foreground=[("selected", "white")])

    nb = ttk.Notebook(root)
    nb.pack(fill="both", expand=True)

    nb.add(HambergerTab(nb), text="  Hamberger  ")
    nb.add(SPRTab(nb),       text="  SPR  ")
    nb.add(PsyTab(nb),       text="  PsyToolKit  ")
    nb.add(HelpTab(nb),      text="  Help  ")

    root.mainloop()


if __name__ == "__main__":
    main()
