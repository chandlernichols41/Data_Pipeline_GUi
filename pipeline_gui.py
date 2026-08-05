#!/usr/bin/env python3
"""
Pipeline GUI
============
Unified launcher for three behavioural data pipelines:
  1. Hamberger Naming Task (HNT)
  2. Self-Paced Reading (SPR)
  3. PsyToolKit Executive Function tasks

Each pipeline has a REDCap API upload toggle, and a global REDCap Target bar
switches between Test, Production, and Local Only (no REDCap upload anywhere).
The PsyToolKit tab also includes a Master CSV builder step.

Requires: tkinter (built-in), openpyxl, requests
Optional: pip install tkinterdnd2   (enables drag-and-drop)
"""

import contextlib
import importlib.util
import io
import os
import sys
import threading
import traceback
import tkinter as tk
from datetime import date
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
    "psy_master": os.path.join(_BASE, "ABC_Psytoolkit_March", "Psytoolkit_code",
                         "master_csvlist_compiler.py"),
}

# ── REDCap credentials (loaded from redcap_config.txt) ───────────────────────
_RC_CONFIG_PATH = Path(__file__).resolve().parent / "redcap_config.txt"
_RC_KEYS = ("redcap_api_url", "test_token", "production_token")


def _load_rc_config() -> dict:
    """
    Load REDCap credentials from redcap_config.txt.  Missing file or missing
    keys no longer crash the app — they default to "" and the REDCap Settings
    dialog (opened automatically on first run) lets the user fill them in.
    """
    cfg = {k: "" for k in _RC_KEYS}
    if _RC_CONFIG_PATH.exists():
        for line in _RC_CONFIG_PATH.read_text(encoding="utf-8").splitlines():
            line = line.strip()
            if "=" in line and not line.startswith("#"):
                k, v = line.split("=", 1)
                k = k.strip()
                if k in cfg:
                    cfg[k] = v.strip()
    return cfg


def _save_rc_config(url: str, test_token: str, production_token: str) -> None:
    """Write redcap_config.txt and update the running app's REDCap state in place."""
    global REDCAP_API_URL
    _RC_CONFIG_PATH.write_text(
        "# REDCap API configuration — local only, never commit this file\n"
        f"redcap_api_url={url}\n"
        f"test_token={test_token}\n"
        f"production_token={production_token}\n",
        encoding="utf-8",
    )
    REDCAP_API_URL = url
    REDCAP_ENVS["test"]["token"] = test_token
    REDCAP_ENVS["production"]["token"] = production_token


_rc = _load_rc_config()
_RC_CONFIGURED = all(_rc[k] for k in _RC_KEYS)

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

# A third, non-REDCap option shown in the same bar: no upload happens at all,
# regardless of any tab's "Upload results to REDCap" checkbox.
LOCAL_ONLY_KEY = "local"
LOCAL_ONLY_CFG = {
    "label":   "Local Only",
    "bar_bg":  "#555555",   # neutral grey → REDCap fully inert
    "bar_fg":  "#ffffff",
    "tag":     "LOCAL",
}

# Combined view used only for rendering the bar; REDCAP_ENVS alone still
# governs which entries have a real API token.
_ENV_DISPLAY = {**REDCAP_ENVS, LOCAL_ONLY_KEY: LOCAL_ONLY_CFG}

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
    the test project, the production project, or a Local Only mode that
    disables REDCap upload everywhere in the app.  Background colour changes
    to clearly signal which target is active.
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
        for key, cfg in _ENV_DISPLAY.items():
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

        # Right-side note label (context-sensitive per target)
        self._warn = tk.Label(
            self,
            text="",
            font=("Segoe UI", 9, "bold"),
            padx=14,
        )
        self._warn.pack(side="right")

    def _refresh(self):
        env = self._var.get()
        cfg = _ENV_DISPLAY[env]
        bg  = cfg["bar_bg"]
        fg  = cfg["bar_fg"]

        note = {
            "production": "⚠  LIVE DATABASE — changes are permanent",
            LOCAL_ONLY_KEY: "REDCap upload is disabled on every tab in this mode",
        }.get(env, "")

        self.configure(bg=bg)
        self._left.configure(bg=bg, fg=fg)
        self._warn.configure(bg=bg, fg=fg, text=note)

        for key in _ENV_DISPLAY:
            rb = getattr(self, f"_rb_{key}", None)
            if rb:
                rb.configure(
                    bg=bg, fg=fg,
                    activebackground=bg, activeforeground=fg,
                    selectcolor=bg,
                )


# ── REDCap Settings dialog ──────────────────────────────────────────────────

class RedcapSettingsDialog(tk.Toplevel):
    """
    Lets the user view/edit REDCap credentials from inside the app instead of
    hand-editing redcap_config.txt.  Saving writes that file and updates the
    running app's REDCap state immediately (no restart needed).
    """

    def __init__(self, parent):
        super().__init__(parent)
        self.title("REDCap Settings")
        self.configure(bg="#ffffff")
        self.resizable(False, False)
        self.transient(parent)

        pad = dict(padx=18, pady=(4, 0))

        tk.Label(self, text="REDCap Settings", font=("Segoe UI", 12, "bold"),
                 bg="#ffffff", fg="#1a1a1a").pack(anchor="w", padx=18, pady=(16, 2))
        tk.Label(
            self,
            text="Saved locally to redcap_config.txt, next to pipeline_gui.py. "
                 "Never share or commit that file.",
            font=("Segoe UI", 9), bg="#ffffff", fg="#666",
            wraplength=360, justify="left",
        ).pack(anchor="w", padx=18, pady=(0, 10))

        self._url_var  = tk.StringVar(value=REDCAP_API_URL)
        self._test_var = tk.StringVar(value=REDCAP_ENVS["test"]["token"])
        self._prod_var = tk.StringVar(value=REDCAP_ENVS["production"]["token"])

        self._field(pad, "REDCap API URL", self._url_var)
        self._field(pad, "Test Project Token", self._test_var, mask=True)
        self._field(pad, "Production Project Token", self._prod_var, mask=True)

        btn_row = tk.Frame(self, bg="#ffffff")
        btn_row.pack(fill="x", padx=18, pady=16)
        tk.Button(
            btn_row, text="Save", font=("Segoe UI", 10, "bold"),
            bg=ACCENT, fg="white", relief="flat", padx=14, pady=6,
            cursor="hand2", command=self._on_save,
        ).pack(side="right")
        tk.Button(
            btn_row, text="Cancel", font=FONT, relief="flat", bg="#cccccc",
            cursor="hand2", padx=14, pady=6, command=self.destroy,
        ).pack(side="right", padx=(0, 8))

        self.bind("<Escape>", lambda e: self.destroy())
        self.grab_set()

    def _field(self, pad, label, var, mask=False):
        tk.Label(self, text=label, font=BOLD, bg="#ffffff", fg="#333").pack(anchor="w", **pad)
        tk.Entry(
            self, textvariable=var, font=MONO, bg=ENTRY, relief="flat",
            width=44, show="*" if mask else "",
        ).pack(anchor="w", padx=18, pady=(2, 0), ipady=4)

    def _on_save(self):
        url  = self._url_var.get().strip()
        test = self._test_var.get().strip()
        prod = self._prod_var.get().strip()
        if not url or not test or not prod:
            messagebox.showwarning(
                "Incomplete", "All three fields are required to use REDCap upload.")
            return
        _save_rc_config(url, test, prod)
        messagebox.showinfo("Saved", "REDCap settings saved.")
        self.destroy()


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


# ── Inline contextual help ("?" buttons) ───────────────────────────────────────

def _show_help(widget: tk.Widget, title: str, text: str):
    """Pop up a small window with contextual help, anchored near the cursor."""
    win = tk.Toplevel(widget)
    win.title(title)
    win.configure(bg="#ffffff")
    win.resizable(False, False)
    win.transient(widget.winfo_toplevel())

    tk.Label(
        win, text=title, font=("Segoe UI", 11, "bold"), bg="#ffffff",
        fg="#1a1a1a", anchor="w", justify="left",
    ).pack(anchor="w", padx=16, pady=(14, 4))

    tk.Label(
        win, text=text, font=("Segoe UI", 10), bg="#ffffff", fg="#333",
        wraplength=380, justify="left", anchor="w",
    ).pack(anchor="w", padx=16, pady=(0, 14))

    tk.Button(
        win, text="Close", font=FONT, relief="flat", bg="#cccccc",
        cursor="hand2", command=win.destroy,
    ).pack(pady=(0, 14))

    win.update_idletasks()
    x = widget.winfo_pointerx() + 12
    y = widget.winfo_pointery() + 12
    win.geometry(f"+{x}+{y}")
    win.lift()
    win.focus_set()
    win.bind("<Escape>", lambda e: win.destroy())


class _HelpButton(tk.Label):
    """Small circular '?' badge — click to pop up contextual help text."""

    def __init__(self, parent, title: str, text: str, bg=BG, **kw):
        super().__init__(
            parent, text="?", font=("Segoe UI", 8, "bold"),
            bg="#cfe3f7", fg=ACCENT, relief="flat", cursor="hand2",
            width=2, **kw
        )
        self.bind("<Button-1>", lambda e: _show_help(self, title, text))


# ── Base tab ──────────────────────────────────────────────────────────────────

class _PipelineTab(tk.Frame):

    TITLE = "Pipeline"
    DESC  = ""
    HELP  = ""   # longer contextual help shown by the "?" button next to the title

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

        title_row = tk.Frame(self, bg=BG)
        title_row.pack(anchor="w", fill="x", padx=16, pady=(14, 0))
        tk.Label(title_row, text=self.TITLE, font=("Segoe UI", 13, "bold"),
                 bg=BG, fg="#1a1a1a").pack(side="left")
        if self.HELP:
            _HelpButton(title_row, self.TITLE, self.HELP).pack(
                side="left", padx=(8, 0))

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
        self._redcap_chk = tk.Checkbutton(
            rc, text=" Upload results to REDCap",
            variable=self._use_redcap,
            font=FONT, bg=BG, activebackground=BG, fg="#333",
            selectcolor="#ddeeff",
        )
        self._redcap_chk.pack(side="left")
        self._redcap_note = tk.Label(
            rc, text="(uses the REDCap target selected above)",
            font=("Segoe UI", 9), bg=BG, fg="#999")
        self._redcap_note.pack(side="left", padx=6)

        # Local files (individual results + combined summary) are always
        # written by the pipelines themselves — REDCap upload is the only
        # optional step, governed by this checkbox plus the global target bar.
        if _redcap_env is not None:
            _redcap_env.trace_add("write", lambda *_: self._sync_redcap_availability())
        self._sync_redcap_availability()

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

    def _sync_redcap_availability(self):
        """Grey out the REDCap checkbox and force it off while the global
        target bar is set to Local Only."""
        env = _redcap_env.get() if _redcap_env else "test"
        if env == LOCAL_ONLY_KEY:
            self._use_redcap.set(False)
            self._redcap_chk.config(state="disabled")
            self._redcap_note.config(
                text="(disabled — REDCap Target above is set to Local Only)")
        else:
            self._redcap_chk.config(state="normal")
            self._redcap_note.config(text="(uses the REDCap target selected above)")

    def _on_run(self):
        if self._running:
            return
        if not self._validate():
            return

        env        = _redcap_env.get() if _redcap_env else "test"
        use_redcap = self._use_redcap.get() and env != LOCAL_ONLY_KEY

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
        elif env == LOCAL_ONLY_KEY:
            self._log_append("hdr", "REDCap upload : disabled (Local Only mode)\n\n")
        else:
            self._log_append("hdr", "REDCap upload : disabled\n\n")

        threading.Thread(target=self._worker, daemon=True).start()

    def _worker(self):
        old_out, old_err = sys.stdout, sys.stderr
        sys.stdout = _Tee(lambda s: self._log_append("", s))
        sys.stderr = _Tee(lambda s: self._log_append("err", s))
        try:
            env = _redcap_env.get() if _redcap_env else "test"
            use_redcap = self._use_redcap.get() and env != LOCAL_ONLY_KEY
            self._run_pipeline(use_redcap)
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
    HELP  = (
        "Select the folder that holds one subfolder per participant "
        "(ABC0001/, ABC0002/, …), each containing that participant's "
        "_HNT_ .txt file(s) — usually Hamberger_raw_data.\n\n"
        "Age/education norms and the demographics lookup CSV are found "
        "automatically relative to that folder, so there is nothing else "
        "to select.\n\n"
        "The pipeline computes 14 metrics per participant (accuracy, RT, "
        "TOT, summary/standard scores) and z-scores them against age- and "
        "education-stratified norms for participants 55 and older. "
        "Individual scored files plus one combined Excel workbook are "
        "written back into the same folder you selected."
    )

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
    HELP  = (
        "Select the folder that holds the raw SPR .txt files directly "
        "(not participant subfolders — the files themselves sit in this "
        "folder).\n\n"
        "'Header lines to skip' — see the ? next to that option; picking "
        "the wrong value produces empty or garbled output.\n\n"
        "The pipeline computes 14 metrics per participant: overall/SR/OR "
        "accuracy and reading times at each of five sentence regions "
        "(Subject, RC, Main Clause, Modifier, Question). Cleaned files go "
        "to a cleaned/ subfolder and results plus a merged Excel summary "
        "go to a results/ subfolder, both created automatically inside "
        "the folder you selected."
    )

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
        _HelpButton(
            hl_frame,
            "Header lines to skip",
            "The raw SPR .txt file format changed between collection waves, "
            "so the parser needs to know how many header lines to skip "
            "before the actual trial data starts.\n\n"
            "• 4 — original (Year 1 / baseline) data collection format.\n"
            "• 8 — Year 5 (longitudinal, _5) data collection format — an "
            "extra 4 lines of header were added starting with that wave.\n\n"
            "If you pick the wrong value, every row is misread and the "
            "output will come out empty or garbled. If that happens, "
            "switch to the other option and run again — it's safe to "
            "re-run.",
        ).pack(side="left", padx=(6, 12))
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
    HELP  = (
        "Parses four executive function tasks — Stroop, Flanker, Go/No-Go, "
        "and Pattern Comparison.\n\n"
        "• Master CSV — the master_*.csv file listing each participant ID "
        "alongside the filenames of their individual task data files. This "
        "is what tells the pipeline which raw files belong to which "
        "participant. Don't have one yet? Use the 'Build Master CSV' "
        "section above to generate it.\n"
        "• Experiment Data Folder — where all of those individual task "
        ".txt files actually live.\n"
        "• Output Folder — where results.csv and per-participant summary "
        "files are written. It defaults to the standard output location "
        "(ABC_Psytoolkit_March/output); only change it if you specifically "
        "want results saved elsewhere."
    )

    MASTER_HELP = (
        "Builds the master_*.csv file that Step 2 below needs — one row per "
        "participant listing which raw task file (Stroop/Flanker/Go-No-Go/"
        "Pattern Comparison) belongs to them.\n\n"
        "It works by reading PsyToolKit's survey/session log files (which "
        "record the participant ID and a start time for each task) and "
        "matching each task to the corresponding raw data file — first by "
        "exact session ID when available, otherwise by closest timestamp "
        "(within a 3-hour window).\n\n"
        "Only needed once per new batch of PsyToolKit data — if a master "
        "CSV already exists for this data, you can skip straight to Step 2."
    )

    def _build_inputs(self, body):
        # ── Step 1: Build Master CSV ────────────────────────────────────────
        step1 = tk.LabelFrame(
            body, text="  Step 1 — Build Master CSV  (optional, only if you don't have one yet)  ",
            font=BOLD, bg=BG, fg="#333", labelanchor="nw", relief="groove", bd=1,
        )
        step1.pack(fill="x", pady=(0, 14))

        step1_hdr = tk.Frame(step1, bg=BG)
        step1_hdr.pack(fill="x", padx=10, pady=(6, 2))
        tk.Label(
            step1_hdr,
            text="Matches each participant's PsyToolKit session to their raw task "
                 "files and writes the master CSV used by Step 2 below.",
            font=("Segoe UI", 9), bg=BG, fg="#666", wraplength=560, justify="left",
        ).pack(side="left")
        _HelpButton(step1_hdr, "Build Master CSV", self.MASTER_HELP).pack(
            side="left", padx=(8, 0), anchor="n")

        self._survey_folder = _DropEntry(
            step1,
            label="Survey Data Folder  (PsyToolKit session/survey log files)",
        )
        self._survey_folder.pack(fill="x", padx=10, pady=4)

        self._master_out = _DropEntry(
            step1,
            label="Output Master CSV  (leave blank to auto-name it inside the Experiment Data Folder below)",
            pick_file=True,
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")],
        )
        self._master_out.pack(fill="x", padx=10, pady=4)

        tk.Label(
            step1,
            text="Uses the Experiment Data Folder selected in Step 2 below as the "
                 "source of raw task files.",
            font=("Segoe UI", 9, "italic"), bg=BG, fg="#888",
        ).pack(anchor="w", padx=10, pady=(0, 4))

        build_row = tk.Frame(step1, bg=BG)
        build_row.pack(anchor="w", padx=10, pady=(2, 10))
        tk.Button(
            build_row, text="⚙   Build Master CSV",
            font=FONT, relief="flat", bg="#6a1fb8", fg="white",
            cursor="hand2", padx=10, pady=5,
            command=self._build_master_csv,
        ).pack(side="left")

        ttk.Separator(body, orient="horizontal").pack(fill="x", pady=(0, 12))

        # ── Step 2: Run Parser ───────────────────────────────────────────────
        tk.Label(body, text="Step 2 — Run Parser", font=BOLD, bg=BG, fg="#333"
                 ).pack(anchor="w", pady=(0, 4))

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

    def _build_master_csv(self):
        survey_dir = self._survey_folder.get()
        raw_dir    = self._data_folder.get()
        out_path   = self._master_out.get()

        if not survey_dir:
            messagebox.showwarning("No survey folder",
                                   "Please select the survey data folder.")
            return
        if not os.path.isdir(survey_dir):
            messagebox.showerror("Not found", f"Survey folder not found:\n{survey_dir}")
            return
        if not raw_dir:
            messagebox.showwarning(
                "No experiment data folder",
                "Please select the Experiment Data Folder in Step 2 below first "
                "— the master CSV builder reads raw task files from there.",
            )
            return
        if not os.path.isdir(raw_dir):
            messagebox.showerror("Not found", f"Experiment data folder not found:\n{raw_dir}")
            return

        if not out_path:
            out_path = os.path.join(raw_dir, f"master_{date.today():%Y-%m-%d}.csv")
            self._master_out.var.set(out_path)

        buf = io.StringIO()
        try:
            with contextlib.redirect_stdout(buf):
                mod = _load_module("psy_master")
                mod.SURVEY_DIR = survey_dir
                mod.RAW_DIR    = raw_dir
                mod.OUT_MASTER = out_path
                result = mod.main()
        except Exception:
            messagebox.showerror(
                "Build failed",
                f"{buf.getvalue()}\n{traceback.format_exc()}",
            )
            return

        written_path, n = result if result else (out_path, None)
        self._csv.var.set(written_path)
        count_msg = f"{n} participant(s) written.\n\n" if n is not None else ""
        messagebox.showinfo(
            "Master CSV built",
            f"{count_msg}Saved to:\n{written_path}\n\n"
            "The Master CSV File field in Step 2 has been filled in for you.",
        )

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

        title_row = tk.Frame(self, bg=BG)
        title_row.pack(anchor="w", fill="x", padx=16, pady=(14, 0))
        tk.Label(title_row, text="REDCap Compare", font=("Segoe UI", 13, "bold"),
                 bg=BG, fg="#1a1a1a").pack(side="left")
        _HelpButton(
            title_row, "REDCap Compare",
            "Fetches every record from both the test and production REDCap "
            "projects and diffs them field by field. Production is treated "
            "as ground truth; Test shows what your pipelines have uploaded "
            "there so far. Use it after a pipeline run to confirm the "
            "upload landed correctly, or to hunt down scoring/mapping bugs "
            "that only show up once data is in REDCap.\n\n"
            "Row colours in the table: RED = mismatch, YELLOW = record "
            "only in production, BLUE = record only in test, WHITE = "
            "match. Use Export to save the full (unfiltered) diff to "
            "Excel or CSV.",
        ).pack(side="left", padx=(8, 0))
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
        id_entry.pack(side="left", padx=(4, 4), ipady=3)
        _HelpButton(
            opt, "Join field",
            "The REDCap field name used to match up a record in production "
            "with the corresponding record in test, so their other fields "
            "can be compared. Defaults to subject_id, which is the "
            "participant ID field in this project.\n\n"
            "Only change this if your REDCap project identifies "
            "participants under a different field name — an incorrect "
            "join field will make every participant look like they're "
            "'only in production' or 'only in test'.",
        ).pack(side="left", padx=(0, 16))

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

        h2("2. Set your REDCap credentials")
        body(
            "The app loads your REDCap API tokens from a local config file — they are never "
            "stored in the source code. Easiest way: click the '⚙ REDCap Settings' button in "
            "the top-right of the header and fill in the three fields — this writes "
            "redcap_config.txt for you and takes effect immediately, no restart needed. If the "
            "file is missing or incomplete when the app launches, this dialog opens "
            "automatically."
        )
        body("You can also edit the file by hand if you prefer: copy redcap_config.txt.example "
             "(in the same folder as pipeline_gui.py) to redcap_config.txt, then fill in:")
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
        h1("REDCap Target Bar")
        body(
            "The coloured bar directly below the header is a single, app-wide switch "
            "controlling REDCap upload for every tab. It has three positions:"
        )
        bullet(
            "GREEN  [TEST] — the test/copy project.  Safe for checking pipeline output "
            "without affecting real data.  This is the default on every launch."
        )
        bullet(
            "AMBER  [LIVE] — the production project.  All uploads are permanent.  "
            "A confirmation dialog appears before any data is sent."
        )
        bullet(
            "GREY  [LOCAL] — Local Only.  REDCap upload is switched off everywhere: "
            "each tab's 'Upload results to REDCap' checkbox is greyed out and forced "
            "unchecked, so a run can only write local result files. Use this when you "
            "just want to process data without touching REDCap at all, or as a safe "
            "mode for anyone unfamiliar with the tool."
        )
        body(
            "Local result files (individual results plus the combined/merged summary) "
            "are always written by every pipeline regardless of which of these three "
            "is selected — REDCap upload is the only thing this bar controls."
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
            "Step 1 — Build Master CSV (optional): if you don't already have a master CSV "
            "for this batch of data, fill in the Survey Data Folder and the Experiment Data "
            "Folder (Step 2) and click Build Master CSV. It matches each participant's "
            "PsyToolKit session to their raw task files and writes the master CSV, then "
            "fills the Master CSV File field below automatically."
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
            "bar at the top. When unchecked (or when the bar above is set to Local Only, which "
            "greys this checkbox out) the pipeline runs identically but no data is sent — local "
            "result files are written either way."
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

        h2("REDCap Settings dialog keeps opening on launch")
        body(
            "This means redcap_config.txt is missing or incomplete. Fill in all three fields "
            "(API URL, test token, production token) and click Save — it won't reopen "
            "automatically once the file is complete. The app runs fine without it; you just "
            "won't be able to use REDCap upload until it's configured."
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
    root.geometry("900x760")
    root.minsize(820, 600)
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

    tk.Button(
        hdr, text="⚙  REDCap Settings", font=("Segoe UI", 9, "bold"),
        bg=ACCENT, fg="white", relief="flat", activebackground="#185480",
        activeforeground="white", cursor="hand2", padx=10, pady=4,
        command=lambda: RedcapSettingsDialog(root),
    ).pack(side="right", padx=14)

    if not _DND:
        tk.Label(
            hdr, text="pip install tkinterdnd2  to enable drag-and-drop",
            font=("Segoe UI", 8), bg=ACCENT, fg="#aaccff",
        ).pack(side="right", padx=14)

    # ── REDCap environment switcher ───────────────────────────────────────────
    _RedcapBar(root, _redcap_env).pack(fill="x")

    # First-run guidance: if REDCap isn't configured yet, open the settings
    # dialog automatically instead of making the user go hunting for it.
    if not _RC_CONFIGURED:
        root.after(300, lambda: RedcapSettingsDialog(root))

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
