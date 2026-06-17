"""
app_ui.py
---------
Standalone GUI application – WLAN AutoConfig Event Log Analyzer.

Intel dark-blue theme, built entirely with tkinter (stdlib; no extra
installs required beyond the normal pipeline dependencies).

UI Layout
~~~~~~~~~
  ┌──────────────────────────────────────────────────────────────────┐
  │  WLAN AutoConfig Event Log Analyzer          Intel WiFi KPI Tool │  ← header
  ├──────────────────────────────────────────────────────────────────┤
  │  [▶ Run Analysis]   [✕ Exit]                         Ready       │  ← button bar
  ├───────────────────────┬──────────────────────────────────────────┤
  │  Execution Steps      │  Log Output                              │
  │  ○ Step 1 …           │  [*]  Exporting WLAN-AutoConfig log …   │
  │  ○ Step 2 …           │  [PASS] Create new folder … success     │
  │  ○ Step 3 …           │  [FAIL] copy … fail                     │
  │  ○ Step 4 …           │  [WARN] …                               │
  │  ○ Step 5 …           │  …                                      │
  │  ○ Step 6 …           │                                         │
  │  ○ Step 7 …           │                                         │
  ├───────────────────────┴──────────────────────────────────────────┤
  │  [Wanna Upload Analysis Report ?]  [Yes]  [No]              │  ← upload query (inside Step 7, after Actions 2–6)
  ├───────────────────────────────────────────────────────────────────┤
  │  ✔ Upload complete - your folder:  \\share\\...\\FolderName  [Copy] │  <- result bar
  └──────────────────────────────────────────────────────────────────┘

Log colour codin
~~~~~~~~~~~~~~~~~
  [PASS]          → green    #69F0AE
  [FAIL] [ERROR]  → red      #FF5252
  [WARN] [!]      → orange   #FFB74D
  [*]             → cyan     #29B6F6   (step progress)
  [+]             → lt-green #AAFFAA   (success detail)
  ── headers ──   → gold     #FFD54F
  other           → white    #FFFFFF

Upload query (inside Step 7, after Actions 2–6)
~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
  Step 7 always runs Actions 2–6 (CDE dump, staging folder, file copies).
  After Action 6 a modal dialog is shown:

      "Wanna Upload Analysis Report ?"
         [Yes]   – run Action 7 (connect) + Action 8 (upload to share),
                   then auto-open the HTML report (✔)
         [No]    – skip Actions 7–8, auto-open the HTML report (✔) immediately

  If the user clicks [Yes] but exhausts all credential retries and chooses
  to exit the connection loop, the upload is skipped and the HTML report
  is auto-opened (✔) before the worker thread returns.

Credential re-entry (WRT_Dump share login)
~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
  builtins.input() is patched while the pipeline runs so that every
  interactive prompt from WRT_Dump._connect_share() is routed through
  a tkinter dialog instead of the console:
    • "choice [1/2]"           prompt → Yes/No messagebox
    • "__CREDENTIALS_NEEDED__" prompt → combined Username + Password dialog
                                        (Username pre-filled from Windows
                                         Credential Manager if a profile
                                         was saved by a previous run;
                                         credentials are saved on first
                                         successful connection)
    • "password"               prompt → masked single-line Entry dialog

Running the application
~~~~~~~~~~~~~~~~~~~~~~~
  python app_ui.py          (auto-elevates via UAC if not Administrator)

  The pipeline itself is unchanged; this file only wraps it with a GUI.
  The command-line entry point ExportWLANAutoConfig.py still works as
  before for headless / scripted use.

CJK path compatibility
~~~~~~~~~~~~~~~~~~~~~~
  All file paths in the pipeline may safely contain Chinese, Japanese or
  Korean characters:

  • OUTPUT_DIR / OUTPUT_HTML / OUTPUT_EXCEL  – built from
    os.path.expanduser("~") which returns the correct Unicode home path
    even when the Windows username contains CJK characters.  os.makedirs,
    openpyxl wb.save(), and open(..., encoding="utf-8") all call the
    Windows Unicode API internally.

  • os.startfile(OUTPUT_HTML)  – implemented via ShellExecuteW (Unicode
    variant); opens the HTML report correctly regardless of CJK in the path.

  • FileHandler(TOOL_LOG_FILE, encoding="utf-8")  – the log file itself is
    at C:\\Temp\\ConnectSessionTool.log (ASCII), but CJK characters that
    appear inside log messages (e.g. a CJK-named staging folder printed by
    WRT_Dump) are written correctly because the handler uses UTF-8.

  • tkinter Text widget  – renders Unicode natively; CJK characters in
    log lines (SSID names, folder names, etc.) display without corruption.
"""

import builtins
import logging
import os
import queue
import sys
import threading
import tkinter as tk
from tkinter import messagebox
from datetime import datetime

# ── Pipeline imports ──────────────────────────────────────────────────────────
from config import (
    LOG_PATH, OUTPUT_DIR, OUTPUT_EXCEL, OUTPUT_HTML, TOOL_LOG_FILE,
    ensure_output_dir,
)
from log_exporter    import export_event_log
from log_parser      import parse_log
from session_builder import build_sessions
from summarizer      import build_summary
from excel_writer    import write_excel
from html_writer     import write_html
from WRT_Dump import (
    _run_cde_commands,
    _create_local_folder,
    _copy_wrt_zip,
    _copy_file,
    _connect_share,
    _upload_folder_to_share,
    _get_saved_username,
    SHARE_PATH,
)

# ─────────────────────────────────────────────────────────────────────────────
# Theme constants (Intel dark-blue palette)
# ─────────────────────────────────────────────────────────────────────────────
_BG_WIN    = "#0F1923"   # main window background
_BG_PANEL  = "#162030"   # panel / card background
_BG_STEP   = "#1A2638"   # step progress panel
_BG_HDR    = "#0071C5"   # Intel blue header
_BG_BTN    = "#0066B3"   # Run button
_BG_RES    = "#0D1820"   # result banner
_BG_LOG    = "#0A1520"   # log text background

_FG_WHITE  = "#FFFFFF"
_FG_CYAN   = "#29B6F6"   # [*] step progress
_FG_GREEN  = "#69F0AE"   # [PASS]
_FG_LT_GRN = "#AAFFAA"  # [+] success detail
_FG_RED    = "#FF5252"   # [FAIL] / [ERROR]
_FG_ORANGE = "#FFB74D"   # [WARN] / [!]
_FG_GOLD   = "#FFD54F"   # section labels / headers
_FG_GREY   = "#607D8B"   # idle / secondary text
_FG_LINK   = "#80D8FF"   # share path link

_FONT_HDR  = ("Segoe UI", 13, "bold")
_FONT_SUB  = ("Segoe UI",  8)
_FONT_STEP = ("Segoe UI",  9)
_FONT_LOG  = ("Consolas",  9)
_FONT_LINK = ("Consolas", 10)
_FONT_BTN  = ("Segoe UI", 10, "bold")

# Step icon characters
_ICON_IDLE = " ○ "
_ICON_RUN  = " ◉ "
_ICON_PASS = " ✔ "
_ICON_FAIL = " ✘ "

# Step labels shown in the left panel
_STEPS = [
    "Step 1   Export WLAN-AutoConfig Log",
    "Step 2   Parse XML Log File",
    "Step 3   Build Sessions & Failures",
    "Step 4   Compute KPI Statistics",
    "Step 5   Write Excel Workbook",
    "Step 6   Write HTML Report",
    "Step 7   WRT Dump & Upload to Share",
]


# ─────────────────────────────────────────────────────────────────────────────
# File logger  –  mirrors every GUI log line to C:\Temp\ConnectSessionTool.log
# ─────────────────────────────────────────────────────────────────────────────

# Module-level logger; configured fresh at the start of each run.
_file_logger: logging.Logger = logging.getLogger("ConnectSessionTool")


def _setup_file_logger() -> None:
    """
    (Re-)configure _file_logger for the current run session.

    Each run appends to  C:\\Temp\\ConnectSessionTool.log  with a visible
    session-start separator so multiple runs in the same file are easy to
    distinguish.  The log format is:

        2026-04-22 14:05:03.412 | INFO  | [*] Step 1 – Exporting …
        2026-04-22 14:05:04.001 | PASS  | [PASS] connect to share …
        2026-04-22 14:05:04.002 | STEP  | Step 1 → PASS
    """
    logger = _file_logger
    logger.setLevel(logging.DEBUG)

    # Remove any handlers left over from a previous run.
    for h in logger.handlers[:]:
        try:
            h.close()
        except Exception:
            pass
        logger.removeHandler(h)

    # Ensure the target directory exists (C:\Temp is almost always present,
    # but create it defensively).
    os.makedirs(os.path.dirname(TOOL_LOG_FILE), exist_ok=True)

    fh = logging.FileHandler(TOOL_LOG_FILE, encoding="utf-8", mode="a")
    fh.setLevel(logging.DEBUG)
    fh.setFormatter(
        logging.Formatter(
            fmt="%(asctime)s.%(msecs)03d | %(levelname)-5s | %(message)s",
            datefmt="%Y-%m-%d %H:%M:%S",
        )
    )
    logger.addHandler(fh)
    # Prevent propagation to the root logger (avoids duplicate console output).
    logger.propagate = False

    # Write a clear session-start banner so the file stays human-readable.
    logger.info("=" * 70)
    logger.info("  SESSION START  %s", datetime.now().strftime("%Y-%m-%d  %H:%M:%S"))
    logger.info("  Log file : %s", TOOL_LOG_FILE)
    logger.info("=" * 70)


# ─────────────────────────────────────────────────────────────────────────────
# stdout redirector  – forwards every line to the UI log widget
# ─────────────────────────────────────────────────────────────────────────────
class _Redirector:
    """
    Replace sys.stdout so that all print() calls from pipeline modules are
    captured and forwarded to App._append_log() via tkinter's after().
    Line-buffered: the callback is called once per complete '\n'-terminated line.
    """

    def __init__(self, callback):
        self._cb  = callback
        self._buf = ""

    def write(self, text: str) -> None:
        self._buf += text
        while "\n" in self._buf:
            line, self._buf = self._buf.split("\n", 1)
            if line:
                self._cb(line)

    def flush(self) -> None:
        if self._buf.strip():
            self._cb(self._buf)
            self._buf = ""


# ─────────────────────────────────────────────────────────────────────────────
# Main application window
# ─────────────────────────────────────────────────────────────────────────────
class App(tk.Tk):
    """
    Main tkinter window.

    All UI widget creation is in _build_ui().
    The pipeline runs in a daemon thread (_worker) so the UI stays responsive.
    Step icons and log lines are updated from the main thread via after().
    """

    def __init__(self) -> None:
        super().__init__()
        self.title("WLAN AutoConfig Event Log Analyzer")
        self.geometry("980x720")
        self.minsize(820, 580)
        self.configure(bg=_BG_WIN)
        self.resizable(True, True)

        # State
        self._upload_folder: str | None = None
        self._step_icons:  list[tk.Label] = []
        self._step_labels: list[tk.Label] = []

        self._build_ui()

    # ── UI construction ────────────────────────────────────────────────────────

    def _build_ui(self) -> None:
        self._build_header()
        self._build_button_bar()
        self._build_body()
        self._build_result_banner()

    def _build_header(self) -> None:
        """Dark-blue Intel header bar with title and subtitle."""
        hdr = tk.Frame(self, bg=_BG_HDR, height=60)
        hdr.pack(fill="x", side="top")
        hdr.pack_propagate(False)

        tk.Label(
            hdr,
            text="  WLAN AutoConfig Event Log Analyzer",
            bg=_BG_HDR, fg=_FG_WHITE,
            font=_FONT_HDR, anchor="w",
        ).pack(side="left", padx=10, pady=4)

        tk.Label(
            hdr,
            text="Intel WiFi KPI Tool  |  V4.0  ",
            bg=_BG_HDR, fg="#C8E6FF",
            font=_FONT_SUB, anchor="e",
        ).pack(side="right", padx=14)

    def _build_button_bar(self) -> None:
        """Run / Exit buttons and a status label."""
        bar = tk.Frame(self, bg=_BG_PANEL, height=46)
        bar.pack(fill="x", side="top")
        bar.pack_propagate(False)

        self._btn_run = tk.Button(
            bar,
            text="▶   Run Analysis",
            command=self._on_run,
            bg=_BG_HDR, fg=_FG_WHITE,
            activebackground="#005AA0", activeforeground=_FG_WHITE,
            font=_FONT_BTN, relief="flat", cursor="hand2",
            padx=18, pady=5,
        )
        self._btn_run.pack(side="left", padx=12, pady=6)

        tk.Button(
            bar,
            text="✕   Exit",
            command=self.destroy,
            bg=_BG_PANEL, fg=_FG_GREY,
            activebackground="#2A3A4A", activeforeground=_FG_WHITE,
            font=_FONT_BTN, relief="flat", cursor="hand2",
            padx=14, pady=5,
        ).pack(side="left", padx=2, pady=6)

        self._lbl_status = tk.Label(
            bar, text="Ready",
            bg=_BG_PANEL, fg=_FG_GREY,
            font=_FONT_SUB,
        )
        self._lbl_status.pack(side="right", padx=14)

    def _build_body(self) -> None:
        """
        Horizontal split:
          Left  (240 px fixed) – step progress panel
          Right (remaining)    – scrollable log output
        """
        body = tk.Frame(self, bg=_BG_WIN)
        body.pack(fill="both", expand=True, side="top")

        # ── Step panel ────────────────────────────────────────────────────────
        step_frame = tk.Frame(body, bg=_BG_STEP, width=240)
        step_frame.pack(side="left", fill="y")
        step_frame.pack_propagate(False)

        tk.Label(
            step_frame,
            text="  Execution Steps",
            bg=_BG_STEP, fg=_FG_GOLD,
            font=("Segoe UI", 9, "bold"), anchor="w",
        ).pack(fill="x", padx=8, pady=(12, 4))

        for label in _STEPS:
            row = tk.Frame(step_frame, bg=_BG_STEP)
            row.pack(fill="x", padx=4, pady=2)

            icon = tk.Label(
                row, text=_ICON_IDLE,
                bg=_BG_STEP, fg=_FG_GREY,
                font=("Consolas", 10, "bold"), width=3, anchor="w",
            )
            icon.pack(side="left")

            lbl = tk.Label(
                row, text=label,
                bg=_BG_STEP, fg=_FG_GREY,
                font=_FONT_STEP, anchor="w",
            )
            lbl.pack(side="left", fill="x", expand=True)

            self._step_icons.append(icon)
            self._step_labels.append(lbl)

        # Separator between panels
        tk.Frame(body, bg="#253545", width=1).pack(side="left", fill="y")

        # ── Log pane ──────────────────────────────────────────────────────────
        log_frame = tk.Frame(body, bg=_BG_WIN)
        log_frame.pack(side="left", fill="both", expand=True)

        tk.Label(
            log_frame,
            text="  Log Output",
            bg=_BG_WIN, fg=_FG_GOLD,
            font=("Segoe UI", 9, "bold"), anchor="w",
        ).pack(fill="x", padx=8, pady=(10, 2))

        # Text widget + scrollbars
        txt_outer = tk.Frame(log_frame, bg=_BG_WIN)
        txt_outer.pack(fill="both", expand=True, padx=8, pady=(0, 4))

        v_sb = tk.Scrollbar(txt_outer, orient="vertical")
        v_sb.pack(side="right", fill="y")

        h_sb = tk.Scrollbar(txt_outer, orient="horizontal")
        h_sb.pack(side="bottom", fill="x")

        self._log_txt = tk.Text(
            txt_outer,
            bg=_BG_LOG, fg=_FG_WHITE,
            font=_FONT_LOG,
            state="disabled",
            relief="flat",
            wrap="none",
            yscrollcommand=v_sb.set,
            xscrollcommand=h_sb.set,
            selectbackground="#1A4060",
            insertbackground=_FG_WHITE,
            pady=4, padx=6,
        )
        self._log_txt.pack(side="left", fill="both", expand=True)
        v_sb.config(command=self._log_txt.yview)
        h_sb.config(command=self._log_txt.xview)

        # Colour tags for assertion prefixes
        self._log_txt.tag_configure("pass",   foreground=_FG_GREEN)
        self._log_txt.tag_configure("fail",   foreground=_FG_RED)
        self._log_txt.tag_configure("warn",   foreground=_FG_ORANGE)
        self._log_txt.tag_configure("info",   foreground=_FG_CYAN)
        self._log_txt.tag_configure("ok",     foreground=_FG_LT_GRN)
        self._log_txt.tag_configure("hdr",    foreground=_FG_GOLD,
                                              font=("Consolas", 9, "bold"))
        self._log_txt.tag_configure("grey",   foreground=_FG_GREY)
        self._log_txt.tag_configure("white",  foreground=_FG_WHITE)

    def _build_result_banner(self) -> None:
        """
        Bottom banner shown after a successful upload.
        Contains the full share folder path and a one-click Copy button.
        Hidden initially; shown by _show_result().
        """
        self._res_frame = tk.Frame(self, bg=_BG_RES, height=68)
        # Not packed yet – pack_forget() keeps it hidden until upload succeeds.

        top_row = tk.Frame(self._res_frame, bg=_BG_RES)
        top_row.pack(fill="x", padx=14, pady=(6, 0))

        tk.Label(
            top_row,
            text="✔  Upload complete  –  your folder on the share:",
            bg=_BG_RES, fg=_FG_GREEN,
            font=("Segoe UI", 9, "bold"), anchor="w",
        ).pack(side="left")

        link_row = tk.Frame(self._res_frame, bg=_BG_RES)
        link_row.pack(fill="x", padx=14, pady=(2, 6))

        self._lbl_link = tk.Label(
            link_row,
            text="",
            bg=_BG_RES, fg=_FG_LINK,
            font=_FONT_LINK, anchor="w", cursor="hand2",
        )
        self._lbl_link.pack(side="left", fill="x", expand=True)

        tk.Button(
            link_row,
            text="📋  Copy Link",
            command=self._copy_link,
            bg=_BG_HDR, fg=_FG_WHITE,
            activebackground="#005AA0", activeforeground=_FG_WHITE,
            font=("Segoe UI", 9, "bold"),
            relief="flat", cursor="hand2",
            padx=10, pady=3,
        ).pack(side="right", padx=(8, 0))

    # ── Button handlers ────────────────────────────────────────────────────────

    def _on_run(self) -> None:
        """Start the analysis pipeline in a background thread."""
        # Set up / rotate the file logger for this run before the thread starts.
        _setup_file_logger()
        self._btn_run.config(state="disabled", text="  Running …")
        self._lbl_status.config(text="Running …", fg=_FG_CYAN)
        self._clear_log()
        self._reset_steps()
        self._hide_result()
        threading.Thread(target=self._worker, daemon=True).start()

    def _copy_link(self) -> None:
        if self._upload_folder:
            self.clipboard_clear()
            self.clipboard_append(self._upload_folder)
            messagebox.showinfo(
                "Copied",
                f"Share path copied to clipboard:\n\n{self._upload_folder}",
                parent=self,
            )

    # ── Worker thread (full pipeline) ─────────────────────────────────────────

    def _worker(self) -> None:
        """
        Runs the complete 7-step analysis pipeline.
        Redirects sys.stdout and builtins.input() for UI integration.
        All widget updates are deferred to the main thread via after().
        """
        _orig_stdout = sys.stdout
        _orig_input  = builtins.input
        sys.stdout   = _Redirector(
            lambda line: self.after(0, lambda l=line: self._append_log(l))
        )
        builtins.input = self._ui_input

        try:
            self._divider()
            self._log_info(f"  Started  {datetime.now().strftime('%Y-%m-%d  %H:%M:%S')}")
            self._divider()

            # ── Step 1 ──────────────────────────────────────────────────────
            self._set_step(0, "run")
            print("[*] Step 1 – Exporting WLAN-AutoConfig event log …")
            ensure_output_dir()
            export_event_log()
            self._set_step(0, "pass")

            # ── Step 2 ──────────────────────────────────────────────────────
            self._set_step(1, "run")
            print("[*] Step 2 – Parsing XML log file …")
            events = parse_log(LOG_PATH)
            if not events:
                self._set_step(1, "fail")
                print("[!] No relevant events found in the log. Stopping.")
                return
            self._set_step(1, "pass")

            # ── Step 3 ──────────────────────────────────────────────────────
            self._set_step(2, "run")
            print("[*] Step 3 – Building sessions and failure records …")
            sessions, failure_records = build_sessions(events)
            self._set_step(2, "pass")

            # ── Step 4 ──────────────────────────────────────────────────────
            self._set_step(3, "run")
            print("[*] Step 4 – Computing KPI statistics …")
            summary = build_summary(sessions, failure_records)
            self._set_step(3, "pass")

            # ── Step 5 ──────────────────────────────────────────────────────
            self._set_step(4, "run")
            print("[*] Step 5 – Writing Excel workbook …")
            write_excel(sessions, failure_records, summary, OUTPUT_EXCEL)
            self._set_step(4, "pass")

            # ── Step 6 ──────────────────────────────────────────────────────
            self._set_step(5, "run")
            print("[*] Step 6 – Writing HTML report …")
            write_html(sessions, failure_records, summary, OUTPUT_HTML)
            self._set_step(5, "pass")

            # ── Step 7 – WRT dump & optional upload ──────────────────────────
            self._set_step(6, "run")
            print("[*] Step 7 – Starting WRT dump …")

            print("[*] Action 2 & 3 – Running CDE dump_collect and generate_report …")
            if not _run_cde_commands():
                print("[WARN] CDE dump did not complete – staging and upload will proceed with available files.")

            print("[*] Action 4 – Creating local staging folder at C:\\Temp …")
            local_folder = _create_local_folder()
            if local_folder is None:
                self._set_step(6, "fail")
                print("[WARN] Could not create staging folder. Upload skipped.")
                return

            print("[*] Action 5 – Copying latest WRT zip to staging folder …")
            _copy_wrt_zip(local_folder)

            print("[*] Action 6 – Copying analysis files to staging folder …")
            _copy_file(LOG_PATH,     "WLANAutoConfig.xml", local_folder)
            _copy_file(OUTPUT_EXCEL, "excel",               local_folder)
            _copy_file(OUTPUT_HTML,  "html",                local_folder)

            # ── Ask user: upload to share? ────────────────────────────────────
            _upload_q: queue.Queue = queue.Queue()
            self.after(0, lambda: self._ask_upload(_upload_q))
            do_upload = _upload_q.get()   # blocks worker thread until user responds

            if not do_upload:
                # User chose "No" – skip share upload, open HTML report
                self._set_step(6, "pass")
                print("[*] Share upload skipped by user.")
                print("[+] ✔ Opening HTML report …")
                os.startfile(OUTPUT_HTML)
                self._divider()
                print("  Steps 1–7 (WRT dump) complete.  Share upload skipped.")
                self._divider()
                return

            print("[*] Action 7 – Connecting to Timdaway_Upload share …")
            if not _connect_share():
                self._set_step(6, "fail")
                print("[WARN] Share connection failed. Upload skipped.")
                if os.path.isfile(OUTPUT_HTML):
                    print("[+] ✔ Opening HTML report …")
                    os.startfile(OUTPUT_HTML)
                else:
                    print(f"[WARN] HTML report not found, skipping auto-open: {OUTPUT_HTML}")
                return

            print("[*] Action 8 – Uploading staging folder to share …")
            _upload_folder_to_share(local_folder)
            self._set_step(6, "pass")

            # Compute and display the final share path
            upload_dest = os.path.join(SHARE_PATH, os.path.basename(local_folder))
            self._upload_folder = upload_dest
            self.after(0, lambda: self._show_result(upload_dest))

            print(f"[+] Share folder: {upload_dest}")
            print("[+] ✔ Opening HTML report …")
            os.startfile(OUTPUT_HTML)
            self._divider()
            print("  All steps complete.")
            self._divider()

        except SystemExit:
            # Raised by export_event_log() when it re-launches with elevation.
            _file_logger.info("[*] Process re-launched for UAC elevation – exiting current instance.")
        except Exception as exc:
            import traceback
            tb = traceback.format_exc()
            print(f"[ERROR] Unexpected error: {exc}")
            print(tb)
            _file_logger.error("Unexpected exception: %s", exc)
            _file_logger.debug(tb)
        finally:
            _file_logger.info("=" * 70)
            _file_logger.info("  SESSION END    %s", datetime.now().strftime("%Y-%m-%d  %H:%M:%S"))
            _file_logger.info("=" * 70)
            sys.stdout     = _orig_stdout
            builtins.input = _orig_input
            self.after(0, self._on_worker_done)

    def _on_worker_done(self) -> None:
        self._btn_run.config(state="normal", text="▶   Run Analysis")
        self._lbl_status.config(text="Done", fg=_FG_GREEN)

    # ── Credential dialogs (replaces builtins.input in the worker thread) ────

    def _ui_input(self, prompt: str = "") -> str:
        """
        Thread-safe replacement for builtins.input().
        Routes WRT_Dump credential prompts to tkinter dialogs.
        Blocks the worker thread until the user responds.
        """
        q: queue.Queue = queue.Queue()
        pl = prompt.lower()

        if "[1/2]" in prompt or "choice" in pl:
            self.after(0, lambda: self._ask_retry(q))
        elif "__credentials_needed__" in pl:
            # Show a combined username + password dialog; returns "user\x00pass".
            self.after(0, lambda: self._ask_credentials(q))
        elif "password" in pl:
            self.after(0, lambda: self._ask_entry(prompt, q, masked=True))
        else:
            self.after(0, lambda: self._ask_entry(prompt, q, masked=False))

        return q.get()   # block worker thread until dialog is closed

    def _ask_retry(self, q: queue.Queue) -> None:
        """Show a Yes/No dialog when share connection fails."""
        answer = messagebox.askyesno(
            "Share Connection Failed",
            "Connection to Timdaway_Upload failed.\n\n"
            "Re-enter credentials and try again?",
            parent=self,
        )
        q.put("1" if answer else "2")

    def _ask_credentials(self, q: queue.Queue) -> None:
        """
        Show a combined Username + Password dialog when the share login fails.
        Returns a single string  "<username>\x00<password>"  to the worker thread
        so that _connect_share() can split them apart.

        Username is pre-filled from Windows Credential Manager if a profile
        was saved by a previous successful run.  On first run the field is
        empty and the user enters their own IT credentials.
        Includes a hint label:  ID example : GAR\\<IT User Name>
        """
        dlg = tk.Toplevel(self)
        dlg.title("Share Credentials Required")
        dlg.configure(bg=_BG_PANEL)
        dlg.geometry("420x230")
        dlg.resizable(False, False)
        dlg.grab_set()
        dlg.lift()

        # ── Header ───────────────────────────────────────────────────────────
        tk.Label(
            dlg,
            text="Connection to Timdaway_Upload failed.",
            bg=_BG_PANEL, fg=_FG_RED,
            font=("Segoe UI", 9, "bold"), anchor="w",
        ).pack(padx=16, pady=(14, 2), fill="x")

        tk.Label(
            dlg,
            text="Please enter valid credentials and try again:",
            bg=_BG_PANEL, fg=_FG_WHITE,
            font=_FONT_STEP, anchor="w",
        ).pack(padx=16, pady=(0, 6), fill="x")

        # ── Username row ─────────────────────────────────────────────────────
        tk.Label(
            dlg, text="Username:",
            bg=_BG_PANEL, fg=_FG_GOLD,
            font=_FONT_STEP, anchor="w",
        ).pack(padx=16, fill="x")

        entry_user = tk.Entry(
            dlg,
            bg="#0A1A2A", fg=_FG_WHITE,
            insertbackground=_FG_WHITE,
            font=_FONT_LOG, relief="flat",
        )
        entry_user.pack(padx=16, fill="x", ipady=4)
        entry_user.insert(0, _get_saved_username() or "")   # pre-fill saved username if available
        entry_user.focus_set()

        # Hint sentence beneath username field
        tk.Label(
            dlg,
            text="ID example : GAR\\<IT User Name>",
            bg=_BG_PANEL, fg=_FG_GREY,
            font=("Segoe UI", 8), anchor="w",
        ).pack(padx=16, pady=(2, 6), fill="x")

        # ── Password row ─────────────────────────────────────────────────────
        tk.Label(
            dlg, text="Password:",
            bg=_BG_PANEL, fg=_FG_GOLD,
            font=_FONT_STEP, anchor="w",
        ).pack(padx=16, fill="x")

        entry_pass = tk.Entry(
            dlg,
            show="●",
            bg="#0A1A2A", fg=_FG_WHITE,
            insertbackground=_FG_WHITE,
            font=_FONT_LOG, relief="flat",
        )
        entry_pass.pack(padx=16, fill="x", ipady=4)

        # ── OK button ────────────────────────────────────────────────────────
        def _ok(event=None) -> None:
            q.put(f"{entry_user.get()}\x00{entry_pass.get()}")
            dlg.destroy()

        entry_user.bind("<Return>", lambda e: entry_pass.focus_set())
        entry_pass.bind("<Return>", _ok)

        tk.Button(
            dlg, text="OK",
            command=_ok,
            bg=_BG_HDR, fg=_FG_WHITE,
            activebackground="#005AA0",
            relief="flat", cursor="hand2",
            font=("Segoe UI", 9, "bold"),
            padx=22, pady=4,
        ).pack(pady=10)

    def _ask_upload(self, q: queue.Queue) -> None:
        """
        Show a styled Yes/No dialog asking whether to upload to the share folder.
        Puts True (Yes) or False (No) into *q* and closes.
        Called from the main thread; worker thread blocks on q.get().
        """
        dlg = tk.Toplevel(self)
        dlg.title("Wanna Upload Analysis Report ?")
        dlg.configure(bg=_BG_PANEL)
        dlg.geometry("440x175")
        dlg.resizable(False, False)
        dlg.grab_set()
        dlg.lift()

        tk.Label(
            dlg,
            text="Wanna Upload Analysis Report ?",
            bg=_BG_PANEL, fg=_FG_WHITE,
            font=("Segoe UI", 11, "bold"), anchor="center",
        ).pack(padx=16, pady=(24, 8), fill="x")

        tk.Label(
            dlg,
            text='WRT Dump (Actions 2–6) is already complete.\n'
                 'Click "Yes" to upload to the share, or "No" to open the HTML report now.',
            justify="center",
            bg=_BG_PANEL, fg=_FG_GREY,
            font=_FONT_STEP, anchor="center",
        ).pack(padx=16, pady=(0, 16), fill="x")

        btn_row = tk.Frame(dlg, bg=_BG_PANEL)
        btn_row.pack()

        def _yes() -> None:
            q.put(True)
            dlg.destroy()

        def _no() -> None:
            q.put(False)
            dlg.destroy()

        tk.Button(
            btn_row, text="  Yes  ",
            command=_yes,
            bg=_FG_GREEN, fg=_BG_WIN,
            activebackground="#50D090", activeforeground=_BG_WIN,
            relief="flat", cursor="hand2",
            font=("Segoe UI", 10, "bold"),
            padx=20, pady=6,
        ).pack(side="left", padx=(0, 14))

        tk.Button(
            btn_row, text="  No  ",
            command=_no,
            bg=_FG_RED, fg=_FG_WHITE,
            activebackground="#DD3333", activeforeground=_FG_WHITE,
            relief="flat", cursor="hand2",
            font=("Segoe UI", 10, "bold"),
            padx=20, pady=6,
        ).pack(side="left")

        # Pressing Escape is treated as "No"
        dlg.bind("<Escape>", lambda _e: _no())

    def _ask_entry(self, prompt: str, q: queue.Queue, masked: bool) -> None:
        """Show a single-line entry dialog for username or password."""
        dlg = tk.Toplevel(self)
        dlg.title("Credential Required")
        dlg.configure(bg=_BG_PANEL)
        dlg.geometry("400x135")
        dlg.resizable(False, False)
        dlg.grab_set()
        dlg.lift()

        tk.Label(
            dlg, text=prompt.strip(),
            bg=_BG_PANEL, fg=_FG_WHITE,
            font=_FONT_STEP, wraplength=360, anchor="w",
        ).pack(padx=16, pady=(14, 6), fill="x")

        entry = tk.Entry(
            dlg,
            show="●" if masked else "",
            bg="#0A1A2A", fg=_FG_WHITE,
            insertbackground=_FG_WHITE,
            font=_FONT_LOG,
            relief="flat",
        )
        entry.pack(padx=16, fill="x", ipady=4)
        entry.focus_set()

        def _ok(event=None) -> None:
            q.put(entry.get())
            dlg.destroy()

        entry.bind("<Return>", _ok)
        tk.Button(
            dlg, text="OK",
            command=_ok,
            bg=_BG_HDR, fg=_FG_WHITE,
            activebackground="#005AA0",
            relief="flat", cursor="hand2",
            font=("Segoe UI", 9, "bold"),
            padx=22, pady=4,
        ).pack(pady=10)

    # ── Log helpers ────────────────────────────────────────────────────────────

    def _append_log(self, line: str) -> None:
        """
        Classify the line by its assertion prefix, append it with the
        matching colour tag in the UI, and mirror it to the file logger.
        Must be called from the main thread.
        """
        sl = line.strip()
        if   sl.startswith("[PASS]"):                              tag = "pass"
        elif sl.startswith("[FAIL]") or sl.startswith("[ERROR]"): tag = "fail"
        elif sl.startswith("[WARN]") or sl.startswith("[!]"):     tag = "warn"
        elif sl.startswith("[*]"):                                 tag = "info"
        elif sl.startswith("[+]"):                                 tag = "ok"
        elif sl.startswith("─") or sl.startswith("  "):           tag = "hdr"
        else:                                                      tag = "white"

        # ── Mirror to file log with an appropriate level ──────────────────
        if tag == "pass":
            _file_logger.log(logging.INFO,    line)   # custom label kept in msg
        elif tag == "fail":
            _file_logger.error(line)
        elif tag == "warn":
            _file_logger.warning(line)
        else:
            _file_logger.info(line)

        self._log_txt.config(state="normal")
        self._log_txt.insert("end", line + "\n", tag)
        self._log_txt.config(state="disabled")
        self._log_txt.see("end")

    def _clear_log(self) -> None:
        self._log_txt.config(state="normal")
        self._log_txt.delete("1.0", "end")
        self._log_txt.config(state="disabled")

    def _log_info(self, msg: str) -> None:
        """Queue a direct log line (not via stdout) to the main thread."""
        self.after(0, lambda: self._append_log(msg))

    def _divider(self) -> None:
        self._log_info("─" * 64)

    # ── Step panel helpers ─────────────────────────────────────────────────────

    def _set_step(self, idx: int, state: str) -> None:
        """
        Update icon and label colour for step *idx*.
        Safe to call from any thread (deferred via after()).

        state : "idle" | "run" | "pass" | "fail"
        """
        _icon = {
            "idle": (_ICON_IDLE, _FG_GREY),
            "run":  (_ICON_RUN,  _FG_CYAN),
            "pass": (_ICON_PASS, _FG_GREEN),
            "fail": (_ICON_FAIL, _FG_RED),
        }
        _lbl_fg = {
            "idle": _FG_GREY,
            "run":  _FG_WHITE,
            "pass": _FG_WHITE,
            "fail": _FG_RED,
        }
        itxt, iclr = _icon.get(state, (_ICON_IDLE, _FG_GREY))
        lclr = _lbl_fg.get(state, _FG_GREY)

        def _update() -> None:
            self._step_icons[idx].config(text=itxt, fg=iclr)
            self._step_labels[idx].config(fg=lclr)
            # Log step transitions to the file logger.
            _file_logger.info("STEP | %s  →  %s", _STEPS[idx].strip(), state.upper())

        self.after(0, _update)

    def _reset_steps(self) -> None:
        for i in range(len(_STEPS)):
            self._set_step(i, "idle")

    # ── Result banner ──────────────────────────────────────────────────────────

    def _show_result(self, path: str) -> None:
        """Show the upload result banner with the full share path."""
        self._lbl_link.config(text=path)
        self._res_frame.pack(fill="x", side="bottom")

    def _hide_result(self) -> None:
        self._res_frame.pack_forget()
        self._upload_folder = None


# ─────────────────────────────────────────────────────────────────────────────
# Entry point
# ─────────────────────────────────────────────────────────────────────────────

def main() -> None:
    app = App()
    app.mainloop()


if __name__ == "__main__":
    main()
