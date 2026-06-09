"""
config.py
---------
Central configuration: file paths and output directory setup.

All other modules import path constants from here instead of hardcoding them,
which means only this file needs to be edited when changing output locations.

Constants
---------
LOG_PATH     : Where wevtutil writes the raw event log (requires admin write access).
OUTPUT_DIR   : Folder under the current user's Documents where both output files go.
OUTPUT_EXCEL : Full path to the Excel workbook.
OUTPUT_HTML  : Full path to the self-contained HTML report.
"""

import os

# ---------------------------------------------------------------------------
# Raw event log
# Written by wevtutil (requires Administrator privileges to write to C:\).
# ---------------------------------------------------------------------------
LOG_PATH = r"C:\Temp\WLANAutoConfig.xml"

# ---------------------------------------------------------------------------
# Tool session log
# All GUI output lines, step transitions, and pipeline info are appended here
# during every run.  The file is created/rotated by app_ui._setup_file_logger().
# ---------------------------------------------------------------------------
TOOL_LOG_FILE = r"C:\Temp\ConnectSessionTool.log"

# ---------------------------------------------------------------------------
# Output folder: <current user>\Documents\Connection_Analysis
# Both the Excel workbook and the HTML report land here.
# os.path.expanduser("~") resolves to the currently logged-in user's home
# directory regardless of which user runs the script.
# ---------------------------------------------------------------------------
_DOCS_DIR    = os.path.join(os.path.expanduser("~"), "Documents")
OUTPUT_DIR   = os.path.join(_DOCS_DIR, "Connection_Analysis")
OUTPUT_EXCEL = os.path.join(OUTPUT_DIR, "WLANAutoConfig_Analysis.xlsx")
OUTPUT_HTML  = os.path.join(OUTPUT_DIR, "WLANAutoConfig_Analysis.html")


def ensure_output_dir() -> None:
    """
    Create OUTPUT_DIR (and any missing parent directories) if it does not
    already exist.  Safe to call multiple times – os.makedirs with
    exist_ok=True is idempotent.

    CJK path compatibility
    ~~~~~~~~~~~~~~~~~~~~~~
    os.path.expanduser("~") returns the full Unicode home-directory path even
    when the Windows username contains Chinese, Japanese or Korean characters
    (e.g. C:\\Users\\王小明\\Documents\\Connection_Analysis).  os.makedirs
    calls the Windows CreateDirectoryW (Unicode) API internally, so CJK
    directory names are created and accessed without any special handling.
    All output paths (OUTPUT_EXCEL, OUTPUT_HTML) are passed downstream to
    openpyxl and to open(..., encoding="utf-8"), both of which are
    Unicode-safe on Windows.
    """
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    print(f"[*] Output folder: {OUTPUT_DIR}")
