"""
helpers.py
----------
Shared utility functions and constants used by both the Excel writer and the
HTML writer.  Keeping them here avoids duplication and ensures consistent
formatting across both output formats.

Contents
--------
fmt_td()       – Convert a timedelta (or None) to an HH:MM:SS string.
header_style() – Apply bold white-text / coloured-fill styling to an openpyxl Cell.
THIN / BORDER  – Reusable openpyxl border objects for neat grid lines.
_esc()         – HTML-safe entity escaping for text embedded in HTML.
_ts()          – Format a datetime (or other value) as a string for HTML cells.
"""

from datetime import datetime, timedelta

# openpyxl is an optional dependency; the try/except block installs it
# automatically on the first run so the user doesn't need to pre-install it.
try:
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
except ImportError:
    import subprocess
    import sys
    print("Installing required package: openpyxl ...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", "openpyxl"])
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side


# ---------------------------------------------------------------------------
# Timedelta formatting
# ---------------------------------------------------------------------------

def fmt_td(td: timedelta | None) -> str:
    """
    Convert *td* to a compact HH:MM:SS string suitable for a spreadsheet cell
    or an HTML table cell.

    Parameters
    ----------
    td : timedelta or None
        The duration to format.  Pass None for "no data" (returns "").

    Returns
    -------
    str
        e.g. "00:00:03", "01:24:10", "-00:00:05" for a negative interval.
        Empty string "" when *td* is None.
    """
    if td is None:
        return ""
    total  = int(td.total_seconds())
    h, rem = divmod(abs(total), 3600)
    m, s   = divmod(rem, 60)
    sign   = "-" if total < 0 else ""
    return f"{sign}{h:02d}:{m:02d}:{s:02d}"


# ---------------------------------------------------------------------------
# Excel cell styling
# ---------------------------------------------------------------------------

def header_style(cell, bg: str = "2E75B6") -> None:
    """
    Apply the standard header style used throughout the workbook to *cell*:
      • Bold white text
      • Solid fill with the provided background colour (default Intel-blue)
      • Centred, with word-wrap enabled for multi-line headers

    Parameters
    ----------
    cell : openpyxl.cell.Cell
        The cell to style.
    bg   : str
        Six-character hex colour code WITHOUT the leading '#' (e.g. "2E75B6").
    """
    cell.font      = Font(bold=True, color="FFFFFF")
    cell.fill      = PatternFill("solid", fgColor=bg)
    cell.alignment = Alignment(
        horizontal="center", vertical="center", wrap_text=True
    )


# Single thin border side reused for all data-cell borders in the workbook.
THIN   = Side(style="thin")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


# ---------------------------------------------------------------------------
# HTML helpers
# ---------------------------------------------------------------------------

def _esc(text) -> str:
    """
    Escape the five HTML special characters in *text* so it is safe to embed
    directly inside HTML attribute values or element content.

    Handles non-string inputs by calling str() first.
    """
    return (
        str(text)
        .replace("&",  "&amp;")
        .replace("<",  "&lt;")
        .replace(">",  "&gt;")
        .replace('"',  "&quot;")
        .replace("'",  "&#39;")
    )


def _ts(val) -> str:
    """
    Return a display string for a value placed inside an HTML <td>.

    datetime objects are rendered as "YYYY-MM-DD HH:MM:SS".
    Everything else is passed through _esc() to ensure safety.
    None / falsy values become an empty string.
    """
    if isinstance(val, datetime):
        return val.strftime("%Y-%m-%d %H:%M:%S")
    return _esc(val) if val else ""
