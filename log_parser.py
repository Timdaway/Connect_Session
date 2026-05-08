"""
log_parser.py
-------------
Step 2 – Parse the wevtutil /f:RenderedXml output into structured event dicts.

The parser handles the following event IDs:
  8000  – Connection attempt started
  8001  – Connection successful
  8003  – Disconnected
  8002, 8004, 8015, 8020, 8021, 8027, 11006  – Failure / error events

Parse strategy
~~~~~~~~~~~~~~
wevtutil /f:RenderedXml writes one <Event> element per event with no enclosing
root element.  parse_log() wraps the file content in a synthetic <Events> root
so that xml.etree.ElementTree can parse the whole document in one pass.

Each <Event> has:
  <System>        – EventID, TimeCreated/@SystemTime, Computer, etc.
  <EventData>     – raw key/value pairs (Data elements)
  <RenderingInfo> – fully rendered <Message> text (used for regex extraction)

EventID and TimeCreated come directly from the XML structure.  SSID, adapter,
failure reason, and reason code are extracted from the rendered Message text
using compiled regex patterns.

Timestamp handling
~~~~~~~~~~~~~~~~~~
  TimeCreated/@SystemTime is always stored in UTC by the Windows Event Log
  subsystem (ISO-8601 with a trailing 'Z').  parse_log() converts every
  parsed datetime to the DUT's local wall-clock time so that all timestamps
  shown in the Excel report and HTML report match what the user sees in Event
  Viewer on the DUT.  The conversion uses Python's stdlib only (no pytz /
  zoneinfo required): datetime.replace(tzinfo=timezone.utc).astimezone()
  asks the OS for the correct local offset including DST.

Returned event dict keys
~~~~~~~~~~~~~~~~~~~~~~~~
  event_id       : int
  timestamp      : datetime | None   (DUT local time, naive)
  raw_date_str   : str               (formatted local time: YYYY-MM-DD HH:MM:SS ±HHMM)
  description    : str               (first non-blank line of the rendered Message)
  computer       : str               ("Unknown" if not found)
  ssid           : str               ("Unknown" if not found in Message)
  adapter        : str               ("Unknown" if not found in Message)
  failure_reason : str               (empty string if not present)
  reason_code    : str               (empty string if not present)
  raw            : str               (full rendered Message text – useful for debugging)
"""

import re
import xml.etree.ElementTree as ET
from datetime import datetime, timezone

from event_definitions import FAILURE_EVENT_IDS


# ---------------------------------------------------------------------------
# XML namespace
# ---------------------------------------------------------------------------
# Every element in wevtutil RenderedXml output lives in this namespace.
_NS = "http://schemas.microsoft.com/win/2004/08/events/event"


# ---------------------------------------------------------------------------
# Compiled regular expressions  (applied to the rendered Message text)
# ---------------------------------------------------------------------------

RE_SSID = re.compile(
    r"(?:SSID|Network SSID|Wireless Network SSID|ProfileName)\s*[:\s]+([^\r\n]+)",
    re.IGNORECASE,
)

RE_ADAPTER = re.compile(
    r"(?:Interface Name|Interface GUID|Network Adapter)\s*[:\s]+([^\r\n]+)",
    re.IGNORECASE,
)

RE_FAILURE_REASON = re.compile(
    r"(?:Failure Reason|Failure reason|Reason|Local Reason Code)\s*[:\s]+([^\r\n]+)",
    re.IGNORECASE,
)

RE_REASON_CODE = re.compile(
    r"(?:Reason Code|Error Code|Status Code|Result Code)\s*[:\s]+(0x[0-9A-Fa-f]+|\d+)",
    re.IGNORECASE,
)

# Combined set of all event IDs we process.
_TARGET_IDS: set[int] = {8000, 8001, 8003} | FAILURE_EVENT_IDS


# ---------------------------------------------------------------------------
# UTC → DUT local time conversion
# ---------------------------------------------------------------------------

def _utc_to_local(utc_dt: datetime) -> datetime:
    """
    Convert a naive UTC datetime to the DUT's local wall-clock time.

    Uses stdlib only: attaches UTC timezone info, then calls astimezone()
    so the OS applies the correct local offset (including DST).  The result
    is returned as a naive datetime (tzinfo stripped) so the rest of the
    pipeline can do plain arithmetic without timezone-aware objects.
    """
    return utc_dt.replace(tzinfo=timezone.utc).astimezone().replace(tzinfo=None)


# ---------------------------------------------------------------------------
# Timestamp parsing
# ---------------------------------------------------------------------------
# wevtutil TimeCreated/@SystemTime uses ISO-8601 with up to 7 fractional
# digits (e.g. "2026-04-22T10:30:00.1234567Z").  Python's %f only handles 6,
# so we truncate the fractional part to 6 digits before parsing.

_TS_FORMATS = (
    "%Y-%m-%dT%H:%M:%S.%fZ",  # "2026-04-22T10:30:00.123456Z"
    "%Y-%m-%dT%H:%M:%SZ",     # "2026-04-22T10:30:00Z"
    "%Y-%m-%dT%H:%M:%S.%f",   # without trailing Z
    "%Y-%m-%dT%H:%M:%S",      # without trailing Z and fractions
)


def parse_timestamp(raw: str) -> datetime | None:
    """
    Parse *raw* (wevtutil TimeCreated/@SystemTime) into a datetime.

    Handles up to 7 fractional-second digits by truncating to 6 before
    passing to strptime.  Returns None if no format matched.
    """
    raw = raw.strip()
    # Truncate fractional seconds > 6 digits.
    if "." in raw:
        dot = raw.index(".")
        frac_start = dot + 1
        frac_end = frac_start
        while frac_end < len(raw) and raw[frac_end].isdigit():
            frac_end += 1
        frac = raw[frac_start:frac_end]
        if len(frac) > 6:
            raw = raw[:frac_start] + frac[:6] + raw[frac_end:]

    for fmt in _TS_FORMATS:
        try:
            return datetime.strptime(raw, fmt)
        except ValueError:
            continue
    return None


# ---------------------------------------------------------------------------
# XML helper
# ---------------------------------------------------------------------------

def _find_text(parent: ET.Element, tag: str) -> str:
    """Return stripped text of the first child named *tag* in _NS, or ''."""
    child = parent.find(f"{{{_NS}}}{tag}")
    return child.text.strip() if child is not None and child.text else ""


# ---------------------------------------------------------------------------
# Main parser
# ---------------------------------------------------------------------------

def parse_log(log_path: str) -> list[dict]:
    """
    Read the wevtutil /f:RenderedXml log at *log_path* and return a
    chronologically sorted list of event dicts for every event in _TARGET_IDS.

    Steps
    -----
    1. Read the file and wrap the content in a synthetic <Events> root so
       ElementTree can parse the whole document.
    2. For each <Event>: read EventID from <System><EventID> (fast skip if
       not in _TARGET_IDS); read TimeCreated/@SystemTime and <Computer>.
    3. Extract the rendered message from <RenderingInfo><Message>; fall back
       to assembling key: value lines from <EventData><Data> nodes.
    4. Apply regex patterns to the message to extract SSID, adapter,
       failure reason, and reason code.
    5. Sort the resulting list chronologically.

    Parameters
    ----------
    log_path : str
        Path to the wevtutil /f:RenderedXml output file (.xml).

    Returns
    -------
    list[dict]
        Chronologically sorted list of event dicts.
    """
    events: list[dict] = []

    # The exporter writes a valid XML file with an <Events> root element and
    # an XML declaration.  Use ET.parse() so the declaration is handled
    # correctly and we avoid re-wrapping an already-rooted document.
    try:
        tree = ET.parse(log_path)
        root = tree.getroot()
    except ET.ParseError as exc:
        print(f"[ERROR] Failed to parse XML log: {exc}")
        return events

    for event in root.findall(f"{{{_NS}}}Event"):
        sys_elem = event.find(f"{{{_NS}}}System")
        if sys_elem is None:
            continue

        # ── EventID ──────────────────────────────────────────────────────
        eid_str = _find_text(sys_elem, "EventID")
        if not eid_str:
            continue
        try:
            event_id = int(eid_str)
        except ValueError:
            continue
        if event_id not in _TARGET_IDS:
            continue

        # ── Timestamp ────────────────────────────────────────────────────
        tc_elem = sys_elem.find(f"{{{_NS}}}TimeCreated")
        raw_date_str = tc_elem.get("SystemTime", "") if tc_elem is not None else ""
        ts = parse_timestamp(raw_date_str) if raw_date_str else None

        # Convert UTC → DUT local time and reformat raw_date_str for display.
        if ts is not None:
            ts = _utc_to_local(ts)
            # Build a human-readable local-time string with UTC offset indicator,
            # e.g. "2026-04-22 18:30:00 +0800"  (matches what Event Viewer shows).
            local_aware = datetime.now(timezone.utc).astimezone()
            utc_offset  = local_aware.strftime("%z")          # e.g. "+0800"
            raw_date_str = ts.strftime("%Y-%m-%d %H:%M:%S") + f" {utc_offset}"

        # ── Computer ─────────────────────────────────────────────────────
        computer = _find_text(sys_elem, "Computer") or "Unknown"

        # ── Rendered message (preferred) ─────────────────────────────────
        message = ""
        ri = event.find(f"{{{_NS}}}RenderingInfo")
        if ri is not None:
            msg_elem = ri.find(f"{{{_NS}}}Message")
            if msg_elem is not None and msg_elem.text:
                message = msg_elem.text.strip()

        # Fallback: assemble from <EventData><Data> key/value pairs.
        if not message:
            ed = event.find(f"{{{_NS}}}EventData")
            if ed is not None:
                parts = [
                    f"{d.get('Name', '')}: {d.text or ''}"
                    for d in ed.findall(f"{{{_NS}}}Data")
                ]
                message = "\r\n".join(parts)

        # ── Description = first non-blank line of Message ─────────────────
        description = ""
        for line in message.splitlines():
            line = line.strip()
            if line:
                description = line
                break

        # ── Regex extraction from Message ─────────────────────────────────
        m_ssid = RE_SSID.search(message)
        m_adp  = RE_ADAPTER.search(message)
        m_fail = RE_FAILURE_REASON.search(message)
        m_code = RE_REASON_CODE.search(message)

        events.append({
            "event_id":       event_id,
            "timestamp":      ts,
            "raw_date_str":   raw_date_str,
            "description":    description,
            "computer":       computer,
            "ssid":           m_ssid.group(1).strip() if m_ssid else "Unknown",
            "adapter":        m_adp.group(1).strip()  if m_adp  else "Unknown",
            "failure_reason": m_fail.group(1).strip() if m_fail else "",
            "reason_code":    m_code.group(1).strip() if m_code else "",
            "raw":            message,
        })

    # Sort chronologically; events with no parseable timestamp sort to front.
    events.sort(key=lambda e: (e["timestamp"] or datetime.min))

    normal   = sum(1 for e in events if e["event_id"] in (8000, 8001, 8003))
    failures = sum(1 for e in events if e["event_id"] in FAILURE_EVENT_IDS)
    print(
        f"[+] Parsed {normal} normal events (8000/8001/8003) "
        f"and {failures} failure events."
    )
    return events

