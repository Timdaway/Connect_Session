"""
log_exporter.py
---------------
Step 1 – Export the Windows WLAN-AutoConfig operational event log to an XML
file using the built-in 'wevtutil' command-line utility.

The output file (LOG_PATH, default C:\\Temp\\WLANAutoConfig.xml) is written in
a well-formed, human-readable XML format:
  • wevtutil is called with /f:RenderedXml, which emits one <Event> element
    per event with fully-rendered message text inside <RenderingInfo><Message>.
  • The raw output (no enclosing root, no indentation) is then post-processed:
      1. Wrapped in a single <Events> root element so the file is valid XML.
      2. Pretty-printed with ET.indent() (Python 3.9+) so every element and
         attribute is indented by two spaces per nesting level.
      3. Written with an XML declaration header:
           <?xml version='1.0' encoding='utf-8'?>
  • The result is a properly structured, columnar XML file that opens cleanly
    in any text editor or XML viewer (Notepad++, VS Code, browser, etc.).

Column / row layout of the formatted output
~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
  <Events>                                    ← root (one per file)
    <Event>                                   ← one per log event
      <System>                                ← structured metadata
        <Provider Name="..." Guid="..."/>
        <EventID>8001</EventID>
        <TimeCreated SystemTime="2026-04-22T..."/>
        <Computer>HOSTNAME</Computer>
        ...
      </System>
      <EventData>                             ← raw key/value pairs
        <Data Name="InterfaceName">...</Data>
        ...
      </EventData>
      <RenderingInfo Culture="en-US">         ← rendered, human-readable text
        <Message>
          WLAN AutoConfig service has ...
        </Message>
      </RenderingInfo>
    </Event>
    ...
  </Events>

Elevation requirement
~~~~~~~~~~~~~~~~~~~~~
Writing to C:\Temp requires Administrator privileges.  If the current process
is NOT already elevated, export_event_log() uses ShellExecuteW with the
"runas" verb to relaunch the whole script with a UAC prompt.  The non-elevated
parent exits immediately so Windows only shows one console window.
CJK path compatibility
~~~~~~~~~~~~~~~~~~~~~~
The project folder or the script path (sys.argv[0]) may contain Chinese,
Japanese or Korean characters.  The elevation re-launch passes the script
path to ctypes.windll.shell32.ShellExecuteW, which is the Wide (Unicode)
Win32 API variant and therefore accepts full Unicode paths transparently.

wevtutil output is decoded with encoding="utf-8" and errors="replace" so
that any system messages written in CJK characters (e.g. on a Chinese
Windows installation) are captured as Unicode and substituted with "?" for
undecodable bytes rather than raising a UnicodeDecodeError.  The exported
XML is then written with encoding="utf-8" via ET.write() / open(), both of
which handle CJK content in event data (SSID names, computer names, etc.)
correctly."""

import ctypes
import os
import subprocess
import sys
import xml.etree.ElementTree as ET

from config import LOG_PATH


# ---------------------------------------------------------------------------
# Elevation check
# ---------------------------------------------------------------------------

def is_admin() -> bool:
    """
    Return True if the current process is running with Administrator privileges.

    Uses the Windows shell32 IsUserAnAdmin() API.  Returns False on any error
    (e.g. if called on a non-Windows platform, though this script is
    Windows-only by design).
    """
    try:
        return bool(ctypes.windll.shell32.IsUserAnAdmin())
    except Exception:
        return False


# ---------------------------------------------------------------------------
# Log export
# ---------------------------------------------------------------------------

def export_event_log() -> None:
    """
    Dump the Microsoft-Windows-WLAN-AutoConfig/Operational channel to LOG_PATH
    using wevtutil in RenderedXml (/f:RenderedXml) format, then post-process
    the raw output into a properly indented, valid XML file.

    Post-processing steps
    ---------------------
    1. Wrap the raw wevtutil output (a sequence of <Event> elements with no
       enclosing root) in a synthetic <Events> root so the file is valid XML.
    2. Call ET.indent() to add two-space indentation at every nesting level,
       producing human-readable columns and rows.
    3. Write the result with an XML declaration header to LOG_PATH.

    If parsing fails (e.g. wevtutil returned malformed XML) the raw output is
    written as-is so the log is never silently lost.

    Elevation handling
    ------------------
    If the process is not elevated the function relaunches the entire script
    with the 'runas' ShellExecuteW verb (which shows a UAC consent dialog),
    then exits the current non-elevated process.  Execution continues from
    main() in the new elevated process.

    If ShellExecuteW returns a value <= 32 the elevation request failed
    (user denied UAC or an OS error occurred); the script exits with an error
    message asking the user to rerun manually as Administrator.

    wevtutil parameters used
    ------------------------
    qe              – Query Events
    /f:RenderedXml  – Output format: XML with fully-rendered message text
                      (valid wevtutil formats: text | xml | RenderedXml).
    """
    if not is_admin():
        print("[!] Not running as Administrator.")
        print("    Re-launching with elevation – please accept the UAC prompt.")

        # sys.argv[0] is the entry-point script; os.path.abspath resolves it
        # correctly even when the module is imported rather than run directly.
        script = os.path.abspath(sys.argv[0])

        ret = ctypes.windll.shell32.ShellExecuteW(
            None,           # hwnd      – no parent window
            "runas",        # lpVerb    – request elevation
            sys.executable, # lpFile    – python.exe
            f'"{script}"',  # lpParameters – the script path (quoted for spaces)
            None,           # lpDirectory  – inherit working directory
            1,              # nShowCmd     – SW_SHOWNORMAL (show normal window)
        )

        if ret <= 32:
            # ShellExecuteW returns a value > 32 on success; ≤ 32 means an
            # OS-level error (e.g. access denied, file not found, etc.).
            print(
                "[ERROR] Elevation failed. "
                "Please run this script as Administrator manually."
            )
            sys.exit(1)

        # The elevated child process has been spawned; exit the parent so
        # the user only sees one console window.
        sys.exit(0)

    # ── Build the wevtutil command ────────────────────────────────────────
    # /f:RenderedXml – structured XML including the rendered event message.
    # Output is written to C:\Temp\WLANAutoConfig.xml (LOG_PATH from config.py).
    # No date filter is applied: we export the full available log history.
    cmd = (
        'wevtutil qe "Microsoft-Windows-WLAN-AutoConfig/Operational" '
        '/f:RenderedXml'
    )

    print(f"[*] Exporting WLAN-AutoConfig log to: {LOG_PATH}")
    try:
        result = subprocess.run(
            cmd,
            shell=True,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",   # Replace any undecodable bytes instead of crashing
        )

        if result.returncode != 0 and result.stderr:
            print(f"[WARN] wevtutil stderr: {result.stderr.strip()}")

        # ── Post-process: wrap in root + pretty-print ────────────────────────
        # wevtutil emits one <Event> per line with no enclosing root element
        # and no indentation.  We wrap the whole output in <Events> so the
        # file is valid XML, then call ET.indent() for human-readable layout.
        raw_xml = result.stdout.strip()
        try:
            root = ET.fromstring(f"<Events>{raw_xml}</Events>")
            ET.indent(root, space="  ")   # two-space indent per nesting level
            tree = ET.ElementTree(root)
            # Ensure C:\Temp exists before writing.
            os.makedirs(os.path.dirname(LOG_PATH), exist_ok=True)
            tree.write(
                LOG_PATH,
                encoding="utf-8",
                xml_declaration=True,   # writes <?xml version='1.0' encoding='utf-8'?>
            )
            print("[+] XML pretty-printed and wrapped in <Events> root.")
        except ET.ParseError as xml_err:
            # Fallback: write the raw output so the log is never silently lost.
            print(f"[WARN] XML parse error during pretty-print: {xml_err}")
            print("[WARN] Writing raw wevtutil output as fallback.")
            os.makedirs(os.path.dirname(LOG_PATH), exist_ok=True)
            with open(LOG_PATH, "w", encoding="utf-8") as fh:
                fh.write(result.stdout)

        print(f"[+] Log exported successfully ({os.path.getsize(LOG_PATH):,} bytes).")

    except Exception as exc:
        print(f"[ERROR] Failed to export log: {exc}")
        sys.exit(1)
