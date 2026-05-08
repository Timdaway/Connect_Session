"""
ExportWLANAutoConfig.py
-----------------------
Command-line entry point for the WLAN AutoConfig Event Log Analyzer.

For the graphical (GUI) version run:
  python app_ui.py

Both entry points execute the same pipeline; app_ui.py wraps it with a
tkinter dark-blue UI that shows live step progress, colour-coded log output,
and a clickable share-folder link after upload completes.

Run this script as Administrator (it will auto-elevate via UAC if needed).

Output files (written to <current user>\\Documents\\Connection_Analysis\\):
  WLANAutoConfig_Analysis.xlsx  – Excel workbook with 5 analysis sheets
  WLANAutoConfig_Analysis.html  – Self-contained HTML report with Chart.js

Execution steps
~~~~~~~~~~~~~~~
  Step 1  – Export the live WLAN-AutoConfig event log (log_exporter.py)
  Step 2  – Parse the exported XML log into structured event dicts (log_parser.py)
  Step 3  – Correlate events into session / failure records (session_builder.py)
  Step 4  – Compute global KPI statistics (summarizer.py)
  Step 5  – Write Excel workbook with 5 sheets + charts (excel_writer.py)
  Step 6  – Write self-contained HTML report with 6 tabs (html_writer.py)
  Step 7  – WRT dump & upload to Timdaway_Upload share (WRT_Dump.py)
             Action 1 : open Command Prompt as Administrator → C:\Program Files\Intel\WRT2
             Action 2 : run  cde dump_collect
             Action 3 : wait 10 s → run  cde generate_report
             Action 4 : create local staging folder at C:\Temp\<SystemName>_<YYYYMMDD_HHMMSS>
             Action 5 : copy latest WRT zip from C:\OSData\SystemData\Temp\WRT2G\Reports
             Action 6 : copy WLANAutoConfig.xml, Excel workbook, and HTML report
             Action 7 : connect to \\ger.corp.intel.com\ec\proj\ha\ICG\WIFI\Timdaway_Upload
             Action 8 : upload staging folder to share

Module layout
~~~~~~~~~~~~~
  app_ui.py            – GUI entry point (tkinter, dark Intel theme)
  ExportWLANAutoConfig.py – CLI entry point (this file)
  config.py            – File paths and output directory helpers
  event_definitions.py – WLAN-AutoConfig event IDs and failure descriptions
  log_exporter.py      – Step 1: dump event log via wevtutil (requires admin)
  log_parser.py        – Step 2: parse RenderedXml into structured event dicts
  session_builder.py   – Step 3: correlate events into session/failure records
  summarizer.py        – Step 4: compute global KPI statistics (pure function)
  excel_writer.py      – Step 5: write Excel workbook (5 sheets + charts)
  html_writer.py       – Step 6: write self-contained HTML report (6 tabs)
  WRT_Dump.py          – Step 7: CDE dump, report generation, and share upload
  helpers.py           – Shared utilities: fmt_td, header_style, _esc, _ts
"""

from config          import ensure_output_dir, LOG_PATH, OUTPUT_DIR, OUTPUT_EXCEL, OUTPUT_HTML
from log_exporter    import export_event_log
from log_parser      import parse_log
from session_builder import build_sessions
from summarizer      import build_summary
from excel_writer    import write_excel
from html_writer     import write_html
from WRT_Dump        import (
    _run_cde_commands,
    _create_local_folder,
    _copy_wrt_zip,
    _copy_file,
    _connect_share,
    _upload_folder_to_share,
)


def main() -> None:
    """
    Orchestrate all analysis steps in sequence:
      1. Create the output folder (idempotent).
      2. Export the live WLAN-AutoConfig event log from Windows Event Viewer.
      3. Parse the exported text log into structured event dicts.
      4. Correlate events into session records and failure records.
      5. Compute global KPI statistics.
      6. Write the Excel workbook.
      7. Write the HTML report.
      8. WRT dump & upload (Step 7 in WRT_Dump.py):
           - Run 'cde dump_collect' then 'cde generate_report'
           - Connect to Timdaway_Upload share
           - Create DUT upload folder
           - Upload latest WRT zip, WLANAutoConfig.txt, Excel, and HTML
    """
    # Step 1 – Ensure the output directory exists before anything is written.
    ensure_output_dir()

    # Step 2 – Export the raw event log (will auto-elevate if not admin).
    export_event_log()

    # Step 3 – Parse the text log into a list of event dicts.
    events = parse_log(LOG_PATH)
    if not events:
        print("[!] No relevant events found in the log. Exiting.")
        return

    # Step 4 – Correlate events into sessions and failure records.
    sessions, failure_records = build_sessions(events)

    # Step 5 – Aggregate into a global KPI summary dict (no I/O).
    summary = build_summary(sessions, failure_records)

    # Step 6 – Write the Excel workbook.
    write_excel(sessions, failure_records, summary, OUTPUT_EXCEL)

    # Step 7 – Write the self-contained HTML report.
    write_html(sessions, failure_records, summary, OUTPUT_HTML)

    print(f"\n[Done] Output folder: {OUTPUT_DIR}")
    print(f"       Excel : {OUTPUT_EXCEL}")
    print(f"       HTML  : {OUTPUT_HTML}")

    # Step 8 – WRT dump & upload (WRT_Dump.py Actions 2–8)
    print("\n[*] Step 8 – Starting WRT dump and upload ...")
    _run_cde_commands()

    # Action 4 – create local staging folder at C:\Temp
    local_folder = _create_local_folder()
    if local_folder is None:
        print("[WARN] Skipping uploads – could not create local staging folder.")
        return

    # Action 5 – copy latest WRT zip to local staging folder
    _copy_wrt_zip(local_folder)

    # Action 6 – copy WLANAutoConfig.txt, Excel, HTML to local staging folder
    _copy_file(LOG_PATH,     "WLANAutoConfig.txt", local_folder)
    _copy_file(OUTPUT_EXCEL, "excel",              local_folder)
    _copy_file(OUTPUT_HTML,  "html",               local_folder)

    # Action 7 – connect to Timdaway_Upload share (with credential retry)
    if not _connect_share():
        print("[WARN] Skipping upload – could not connect to Timdaway_Upload share.")
        return

    # Action 8 – copy entire local staging folder to share
    _upload_folder_to_share(local_folder)
    print("\n[*] Step 8 complete – all uploads finished.")


if __name__ == "__main__":
    main()
