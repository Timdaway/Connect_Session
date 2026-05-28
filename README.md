# Connect Session Tool — WLAN AutoConfig Event Log Analyzer

A Windows-based tool for analyzing Wi-Fi connection and disconnection events from the Windows Event Viewer. It exports raw WLAN-AutoConfig logs, parses and correlates events into sessions, computes KPI statistics, and generates professional Excel and HTML reports.

Available as both a **GUI desktop application** (Intel dark-blue themed, built with tkinter) and a **CLI script**.

---

## Features

- **Automated log export** from the Windows WLAN-AutoConfig Event Log (with UAC auto-elevation)
- **Event correlation** — matches connect (`8000→8001`) and disconnect (`8001→8003`) events into sessions
- **KPI aggregation** — connection success rate, average/min/max connect time, top 10 busiest hours, error breakdown by type
- **Excel report** (5 sheets + 4 charts): Summary, Session Detail, SSID Summary, Connection Failures, Charts
- **HTML report** (6 tabs + 4 interactive Chart.js charts): self-contained single file, no external assets required
- **WRT diagnostic dump** — CDE diagnostics collection always runs (Actions 2–6: dump, staging folder, file copies); after that a dialog asks **"Wanna Upload Analysis Report ?"** — answering **Yes** uploads to the corporate share and opens the HTML report, answering **No** skips the upload and opens the HTML report immediately
- **Credential management** via Windows Credential Manager (no hardcoded credentials)

---

## Architecture — 7-Step Pipeline

```
Windows Event Log (WLAN-AutoConfig/Operational)
        ↓  Step 1 — log_exporter.py
WLANAutoConfig.xml  (C:\Temp\)
        ↓  Step 2 — log_parser.py
Event list (dicts, sorted chronologically, UTC → local time)
        ↓  Step 3 — session_builder.py
Sessions + Failure Records
        ↓  Step 4 — summarizer.py
Summary KPI dict
        ↓  Steps 5 & 6 — excel_writer.py + html_writer.py
Excel workbook (5 sheets + charts) + HTML report (6 tabs + charts)
        ↓  Step 7 — WRT_Dump.py
CDE diagnostics + analysis files → staging folder (always)
        ↓  [Wanna Upload Analysis Report ?]  Yes / No
Yes → upload to network share + open HTML report
No  → open HTML report immediately (no upload)
```

---

## Module Descriptions

| File | Purpose |
|------|---------|
| `app_ui.py` | GUI entry point — tkinter window with Intel dark-blue theme, 7-step progress panel, color-coded log output, and upload result banner |
| `ExportWLANAutoConfig.py` | CLI entry point — same 7-step pipeline without UI wrapper |
| `config.py` | Central path constants (`LOG_PATH`, `OUTPUT_DIR`, `OUTPUT_EXCEL`, `OUTPUT_HTML`); creates output directory if missing |
| `event_definitions.py` | Maps Windows WLAN-AutoConfig event IDs to human-readable descriptions |
| `log_exporter.py` | Exports WLAN-AutoConfig event log to XML via `wevtutil`; auto-elevates if not Administrator |
| `log_parser.py` | Parses the XML file into structured event dicts; converts UTC timestamps to local time; extracts SSID, adapter, failure reason via regex |
| `session_builder.py` | Correlates individual events into connect/disconnect session cycles; handles orphan disconnects and failure events |
| `summarizer.py` | Pure aggregation function — computes global KPIs with no I/O side effects |
| `excel_writer.py` | Generates a 5-sheet Excel workbook with charts using `openpyxl` |
| `html_writer.py` | Generates a self-contained HTML report with 6 navigation tabs and interactive Chart.js charts |
| `WRT_Dump.py` | Collects WRT/CDE diagnostics, stages files, and uploads to a corporate network share |
| `helpers.py` | Shared utilities: `fmt_td()` for timedelta formatting, `header_style()` for Excel cells, HTML escaping helpers |

---

## Event ID Reference

| Event ID | Meaning |
|----------|---------|
| 8000 | Connection attempt started |
| 8001 | Connection succeeded |
| 8003 | Disconnected |
| 8002, 8004, 8015, 8020, 8021, 8027, 11006 | Connection failure (various reasons) |

---

## Output Files

| File | Location | Description |
|------|----------|-------------|
| `WLANAutoConfig.xml` | `C:\Temp\` | Raw event log export |
| `WLANAutoConfig_Analysis.xlsx` | `%USERPROFILE%\Documents\Connection_Analysis\` | 5-sheet Excel workbook with charts |
| `WLANAutoConfig_Analysis.html` | `%USERPROFILE%\Documents\Connection_Analysis\` | Self-contained HTML report |
| `ConnectSessionTool.log` | `C:\Temp\` | Mirrored UI log output (GUI mode only) |

---

## Requirements

- **OS**: Windows 10 / 11
- **Python**: 3.8+
- **Python packages**:
  - `openpyxl` — auto-installed if missing
  - `tkinter` — included with standard Python
- **Chart.js** — loaded from CDN in the HTML report (internet access required for charts)

---

## Usage

### GUI Mode

```bash
python app_ui.py
```

Click **Run Analysis** to execute all 7 steps. Progress is shown in the left panel; logs appear in the right panel with color-coded status indicators.

After Steps 1–6 complete, Step 7 always runs the WRT/CDE dump and copies files to a local staging folder. Once that finishes, a dialog appears:

> **Wanna Upload Analysis Report ?**
> - **Yes** — connects to the corporate share, uploads the staging folder, and auto-opens the HTML report in your browser.
> - **No** — skips the share upload and auto-opens the HTML report immediately.

### CLI Mode

```bash
python ExportWLANAutoConfig.py
```

Runs the same pipeline in the terminal. Administrator privileges are required (the script will auto-elevate via UAC if needed).

---

## Build — Standalone Executable

The project uses PyInstaller to produce a single `.exe` with no Python installation required.

**Using the build script (recommended):**

```powershell
.\build.ps1
```

This installs PyInstaller (using the Intel proxy if needed) and produces:

```
dist\ConnectSessionTool.exe
```

**Manual build:**

```bash
pyinstaller ConnectSessionTool.spec --clean
```

---

## GUI Theme Reference

| Element | Color |
|---------|-------|
| Background | `#0F1923` |
| Panels | `#162030` |
| Intel Blue (headers) | `#0071C5` |
| Running (cyan) | `#29B6F6` |
| Pass (green) | `#69F0AE` |
| Fail / Error (red) | `#FF5252` |
| Warning (orange) | `#FFB74D` |
| Section headers (gold) | `#FFD54F` |

---

## Key Design Notes

- **Auto-elevation**: Uses `ShellExecuteW` with `"runas"` verb — no manual admin prompt needed.
- **Credential security**: Corporate share credentials stored in Windows Credential Manager via `cmdkey`; never hardcoded. Stale credentials are automatically removed and the user is re-prompted.
- **UTC → Local conversion**: All event timestamps are converted from UTC to the DUT's local time zone for consistent reporting.
- **Pure aggregation**: `summarizer.py` has no I/O or side effects, making it independently testable.
- **Portable output**: Excel and HTML reports use only `openpyxl` (no COM/Excel installation required) and self-contained HTML, so reports can be opened on any machine.
