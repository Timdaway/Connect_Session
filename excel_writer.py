"""
excel_writer.py
---------------
Step 5 – Write results to a multi-sheet Excel workbook.

The workbook contains five sheets:
  1. Overall Summary    – Global KPIs, error breakdown, top 10 busiest hours
  2. Session Detail     – One row per connect/disconnect cycle (colour-coded)
  3. SSID Summary       – Per-SSID connect/disconnect/stay statistics
  4. Connection Failures– Every failure event that followed an Event 8000
  5. Charts             – Bar chart, doughnut chart, and timeline bar chart (openpyxl)

All formatting uses openpyxl only (no COM / win32com dependency) so the output
is portable to any machine with Python and openpyxl installed.
"""

from collections import defaultdict
from datetime import datetime, timedelta

# ── openpyxl imports with auto-install fallback ─────────────────────────────
try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.chart import BarChart, PieChart, Reference
    from openpyxl.chart.series import DataPoint   # noqa: F401 (kept for completeness)
    from openpyxl.utils import get_column_letter
except ImportError:
    import subprocess
    import sys
    print("Installing required package: openpyxl ...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", "openpyxl"])
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.chart import BarChart, PieChart, Reference

from event_definitions import FAILURE_EVENT_DESCRIPTIONS
from helpers import fmt_td, header_style, BORDER


# ---------------------------------------------------------------------------
# Internal helpers
# ---------------------------------------------------------------------------

def _cell_border_center(cell, value, dt_fmt: str = "YYYY-MM-DD HH:MM:SS"):
    """
    Write *value* to *cell*, apply the standard border, and centre-align it.
    If *value* is a datetime apply the Excel number format for it.
    """
    cell.value     = value
    cell.border    = BORDER
    cell.alignment = Alignment(horizontal="center", vertical="center")
    if isinstance(value, datetime):
        cell.number_format = dt_fmt


# ---------------------------------------------------------------------------
# Main writer
# ---------------------------------------------------------------------------

def write_excel(
    sessions:        list[dict],
    failure_records: list[dict],
    summary:         dict,
    output_path:     str,
) -> None:
    """
    Build a five-sheet Excel workbook from the analysis data and save it to
    *output_path*.

    Parameters
    ----------
    sessions        : list[dict]  – Session records from session_builder.
    failure_records : list[dict]  – Failure records from session_builder.
    summary         : dict        – KPI summary from summarizer.
    output_path     : str         – Full file path for the saved workbook.
    """
    # ── Precompute "Roaming" sessions (used by Sheet 1 KPIs and Sheet 2 detail) ──
    # A session is flagged as roaming when it targets the same SSID as the
    # immediately preceding session AND its Event 8000 fires within 20 minutes
    # of the preceding session's Event 8000.
    _roaming_indices: set[int] = set()
    for _ri in range(1, len(sessions)):
        _prev, _cur = sessions[_ri - 1], sessions[_ri]
        if (
            _cur.get("ssid") and _prev.get("ssid")
            and _cur["ssid"] == _prev["ssid"]
            and _prev.get("event_8000_ts")
            and _cur.get("event_8000_ts")
            and 0 <= (_cur["event_8000_ts"] - _prev["event_8000_ts"]).total_seconds() <= 1200
        ):
            _roaming_indices.add(_ri)

    # Avg Roaming Connection Interval: averages conn_success_interval only for
    # sessions flagged as Roaming Success (same SSID, ≤ 20 min gap).
    # Avg Connection Success Interval (8000→8001) uses ALL sessions.
    _roaming_conn_secs = [
        sessions[_ri]["conn_success_interval"].total_seconds()
        for _ri in _roaming_indices
        if sessions[_ri]["conn_success_interval"] is not None
    ]
    _avg_roaming_conn = (
        timedelta(seconds=sum(_roaming_conn_secs) / len(_roaming_conn_secs))
        if _roaming_conn_secs else None
    )

    wb = openpyxl.Workbook()

    # ════════════════════════════════════════════════════════════════════════
    # Sheet 1 : Overall Summary
    # Divided into three colour-coded sections:
    #   • Global KPIs         (blue header)
    #   • Error Event Breakdown (red header)
    #   • Top 10 Busiest Hours (green header)
    # ════════════════════════════════════════════════════════════════════════
    ws_ov = wb.active
    ws_ov.title = "Overall Summary"

    # Column widths: Metric label, Value, and four extra columns for the
    # "Top 10 Busiest Hours" section which uses 6 columns.
    for _let, _w in zip("ABCDEF", [40, 55, 12, 16, 16, 12]):
        ws_ov.column_dimensions[_let].width = _w

    def _section_heading(row: int, label: str, bg: str, ncols: int = 2):
        """Merge cells and write a coloured section heading row."""
        ws_ov.merge_cells(
            start_row=row, start_column=1, end_row=row, end_column=ncols
        )
        c = ws_ov.cell(row=row, column=1, value=label)
        c.font      = Font(bold=True, color="FFFFFF", size=11)
        c.fill      = PatternFill("solid", fgColor=bg)
        c.alignment = Alignment(horizontal="left", vertical="center")
        ws_ov.row_dimensions[row].height = 22

    def _kv_row(row: int, metric: str, value: str, alt: bool = False):
        """Write a two-cell key/value row with alternating-row shading."""
        _bg = "EEF3FA" if alt else "FFFFFF"
        c1  = ws_ov.cell(row=row, column=1, value=metric)
        c2  = ws_ov.cell(row=row, column=2, value=value)
        for cx in (c1, c2):
            cx.border    = BORDER
            cx.fill      = PatternFill("solid", fgColor=_bg)
            cx.alignment = Alignment(horizontal="left", vertical="center")
        c1.font = Font(bold=True)
        ws_ov.row_dimensions[row].height = 18

    # ── Title banner spanning all six columns ────────────────────────────────
    ws_ov.merge_cells("A1:F1")
    _tc = ws_ov.cell(row=1, column=1, value="WLAN AutoConfig \u2013 Overall Summary")
    _tc.font      = Font(bold=True, color="FFFFFF", size=13)
    _tc.fill      = PatternFill("solid", fgColor="1F3864")
    _tc.alignment = Alignment(horizontal="center", vertical="center")
    ws_ov.row_dimensions[1].height = 28

    _r = 3   # Current row pointer (starts at 3 to leave a blank spacer row)

    # ── Section A: Global KPIs ───────────────────────────────────────────────
    _section_heading(_r, "Global KPIs", "2E75B6", ncols=2)
    _r += 1
    _kv_pairs = [
        ("Network Adapter",                                ", ".join(summary["network_adapters"]) or "N/A"),
        ("Local MAC Address",                              summary["local_mac_address"]),
        ("Total Connection Attempts  (Event 8000)",        str(summary["total_attempts"])),
        ("Total Successful Connections  (Event 8001)",     str(summary["total_connects"])),
        ("Total Disconnections  (Event 8003)",             str(summary["total_disconnects"])),
        ("Total Error / Failure Events",                   str(summary["total_errors"])),
        ("New Connection Events  (SSID switch on 8000)",   str(summary["total_new_connections"])),
        ("Unique SSIDs",                                   str(summary["unique_ssids"])),
        ("Avg Connection Success Interval  (8000\u21928001)", fmt_td(summary["avg_conn_interval"])),
        ("Avg Roaming Connection Interval",                 fmt_td(_avg_roaming_conn)),
    ]
    for _i, (_m, _v) in enumerate(_kv_pairs):
        _kv_row(_r, _m, _v, alt=(_i % 2 == 1))
        # ── Spotlight: Avg Connection Success Interval (index 8) ─────────────
        if _i == 8:
            _spotlight_border = Border(
                left=Side(style="medium", color="C55A11"),
                right=Side(style="medium", color="C55A11"),
                top=Side(style="medium", color="C55A11"),
                bottom=Side(style="medium", color="C55A11"),
            )
            _c1 = ws_ov.cell(row=_r, column=1)
            _c2 = ws_ov.cell(row=_r, column=2)
            for _cx in (_c1, _c2):
                _cx.fill   = PatternFill("solid", fgColor="FFF2CC")
                _cx.border = _spotlight_border
            _c1.font = Font(bold=True, color="7F4C00", size=11)
            _c2.font = Font(bold=True, color="7F4C00", size=13)
            ws_ov.row_dimensions[_r].height = 28
        _r += 1

    _r += 1   # Blank spacer row between sections

    # ── Section B: Error Event Breakdown ────────────────────────────────────
    _section_heading(_r, "Error Event Breakdown", "C00000", ncols=3)
    _r += 1

    # Sub-header row
    for _col, _hdr in enumerate(["Event ID", "Description", "Count"], 1):
        c = ws_ov.cell(row=_r, column=_col, value=_hdr)
        c.font      = Font(bold=True, color="FFFFFF")
        c.fill      = PatternFill("solid", fgColor="C00000")
        c.border    = BORDER
        c.alignment = Alignment(horizontal="center", vertical="center")
    _r += 1

    if summary["error_by_type"]:
        for _i, (_eid, _cnt) in enumerate(sorted(summary["error_by_type"].items())):
            _desc  = FAILURE_EVENT_DESCRIPTIONS.get(_eid, "Unknown")
            _rowbg = "FFE8E8" if _i % 2 == 0 else "FFFFFF"
            for _col, _val in enumerate([_eid, _desc, _cnt], 1):
                c = ws_ov.cell(row=_r, column=_col, value=_val)
                c.border = BORDER
                c.fill   = PatternFill("solid", fgColor=_rowbg)
                # Left-align the description; centre everything else
                c.alignment = Alignment(
                    horizontal="left" if _col == 2 else "center",
                    vertical="center",
                )
            _r += 1
    else:
        ws_ov.cell(row=_r, column=1, value="No error events recorded.").border = BORDER
        _r += 1

    _r += 1   # Blank spacer row

    # ── Section C: Top 10 Busiest Hours ──────────────────────────────────────
    _section_heading(
        _r,
        "Top 10 Busiest Hours  (Connect / Disconnect Cycles)",
        "375623",
        ncols=6,
    )
    _r += 1

    for _col, _hdr in enumerate(
        ["Rank", "Hour", "Connections", "Disconnections", "Full Cycles", "Failures"], 1
    ):
        c = ws_ov.cell(row=_r, column=_col, value=_hdr)
        c.font      = Font(bold=True, color="FFFFFF")
        c.fill      = PatternFill("solid", fgColor="375623")
        c.border    = BORDER
        c.alignment = Alignment(horizontal="center", vertical="center")
    _r += 1

    for _rank, (_hour, _conns, _discs, _cycles, _fails) in enumerate(
        summary["top_hours"], 1
    ):
        # Top 3 hours get a green tint; the rest alternate white / light grey.
        _rowbg = "E8F5E9" if _rank <= 3 else ("FFFFFF" if _rank % 2 == 0 else "F5F5F5")
        for _col, _val in enumerate([_rank, _hour, _conns, _discs, _cycles, _fails], 1):
            c = ws_ov.cell(row=_r, column=_col, value=_val)
            c.border    = BORDER
            c.fill      = PatternFill("solid", fgColor=_rowbg)
            c.alignment = Alignment(horizontal="center", vertical="center")
        _r += 1

    if not summary["top_hours"]:
        ws_ov.cell(row=_r, column=1, value="No hourly data available.").border = BORDER

    ws_ov.freeze_panes = "A2"

    # ════════════════════════════════════════════════════════════════════════
    # Sheet 2 : Session Detail
    # Expanded layout – one row per WLAN-AutoConfig event (8000 / 8001 / 8003).
    # Sessions are grouped visually with alternating light-grey / white shading.
    # Each event row shows:
    #   Computer | Adapter | SSID | Event ID | Event Description |
    #   Event Timestamp | System Time | Interval (Event→SysTime) |
    #   Conn Success Interval | Stay Duration | Status
    # Status column values per event:
    #   Event 8000  → "New Connection"  (attempt targeting a different SSID than previous 8000)
    #               → "Roaming Start"   (same SSID as previous 8000, within 20 min of it)
    #               → "Start"           (same SSID as previous 8000, > 20 min since it)
    #   Event 8001  → "Roaming Success" (connected after a Roaming Start)
    #               → "Success"         (connection established after a non-roaming Start)
    #   Event 8003  → "Disconnect"      (session ended)
    #   Failure evt → "Failure"         (connection failed)
    # ════════════════════════════════════════════════════════════════════════
    ws_detail = wb.create_sheet("Session Detail")

    detail_headers = [
        "Computer Name",
        "Network Adapter",
        "SSID",
        "Event ID",
        "Event Description",
        "Event Timestamp\n(DUT Local Time)",
        "Connection Success\nInterval (8000\u21928001)",
        "Stay Duration\n(8001\u21928003)",
        "Status",
    ]
    ws_detail.row_dimensions[1].height = 36
    for col, hdr in enumerate(detail_headers, 1):
        c = ws_detail.cell(row=1, column=col, value=hdr)
        header_style(c)
        c.border = BORDER

    for i, w in enumerate([20, 28, 22, 11, 34, 26, 28, 22, 16], 1):
        ws_detail.column_dimensions[get_column_letter(i)].width = w

    # Fallback label map – only used for failure event description lookup
    # when a raw description wasn't stored. Normal events (8000/8001/8003)
    # use the description read directly from the parsed log.
    EVENT_LABELS = {eid: desc for eid, desc in FAILURE_EVENT_DESCRIPTIONS.items()}

    # Alternating session shading (independent of event type)
    SESSION_BANDS = [
        PatternFill("solid", fgColor="F2F2F2"),  # light grey  – even sessions
        PatternFill("solid", fgColor="FFFFFF"),  # white       – odd sessions
    ]
    FAIL_ROW_FILL = PatternFill("solid", fgColor="FFD7D7")  # light red for failure rows

    # Build a lookup: (ssid, event_8000_ts) → list of (failure_event_id, failure_ts)
    # so failure events can be inserted into the correct session's event rows.
    failure_lookup: dict[tuple, list] = defaultdict(list)
    for rec in failure_records:
        key = (rec["ssid"], rec["event_8000_ts"])
        failure_lookup[key].append((rec["failure_event_id"], rec["failure_ts"]))

    # _roaming_indices was precomputed at the top of this function (before Sheet 1)
    # and is reused here for per-event status labelling in Sheet 2.
    r = 2   # current write row

    for sess_idx, sess in enumerate(sessions):
        band_fill = SESSION_BANDS[sess_idx % 2]

        # Build the ordered list of events for this session using the
        # event_id, description, and raw timestamp stored by session_builder.
        event_rows = []
        if sess.get("event_8000_ts"):
            event_rows.append((
                sess["event_8000_id"],
                sess.get("event_8000_desc", ""),
                sess["event_8000_raw_ts"],
                sess["event_8000_ts"],
                band_fill,
            ))

        # Insert any failure events that belong to this session (matched by
        # SSID + Event 8000 timestamp), sorted by their own timestamp.
        fail_key = (sess["ssid"], sess["event_8000_ts"])
        for feid, fts in sorted(failure_lookup.get(fail_key, []),
                                key=lambda x: x[1] or datetime.min):
            # Get raw_date_str from the failure_records list for this entry
            frec = next(
                (r for r in failure_records
                 if r["ssid"] == sess["ssid"]
                 and r["event_8000_ts"] == sess["event_8000_ts"]
                 and r["failure_event_id"] == feid
                 and r["failure_ts"] == fts),
                None,
            )
            f_raw_ts = frec.get("raw_failure_ts", "") if frec else ""
            f_desc   = FAILURE_EVENT_DESCRIPTIONS.get(feid, "")
            event_rows.append((feid, f_desc, f_raw_ts, fts, FAIL_ROW_FILL))

        if sess.get("event_8001_ts"):
            event_rows.append((
                sess["event_8001_id"],
                sess.get("event_8001_desc", ""),
                sess["event_8001_raw_ts"],
                sess["event_8001_ts"],
                band_fill,
            ))
        if sess.get("event_8003_ts"):
            event_rows.append((
                sess["event_8003_id"],
                sess.get("event_8003_desc", ""),
                sess["event_8003_raw_ts"],
                sess["event_8003_ts"],
                band_fill,
            ))

        # If somehow no events have timestamps, write one placeholder row.
        if not event_rows:
            event_rows = [(None, "", "", None, band_fill)]

        for eid, edesc, raw_ts, ets, row_fill in event_rows:
            # Connection Success Interval shown only on the 8001 row.
            conn_interval = (
                fmt_td(sess["conn_success_interval"]) if eid == 8001 else ""
            )
            # Stay Duration shown only on the 8003 row.
            stay_dur = (
                fmt_td(sess["stay_duration"]) if eid == 8003 else ""
            )

            # Per-event status label.
            # Roaming: same SSID as previous 8000 AND within 20 min of it.
            if eid == 8000:
                if sess_idx in _roaming_indices:
                    event_status = "Roaming Start"
                else:
                    event_status = "New Connection" if sess.get("is_new_connection") else "Start"
            elif eid == 8001:
                event_status = "Roaming Success" if sess_idx in _roaming_indices else "Success"
            elif eid == 8003:
                event_status = "Disconnect"
            elif eid:
                event_status = "Failure"
            else:
                event_status = ""

            row_vals = [
                sess["computer"],
                sess["adapter"],
                sess["ssid"],
                eid if eid else "",
                edesc,
                raw_ts,            # local-time string from the log
                conn_interval,
                stay_dur,
                event_status,      # Start / Success / Disconnect / Failure
            ]

            for c, val in enumerate(row_vals, 1):
                cell = ws_detail.cell(row=r, column=c)
                _cell_border_center(cell, val)
                cell.fill = row_fill

            r += 1

    ws_detail.freeze_panes = "A2"

    # ════════════════════════════════════════════════════════════════════════
    # Sheet 3 : SSID Summary
    # One row per SSID showing aggregated connection statistics.
    # ════════════════════════════════════════════════════════════════════════
    ws_sum = wb.create_sheet("SSID Summary")

    sum_headers = [
        "SSID",
        "Total Connections",
        "Total Disconnections",
        "Avg Connection Success Interval",
        "Avg Stay Duration",
        "Total Stay Duration",
    ]
    ws_sum.row_dimensions[1].height = 36
    for col, hdr in enumerate(sum_headers, 1):
        c = ws_sum.cell(row=1, column=col, value=hdr)
        header_style(c, bg="375623")  # dark green header
        c.border = BORDER

    for i, w in enumerate([22, 20, 22, 32, 22, 22], 1):
        ws_sum.column_dimensions[get_column_letter(i)].width = w

    # Aggregate per-SSID statistics.
    ssid_stats: dict[str, dict] = defaultdict(
        lambda: {"connects": 0, "disconnects": 0, "conn_intervals": [], "stays": []}
    )
    for sess in sessions:
        s = ssid_stats[sess["ssid"]]
        if sess["event_8001_ts"]:
            s["connects"] += 1
        if sess["event_8003_ts"]:
            s["disconnects"] += 1
        if sess["conn_success_interval"] is not None:
            s["conn_intervals"].append(sess["conn_success_interval"].total_seconds())
        if sess["stay_duration"] is not None:
            s["stays"].append(sess["stay_duration"].total_seconds())

    # ssid_rows is reused by the Charts sheet below.
    ssid_rows = []   # list of (ssid, connect_count, total_stay_timedelta | None)

    for row_num, (ssid, st) in enumerate(sorted(ssid_stats.items()), 2):
        avg_conn = (
            timedelta(seconds=sum(st["conn_intervals"]) / len(st["conn_intervals"]))
            if st["conn_intervals"] else None
        )
        avg_stay = (
            timedelta(seconds=sum(st["stays"]) / len(st["stays"]))
            if st["stays"] else None
        )
        total_stay = (
            timedelta(seconds=sum(st["stays"])) if st["stays"] else None
        )
        row_vals = [ssid, st["connects"], st["disconnects"],
                    fmt_td(avg_conn), fmt_td(avg_stay), fmt_td(total_stay)]

        ssid_rows.append((ssid, st["connects"], total_stay))

        for col, val in enumerate(row_vals, 1):
            cell = ws_sum.cell(row=row_num, column=col, value=val)
            cell.border    = BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center")

    ws_sum.freeze_panes = "A2"

    # ════════════════════════════════════════════════════════════════════════
    # Sheet 4 : Connection Failures
    # One row per failure event that was preceded by an open Event 8000.
    # All rows are tinted light red to make the sheet immediately recognisable.
    # ════════════════════════════════════════════════════════════════════════
    ws_fail = wb.create_sheet("Connection Failures")

    fail_headers = [
        "Computer Name",
        "Network Adapter",
        "SSID",
        "Event 8000 (Attempt Timestamp)",
        "Failure Event ID",
        "Failure Timestamp",
        "Elapsed After 8000",
        "Event Description",
        "Failure Reason (from log)",
        "Reason Code",
    ]
    ws_fail.row_dimensions[1].height = 36
    for col, hdr in enumerate(fail_headers, 1):
        c = ws_fail.cell(row=1, column=col, value=hdr)
        header_style(c, bg="C00000")   # red header to signal failures
        c.border = BORDER

    for i, w in enumerate([20, 28, 22, 28, 16, 28, 20, 52, 44, 16], 1):
        ws_fail.column_dimensions[get_column_letter(i)].width = w

    FAIL_FILL = PatternFill("solid", fgColor="FFD7D7")   # light red

    for r, rec in enumerate(failure_records, 2):
        row_vals = [
            rec["computer"],
            rec["adapter"],
            rec["ssid"],
            rec["event_8000_ts"],
            rec["failure_event_id"],
            rec["failure_ts"],
            rec["elapsed_after_8000"],
            rec["description"],
            rec["failure_reason"],
            rec["reason_code"],
        ]
        for c, val in enumerate(row_vals, 1):
            cell = ws_fail.cell(row=r, column=c)
            cell.border    = BORDER
            cell.fill      = FAIL_FILL
            cell.alignment = Alignment(
                horizontal="center", vertical="center", wrap_text=True
            )
            cell.value = val
            if isinstance(val, datetime):
                cell.number_format = "YYYY-MM-DD HH:MM:SS"

    if not failure_records:
        ws_fail.cell(row=2, column=1,
                     value="No connection failures found in the log.")

    ws_fail.freeze_panes = "A2"

    # ════════════════════════════════════════════════════════════════════════
    # Sheet 5 : Charts
    #
    # Layout
    # ──────
    # Columns A–B  : three stacked data tables (one per chart), each preceded
    #                by a dark-blue section-heading row.
    # Column  C    : 4-character spacer to visually separate data from charts.
    # Columns D+   : three charts at FIXED anchor rows so they never overlap,
    #                regardless of how many rows each data table contains.
    #
    # Fixed chart anchor positions (column D)
    # ────────────────────────────────────────
    #   Chart A  →  D2   Bar  – Connection Count per SSID
    #   Chart B  →  D34  Pie  – SSID Stay-Time Distribution (%)
    #   Chart C  →  D68  Bar  – Connections Over Time (per Hour)
    #
    #   Overlap verification (default Excel row height = 15 pt ≈ 0.529 cm):
    #     14 cm ÷ 0.529 cm/row ≈ 26.5 rows per chart
    #     Chart A rows  2 – ~28  │ buffer to B (row 34)  = ~5 rows  ✓
    #     Chart B rows 34 – ~61  │ buffer to C (row 68)  = ~7 rows  ✓
    #     Chart C rows 68 – ~95  │ (no chart below)               ✓
    #
    # Axis numbers and units
    # ──────────────────────
    #   Chart A  y-axis : integer count format (#,##0), unit label
    #                     "Connection Count (events)"
    #   Chart B  labels : percentage shown on each pie slice (showPercent=True)
    #   Chart C  y-axis : integer count format (#,##0), unit label
    #                     "Connections / Hour (count)"
    #            x-axis : date-and-hour label "Date and Hour (YYYY-MM-DD HH:00)"
    # ════════════════════════════════════════════════════════════════════════
    ws_chart = wb.create_sheet("Charts")

    # ── Column widths ─────────────────────────────────────────────────────────
    ws_chart.column_dimensions["A"].width = 26   # SSID / Hour labels
    ws_chart.column_dimensions["B"].width = 24   # numeric values
    ws_chart.column_dimensions["C"].width = 4    # visual spacer

    # ── Fixed chart anchor rows (all in column D) ─────────────────────────────
    CHART_COL   = "D"
    CHART_ROW_A = 2    # Chart A – bar: connection count per SSID
    CHART_ROW_B = 34   # Chart B – pie: SSID stay-time distribution
    CHART_ROW_C = 68   # Chart C – bar: connections over time (7-row buffer after B ends ~row 61)

    # ── Data-table section heading helper ─────────────────────────────────────
    def _tbl_heading(row: int, label: str) -> None:
        """Write a dark-blue merged heading row that labels the data table."""
        ws_chart.merge_cells(
            start_row=row, start_column=1, end_row=row, end_column=2
        )
        c = ws_chart.cell(row=row, column=1, value=label)
        c.font      = Font(bold=True, color="FFFFFF", size=10)
        c.fill      = PatternFill("solid", fgColor="1F3864")
        c.alignment = Alignment(horizontal="left", vertical="center")
        ws_chart.row_dimensions[row].height = 18

    # ════════════════════════════════════════════════════════════════════════
    # Data table A – connection count per SSID  (rows 1 … n+2)
    # ════════════════════════════════════════════════════════════════════════
    _tbl_heading(1, "Data – Chart A: Connection Count per SSID")
    ws_chart.cell(row=2, column=1, value="SSID")
    ws_chart.cell(row=2, column=2, value="Connection Count")
    header_style(ws_chart.cell(row=2, column=1))
    header_style(ws_chart.cell(row=2, column=2))

    ssid_conn_data = [(ssid, cnt) for ssid, cnt, _ in ssid_rows]
    for i, (ssid, cnt) in enumerate(ssid_conn_data, 3):
        ws_chart.cell(row=i, column=1, value=ssid)
        ws_chart.cell(row=i, column=2, value=cnt)

    n = len(ssid_conn_data)   # number of SSID data rows

    # ── Chart A: column bar – connection count per SSID ──────────────────────
    # y-axis: integer count (#,##0) with unit label.
    # x-axis: SSID name.
    if n > 0:
        bar                  = BarChart()
        bar.type             = "col"
        bar.title            = "Chart A \u2013 Connection Count per SSID"
        bar.y_axis.title     = "Connection Count (events)"
        bar.x_axis.title     = "SSID"
        bar.y_axis.numFmt    = "#,##0"       # integer, no decimal places
        bar.y_axis.crosses   = "autoZero"
        bar.style            = 10
        bar.width            = 24
        bar.height           = 14

        data_ref = Reference(ws_chart, min_col=2, min_row=2, max_row=n + 2)
        cats_ref = Reference(ws_chart, min_col=1, min_row=3, max_row=n + 2)
        bar.add_data(data_ref, titles_from_data=True)
        bar.set_categories(cats_ref)
        ws_chart.add_chart(bar, f"{CHART_COL}{CHART_ROW_A}")

    # ════════════════════════════════════════════════════════════════════════
    # Data table B – SSID stay-time in seconds  (starts at row n+4)
    # ════════════════════════════════════════════════════════════════════════
    tbl_b_start = n + 4   # one blank spacer row after table A
    _tbl_heading(tbl_b_start, "Data – Chart B: SSID Stay-Time Distribution (%)")
    ws_chart.cell(row=tbl_b_start + 1, column=1, value="SSID")
    ws_chart.cell(row=tbl_b_start + 1, column=2, value="Total Stay (seconds)")
    header_style(ws_chart.cell(row=tbl_b_start + 1, column=1))
    header_style(ws_chart.cell(row=tbl_b_start + 1, column=2))

    pie_rows = 0
    for i, (ssid, _, total_stay) in enumerate(ssid_rows):
        if total_stay is not None:
            ws_chart.cell(row=tbl_b_start + 2 + i, column=1, value=ssid)
            ws_chart.cell(
                row=tbl_b_start + 2 + i, column=2,
                value=round(total_stay.total_seconds()),
            )
            pie_rows += 1

    # ── Chart B: doughnut – SSID stay-time distribution (%) ─────────────────
    # Labels show percentage share of each SSID's total connected time.
    if pie_rows > 0:
        pie        = PieChart()
        pie.title  = "Chart B – SSID Stay-Time Distribution (%)"
        pie.style  = 10
        pie.width  = 24
        pie.height = 14
        pie.type   = "doughnut"   # renders as a doughnut chart
        pie.holeSize = 50         # 50% hole; adjust 20–80 to taste

        pie_data = Reference(
            ws_chart, min_col=2,
            min_row=tbl_b_start + 1,
            max_row=tbl_b_start + 1 + pie_rows,
        )
        pie_cats = Reference(
            ws_chart, min_col=1,
            min_row=tbl_b_start + 2,
            max_row=tbl_b_start + 1 + pie_rows,
        )
        pie.add_data(pie_data, titles_from_data=False)  # suppress "Total Stay (seconds)" series label
        pie.set_categories(pie_cats)

        # Percentage labels shown directly on each pie slice.
        pie.dataLabels               = openpyxl.chart.label.DataLabelList()
        pie.dataLabels.showPercent   = True
        pie.dataLabels.showLegendKey = False
        pie.dataLabels.showVal       = False
        ws_chart.add_chart(pie, f"{CHART_COL}{CHART_ROW_B}")

    # ════════════════════════════════════════════════════════════════════════
    # Data table C – successful connections binned by hour
    # ════════════════════════════════════════════════════════════════════════
    hour_counts: dict[str, int] = defaultdict(int)
    for sess in sessions:
        if sess["event_8001_ts"]:
            hour_counts[sess["event_8001_ts"].strftime("%Y-%m-%d %H:00")] += 1

    if hour_counts:
        tbl_c_start = tbl_b_start + pie_rows + 4   # one blank spacer row after table B
        _tbl_heading(tbl_c_start, "Data – Chart C: Connections Over Time (per Hour)")
        ws_chart.cell(row=tbl_c_start + 1, column=1, value="Hour (YYYY-MM-DD HH:00)")
        ws_chart.cell(row=tbl_c_start + 1, column=2, value="Connection Count")
        header_style(ws_chart.cell(row=tbl_c_start + 1, column=1))
        header_style(ws_chart.cell(row=tbl_c_start + 1, column=2))

        sorted_hours = sorted(hour_counts.keys())
        for i, hour in enumerate(sorted_hours, 2):
            ws_chart.cell(row=tbl_c_start + i, column=1, value=hour)
            ws_chart.cell(row=tbl_c_start + i, column=2, value=hour_counts[hour])

        nh = len(sorted_hours)

        # ── Chart C: column bar – connections over time ───────────────────────
        # y-axis: integer count (#,##0) with unit label.
        # x-axis: date-and-hour string (YYYY-MM-DD HH:00).
        tl_bar                 = BarChart()
        tl_bar.type            = "col"
        tl_bar.title           = "Chart C \u2013 Connections Over Time (by Hour)"
        tl_bar.y_axis.title    = "Connections / Hour (count)"
        tl_bar.x_axis.title    = "Date and Hour (YYYY-MM-DD HH:00)"
        tl_bar.y_axis.numFmt   = "#,##0"     # integer, no decimal places
        tl_bar.y_axis.crosses  = "autoZero"
        tl_bar.style           = 10
        tl_bar.width           = 30
        tl_bar.height          = 14

        tl_data = Reference(
            ws_chart, min_col=2,
            min_row=tbl_c_start + 1,
            max_row=tbl_c_start + 1 + nh,
        )
        tl_cats = Reference(
            ws_chart, min_col=1,
            min_row=tbl_c_start + 2,
            max_row=tbl_c_start + 1 + nh,
        )
        tl_bar.add_data(tl_data, titles_from_data=True)
        tl_bar.set_categories(tl_cats)
        ws_chart.add_chart(tl_bar, f"{CHART_COL}{CHART_ROW_C}")

    # ── Save ─────────────────────────────────────────────────────────────────
    wb.save(output_path)
    print(f"[+] Excel workbook saved: {output_path}")
