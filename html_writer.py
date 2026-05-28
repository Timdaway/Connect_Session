"""
html_writer.py
--------------
Step 6 – Write a self-contained HTML analysis report.

The report is a single .html file that requires no web server and no external
assets except Chart.js (loaded from jsDelivr CDN when the browser is online).

Report structure (6 navigation tabs)
~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
  Overview          – KPI stat cards + SSID summary table
  KPI Summary       – Global KPIs table (incl. Network Adapter and Local MAC Address),
                        error breakdown table, top-10 hours table
  Session Detail    – Event-per-row table matching Excel Session Detail format:
                        one row per event (8000 / failure / 8001 / 8003),
                        alternating session bands (grey=even, white=odd),
                        red tint on failure event rows.
  Connection Failures – All failure events (red-tinted rows)
  SSID Summary      – Per-SSID aggregated statistics
  Charts            – 4 interactive Chart.js charts:
                        • Bar: connection count per SSID
                        • Pie: stay-time distribution across SSIDs
                        • Timeline bar: connections per hour
                        • Grouped bar: connections vs failures per SSID

The HTML, CSS, and chart data are all inlined; no external files are generated.
"""

import json
from collections import defaultdict
from datetime import datetime, timedelta

from config import LOG_PATH
from event_definitions import FAILURE_EVENT_DESCRIPTIONS
from helpers import fmt_td, _esc, _ts


# ---------------------------------------------------------------------------
# Internal helper: generic HTML table builder
# ---------------------------------------------------------------------------

def _tbl(headers: list[str], rows: list[list], row_class_fn=None) -> str:
    """
    Build a <table> HTML string from *headers* and *rows*.

    Parameters
    ----------
    headers      : list[str]   – Column header labels.
    rows         : list[list]  – Row data; each item is a list of cell values.
    row_class_fn : callable or None
        Called as row_class_fn(row_index, row_values) → str.
        The returned string is used as the <tr class="..."> value.
        Pass None to emit plain <tr> elements.

    Returns
    -------
    str  – Complete <div class="tbl-wrap"><table>...</table></div> HTML.
    """
    th_html = "".join(f"<th>{_esc(h)}</th>" for h in headers)

    body_rows = []
    for i, row in enumerate(rows):
        cls  = f' class="{row_class_fn(i, row)}"' if row_class_fn else ""
        # datetime values are formatted; everything else is HTML-escaped.
        tds  = "".join(
            f"<td>{_ts(c) if isinstance(c, datetime) else _esc(c)}</td>"
            for c in row
        )
        body_rows.append(f"<tr{cls}>{tds}</tr>")

    return (
        '<div class="tbl-wrap"><table>'
        f"<thead><tr>{th_html}</tr></thead>"
        f"<tbody>{''.join(body_rows)}</tbody>"
        "</table></div>"
    )


# ---------------------------------------------------------------------------
# Main writer
# ---------------------------------------------------------------------------

def write_html(
    sessions:        list[dict],
    failure_records: list[dict],
    summary:         dict,
    output_path:     str,
) -> None:
    """
    Generate a self-contained HTML report and write it to *output_path*.

    Parameters
    ----------
    sessions        : list[dict]  – Session records from session_builder.
    failure_records : list[dict]  – Failure records from session_builder.
    summary         : dict        – KPI summary from summarizer.
    output_path     : str         – Full file path for the HTML file.
    """

    # ── Per-SSID aggregation (for Overview stat cards and chart data) ────────
    ssid_stats: dict[str, dict] = defaultdict(
        lambda: {"connects": 0, "disconnects": 0, "stay_secs": 0.0, "failures": 0}
    )
    for sess in sessions:
        s = ssid_stats[sess["ssid"]]
        if sess["event_8001_ts"]:
            s["connects"] += 1
        if sess["event_8003_ts"]:
            s["disconnects"] += 1
        if sess["stay_duration"] is not None:
            s["stay_secs"] += sess["stay_duration"].total_seconds()
    for rec in failure_records:
        ssid_stats[rec["ssid"]]["failures"] += 1

    ssid_labels = sorted(ssid_stats.keys())
    # Parallel arrays for Chart.js datasets (one element per SSID, same order):
    conn_counts = [ssid_stats[s]["connects"]              for s in ssid_labels]
    fail_counts = [ssid_stats[s]["failures"]              for s in ssid_labels]
    stay_secs   = [round(ssid_stats[s]["stay_secs"])      for s in ssid_labels]

    # ── Timeline: connections bucketed by hour ───────────────────────────────
    hour_counts: dict[str, int] = defaultdict(int)
    for sess in sessions:
        if sess["event_8001_ts"]:
            hour_counts[sess["event_8001_ts"].strftime("%Y-%m-%d %H:00")] += 1
    sorted_hours  = sorted(hour_counts.keys())
    timeline_vals = [hour_counts[h] for h in sorted_hours]

    # ── Build the individual section tables ──────────────────────────────────

    # ── Session Detail table (event-per-row, matches Excel Session Detail) ────
    # One HTML row per event: 8000, then any failure events, then 8001, then 8003.
    # Even-indexed sessions get a light-grey band; odd sessions get white.
    # Failure event rows are always red regardless of session band.
    # Status column per event:
    #   Event 8000  → "New Connection"  (attempt targeting a different SSID than previous 8000)
    #               → "Roaming Start"   (same SSID as previous 8000, within 20 min of it)
    #               → "Start"           (same SSID as previous 8000, > 20 min since it)
    #   Event 8001  → "Roaming Success" (connected after a Roaming Start)
    #               → "Success"         (connection established after a non-roaming Start)
    #   Event 8003  → "Disconnect"      (session ended)
    #   Failure evt → "Failure"         (connection failed)
    # Build a lookup: (ssid, event_8000_ts) → list of failure record dicts.
    _sd_fail_lkp: dict = defaultdict(list)
    for _fr in failure_records:
        _sd_fail_lkp[(_fr["ssid"], _fr["event_8000_ts"])].append(_fr)

    # ── Precompute "Roaming" sessions ────────────────────────────────────────
    # A session is flagged as roaming when it targets the same SSID as the
    # immediately preceding session AND its Event 8000 fires within 20 minutes
    # of the preceding session's Event 8000.
    _sd_roaming_indices: set[int] = set()
    for _ri in range(1, len(sessions)):
        _prev, _cur = sessions[_ri - 1], sessions[_ri]
        if (
            _cur.get("ssid") and _prev.get("ssid")
            and _cur["ssid"] == _prev["ssid"]
            and _prev.get("event_8000_ts")
            and _cur.get("event_8000_ts")
            and 0 <= (_cur["event_8000_ts"] - _prev["event_8000_ts"]).total_seconds() <= 1200
        ):
            _sd_roaming_indices.add(_ri)

    # Avg Roaming Connection Interval: averages conn_success_interval only for
    # sessions flagged as Roaming Success (same SSID, ≤ 20 min gap).
    # Avg Connection Success Interval (8000→8001) uses ALL sessions' intervals.
    _roaming_conn_secs = [
        sessions[_ri]["conn_success_interval"].total_seconds()
        for _ri in _sd_roaming_indices
        if sessions[_ri]["conn_success_interval"] is not None
    ]
    _avg_roaming_conn = (
        timedelta(seconds=sum(_roaming_conn_secs) / len(_roaming_conn_secs))
        if _roaming_conn_secs else None
    )

    _detail_hdrs = [
        "Computer Name", "Network Adapter", "SSID",
        "Event ID", "Event Description",
        "Event Timestamp (DUT Local Time)",
        "Connection Success Interval (8000\u21928001)",
        "Stay Duration (8001\u21928003)",
        "Status",
    ]
    _sd_th   = "".join(f"<th>{_esc(h)}</th>" for h in _detail_hdrs)
    _sd_body = []

    for _si, sess in enumerate(sessions):
        _band   = "row-band-even" if _si % 2 == 0 else "row-band-odd"
        _comp   = _esc(sess["computer"])
        _adp    = _esc(sess["adapter"])
        _ssid_e = _esc(sess["ssid"])
        _stat   = _esc(sess["status"])

        # Default-arg trick captures current iteration values at definition time.
        def _make_tr(css, eid, edesc, raw_ts, ets, conn_iv="", stay_iv="", status="",
                     _c=_comp, _a=_adp, _s=_ssid_e):
            tds  = "".join(f"<td>{v}</td>" for v in (
                _c, _a, _s,
                _esc(str(eid)) if eid else "",
                _esc(str(edesc)), _esc(str(raw_ts)),
                conn_iv, stay_iv, _esc(status),
            ))
            return f'<tr class="{css}">{tds}</tr>'

        _had = False

        if sess.get("event_8000_ts"):
            _sd_body.append(_make_tr(
                _band,
                sess["event_8000_id"], sess.get("event_8000_desc", ""),
                sess.get("event_8000_raw_ts", ""), sess["event_8000_ts"],
                status=(
                    "Roaming Start" if _si in _sd_roaming_indices
                    else "New Connection" if sess.get("is_new_connection")
                    else "Start"
                ),
            ))
            _had = True

        for _frec in sorted(
            _sd_fail_lkp.get((sess["ssid"], sess["event_8000_ts"]), []),
            key=lambda x: x["failure_ts"] or datetime.min,
        ):
            _sd_body.append(_make_tr(
                "row-fail",
                _frec["failure_event_id"], _frec.get("description", ""),
                _frec.get("raw_failure_ts", ""), _frec["failure_ts"],
                status="Failure",
            ))
            _had = True

        if sess.get("event_8001_ts"):
            _sd_body.append(_make_tr(
                _band,
                sess["event_8001_id"], sess.get("event_8001_desc", ""),
                sess.get("event_8001_raw_ts", ""), sess["event_8001_ts"],
                conn_iv=fmt_td(sess["conn_success_interval"]),
                status="Roaming Success" if _si in _sd_roaming_indices else "Success",
            ))
            _had = True

        if sess.get("event_8003_ts"):
            _sd_body.append(_make_tr(
                _band,
                sess["event_8003_id"], sess.get("event_8003_desc", ""),
                sess.get("event_8003_raw_ts", ""), sess["event_8003_ts"],
                stay_iv=fmt_td(sess["stay_duration"]),
                status="Disconnect",
            ))
            _had = True

        if not _had:
            _sd_body.append(_make_tr(_band, None, "", "", None, status=""))

    sess_tbl = (
        '<div class="tbl-wrap"><table>'
        f"<thead><tr>{_sd_th}</tr></thead>"
        f"<tbody>{''.join(_sd_body)}</tbody>"
        "</table></div>"
    )

    # ── Connection Failures table ────────────────────────────────────────────
    fail_rows = [
        [
            r["computer"], r["adapter"], r["ssid"],
            r["event_8000_ts"], r["failure_event_id"], r["failure_ts"],
            r["elapsed_after_8000"], r["description"],
            r["failure_reason"], r["reason_code"],
        ]
        for r in failure_records
    ]
    fail_tbl = (
        _tbl(
            ["Computer", "Adapter", "SSID", "Event 8000", "Failure Event",
             "Failure Time", "Elapsed", "Description", "Failure Reason", "Reason Code"],
            fail_rows,
            lambda _i, _r: "row-fail",
        )
        if failure_records
        else "<p class='none'>No connection failures found.</p>"
    )

    # ── SSID Summary table ───────────────────────────────────────────────────
    sum_rows = [
        [
            ssid,
            ssid_stats[ssid]["connects"],
            ssid_stats[ssid]["disconnects"],
            ssid_stats[ssid]["failures"],
            fmt_td(timedelta(seconds=ssid_stats[ssid]["stay_secs"])),
        ]
        for ssid in ssid_labels
    ]
    sum_tbl = _tbl(
        ["SSID", "Connections", "Disconnections", "Failures", "Total Stay"],
        sum_rows,
    )

    # ── KPI Summary tab tables ────────────────────────────────────────────────

    # Global KPIs (two-column metric / value pairs)
    kpi_rows = [
        ["Network Adapter",                                ", ".join(summary["network_adapters"]) or "N/A"],
        ["Local MAC Address",                              summary["local_mac_address"]],
        ["Total Connection Attempts (Event 8000)",        str(summary["total_attempts"])],
        ["Total Successful Connections (Event 8001)",     str(summary["total_connects"])],
        ["Total Disconnections (Event 8003)",             str(summary["total_disconnects"])],
        ["Total Error / Failure Events",                  str(summary["total_errors"])],
        ["New Connection Events (SSID switch on 8000)",   str(summary["total_new_connections"])],
        ["Unique SSIDs",                                  str(summary["unique_ssids"])],
        ["Avg Connection Success Interval (8000\u21928001)", fmt_td(summary["avg_conn_interval"])],
        ["Avg Roaming Connection Interval",                  fmt_td(_avg_roaming_conn)],
    ]
    kpi_tbl = _tbl(["Metric", "Value"], kpi_rows)

    # Error breakdown: one row per failure event type
    err_rows = [
        [eid, FAILURE_EVENT_DESCRIPTIONS.get(eid, "Unknown"), cnt]
        for eid, cnt in sorted(summary["error_by_type"].items())
    ]
    err_tbl = (
        _tbl(["Event ID", "Description", "Count"], err_rows,
             lambda _i, _r: "row-fail")
        if err_rows
        else "<p class='none'>No error events recorded.</p>"
    )

    # Top 10 busiest hours
    top_rows = [
        [rank, h, c, d, cy, f]
        for rank, (h, c, d, cy, f) in enumerate(summary["top_hours"], 1)
    ]
    top_tbl = (
        _tbl(
            ["Rank", "Hour", "Connections", "Disconnections", "Full Cycles", "Failures"],
            top_rows,
        )
        if top_rows
        else "<p class='none'>No hourly data available.</p>"
    )

    # ── Derived headline counts for the Overview stat cards ──────────────────
    total_conns = sum(1 for s in sessions if s["event_8001_ts"])
    total_discs = sum(1 for s in sessions if s["event_8003_ts"])

    generated = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    # ════════════════════════════════════════════════════════════════════════
    # HTML template
    # ════════════════════════════════════════════════════════════════════════
    # NOTE: All Python f-string braces inside the JavaScript block must be
    # doubled ({{ }}) to avoid being interpreted by Python's f-string parser.
    # Single/double braces in CSS rules must also be doubled.
    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>WLAN AutoConfig Analysis</title>
<!-- Chart.js loaded from CDN – requires internet access on first open -->
<script src="https://cdn.jsdelivr.net/npm/chart.js@4/dist/chart.umd.min.js"></script>
<style>
  /* CSS custom properties make the colour scheme easy to adjust */
  :root{{
    --bg:#f4f6fa; --card:#fff; --hdr:#2e75b6; --hdr-txt:#fff;
    --fail:#c00000; --ok:#375623; --warn:#c55a11;
    --border:#dee2e6; --row-alt:#f0f4fa;
  }}
  *{{box-sizing:border-box;margin:0;padding:0;}}
  body{{font-family:Segoe UI,Arial,sans-serif;background:var(--bg);color:#222;font-size:13px;}}

  /* ── Page header ── */
  header{{background:var(--hdr);color:var(--hdr-txt);padding:18px 32px;}}
  header h1{{font-size:1.5rem;font-weight:700;}}
  header p{{opacity:.8;font-size:.85rem;margin-top:4px;}}

  /* ── Tab navigation bar ── */
  nav{{display:flex;gap:0;background:#1f5496;padding:0 24px;}}
  nav a{{color:#cfe2f3;text-decoration:none;padding:10px 18px;display:block;
          font-size:.85rem;border-bottom:3px solid transparent;}}
  nav a:hover,nav a.active{{color:#fff;border-bottom-color:#fff;}}

  /* ── Tab content panels ── */
  .section{{display:none;padding:24px 32px;}}
  .section.active{{display:block;}}

  /* ── Headings ── */
  h2{{font-size:1.1rem;font-weight:700;color:var(--hdr);margin-bottom:14px;
      border-left:4px solid var(--hdr);padding-left:10px;}}
  h3{{font-size:.95rem;font-weight:700;color:#444;margin:20px 0 8px;}}

  /* ── Data tables ── */
  .tbl-wrap{{overflow-x:auto;border-radius:6px;border:1px solid var(--border);margin-bottom:20px;}}
  table{{width:100%;border-collapse:collapse;white-space:nowrap;}}
  thead tr{{background:var(--hdr);color:var(--hdr-txt);}}
  th{{padding:9px 12px;font-weight:600;text-align:center;}}
  td{{padding:7px 11px;text-align:center;border-top:1px solid var(--border);}}
  tbody tr:nth-child(even){{background:var(--row-alt);}}

  /* Row-level status colours */
  .row-ok   td{{background:#e8f5e9;}}   /* light green – connected */
  .row-disc td{{background:#fce4d6;}}   /* light orange – disconnected */
  .row-warn td{{background:#fff2cc;}}   /* light yellow – disconnect_only */
  .row-fail td{{background:#ffd7d7;}}   /* light red    – failure */
  /* Session-band colours: alternating grey/white within each session group */
  .row-band-even td{{background:#f2f2f2;}}  /* even session – light grey */
  .row-band-odd  td{{background:#ffffff;}}  /* odd session  – white     */

  /* ── Chart grid ── */
  .charts-grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(420px,1fr));
                gap:24px;margin-bottom:24px;}}
  .chart-card{{background:var(--card);border-radius:8px;border:1px solid var(--border);
               padding:18px;}}
  .chart-card h3{{margin-top:0;color:var(--hdr);}}
  canvas{{max-width:100%;}}

  /* ── Badges ── */
  .badge{{display:inline-block;padding:2px 8px;border-radius:10px;
          font-size:.78rem;font-weight:600;}}
  .badge-fail{{background:#ffd7d7;color:#7b0000;}}

  /* ── Overview KPI stat cards ── */
  .stat-row{{display:flex;gap:16px;flex-wrap:wrap;margin-bottom:20px;}}
  .stat{{background:var(--card);border:1px solid var(--border);border-radius:8px;
         padding:14px 22px;min-width:140px;text-align:center;}}
  .stat .num{{font-size:2rem;font-weight:700;color:var(--hdr);}}
  .stat .lbl{{font-size:.78rem;color:#666;margin-top:4px;}}
  .stat.red   .num{{color:var(--fail);}}
  .stat.green .num{{color:var(--ok);}}

  /* ── Placeholder messages ── */
  .none{{color:#888;font-style:italic;padding:12px 0;}}
</style>
</head>
<body>

<header>
  <h1>WLAN AutoConfig Analysis Report</h1>
  <p>Generated: {generated} &nbsp;|&nbsp; Log source: {_esc(LOG_PATH)}</p>
</header>

<!-- Tab navigation – each link calls show() to switch the active section -->
<nav>
  <a href="#" class="active"  onclick="return show('overview',  this)">Overview</a>
  <a href="#"                 onclick="return show('kpi-summary',this)">KPI Summary</a>
  <a href="#"                 onclick="return show('sessions',   this)">Session Detail</a>
  <a href="#"                 onclick="return show('failures',   this)">Connection Failures</a>
  <a href="#"                 onclick="return show('summary',    this)">SSID Summary</a>
  <a href="#"                 onclick="return show('charts',     this)">Charts</a>
</nav>

<!-- ═══════════════════════════════════════════════════════════════════════
     OVERVIEW TAB
     Shows top-level KPI cards plus the SSID summary table so the analyst
     gets an instant health check without scrolling through all records.
     Stat cards: Avg Connection Interval, Avg Roaming Connection Interval,
                 Unique SSIDs.
     ═══════════════════════════════════════════════════════════════════════ -->
<div id="overview" class="section active">
  <h2>Overview</h2>
  <div class="stat-row">
    <div class="stat"><div class="num">{fmt_td(summary["avg_conn_interval"])}</div>
      <div class="lbl">Avg Connection Interval</div></div>
    <div class="stat"><div class="num">{fmt_td(_avg_roaming_conn)}</div>
      <div class="lbl">Avg Roaming Connection Interval</div></div>
    <div class="stat"><div class="num">{len(ssid_labels)}</div>
      <div class="lbl">Unique SSIDs</div></div>
  </div>
  {sum_tbl}
</div>

<!-- ═══════════════════════════════════════════════════════════════════════
     KPI SUMMARY TAB
     Three sub-sections:
       1. Global KPIs (metric / value pairs)
       2. Error event breakdown by event ID
       3. Top 10 busiest hours ranked by full connect/disconnect cycles
     ═══════════════════════════════════════════════════════════════════════ -->
<div id="kpi-summary" class="section">
  <h2>KPI Summary</h2>

  <h3>Global KPIs</h3>
  {kpi_tbl}

  <h3>Error Event Breakdown</h3>
  {err_tbl}

  <h3>Top 10 Busiest Hours
    <small style="font-weight:normal;color:#666;">
      (ranked by full connect/disconnect cycles per hour, then connection count)
    </small>
  </h3>
  {top_tbl}
</div>

<!-- ═══════════════════════════════════════════════════════════════════════
     SESSION DETAIL TAB
     One row per event within each session, matching Excel Session Detail.
     Status column per row:
       New Connection  – Event 8000 targeting a different SSID than the previous 8000
       Roaming Start   – Event 8000, same SSID as previous 8000, within 20 min of it
       Start           – Event 8000, same SSID as previous 8000, > 20 min since it
       Roaming Success – Event 8001 connected after a Roaming Start
       Success         – Event 8001 (connection established after a non-roaming Start)
       Disconnect      – Event 8003 (session ended)
       Failure         – failure event (8002/8004/8015/8020/8021/8027/11006)
     ═══════════════════════════════════════════════════════════════════════ -->
<div id="sessions" class="section">
  <h2>Session Detail</h2>
  {sess_tbl}
</div>

<!-- ═══════════════════════════════════════════════════════════════════════
     CONNECTION FAILURES TAB
     All failure events (8002/8004/8015/8020/8021/8027/11006) that were
     preceded by an open Event 8000 on the same SSID.
     ═══════════════════════════════════════════════════════════════════════ -->
<div id="failures" class="section">
  <h2>Connection Failures
    <span class="badge badge-fail">{len(failure_records)} failure(s)</span>
  </h2>
  {fail_tbl}
</div>

<!-- ═══════════════════════════════════════════════════════════════════════
     SSID SUMMARY TAB
     Aggregated per-SSID statistics (connects, disconnects, failures, stay).
     ═══════════════════════════════════════════════════════════════════════ -->
<div id="summary" class="section">
  <h2>SSID Summary</h2>
  {sum_tbl}
</div>

<!-- ═══════════════════════════════════════════════════════════════════════
     CHARTS TAB
     Four Chart.js interactive charts laid out in a responsive CSS grid.
     All chart data is inlined as JSON arrays generated by Python.
     ═══════════════════════════════════════════════════════════════════════ -->
<div id="charts" class="section">
  <h2>Charts</h2>
  <div class="charts-grid">

    <!-- Chart 1: Bar – connection count per SSID -->
    <div class="chart-card">
      <h3>Connection Count per SSID</h3>
      <canvas id="chartBar"></canvas>
    </div>

    <!-- Chart 2: Pie – stay-time share per SSID -->
    <div class="chart-card">
      <h3>SSID Stay-Time Distribution (%)</h3>
      <canvas id="chartPie"></canvas>
    </div>

    <!-- Chart 3: Timeline bar – connections bucketed by hour -->
    <div class="chart-card" style="grid-column:1/-1">
      <h3>Connections Over Time (by Hour)</h3>
      <canvas id="chartTimeline"></canvas>
    </div>

    <!-- Chart 4: Grouped bar – connections vs failures side-by-side -->
    <div class="chart-card">
      <h3>Connections vs Failures per SSID</h3>
      <canvas id="chartConnFail"></canvas>
    </div>

  </div>
</div>

<script>
// ────────────────────────────────────────────────────────────────────────────
// Tab navigation
// Hides all .section divs and nav links, then shows the requested one.
// ────────────────────────────────────────────────────────────────────────────
function show(id, el) {{
  document.querySelectorAll('.section').forEach(s => s.classList.remove('active'));
  document.querySelectorAll('nav a').forEach(a => a.classList.remove('active'));
  document.getElementById(id).classList.add('active');
  el.classList.add('active');
  return false;   // Prevent the href="#" from changing the URL
}}

// ────────────────────────────────────────────────────────────────────────────
// Chart.js data (generated by Python, inlined as JSON)
// ────────────────────────────────────────────────────────────────────────────
const ssidLabels  = {json.dumps(ssid_labels)};   // SSID names
const connCounts  = {json.dumps(conn_counts)};    // connections per SSID
const failCounts  = {json.dumps(fail_counts)};    // failures per SSID
const staySecs    = {json.dumps(stay_secs)};      // total stay seconds per SSID
const timeLabels  = {json.dumps(sorted_hours)};   // timeline x-axis labels
const timeValues  = {json.dumps(timeline_vals)};  // timeline y-values

// Colour palette – cycles if more SSIDs than colours
const COLORS = [
  '#2e75b6','#ed7d31','#70ad47','#ffc000','#5b9bd5',
  '#a9d18e','#ff0000','#7030a0','#00b0f0','#ff7f50'
];

// ── Chart 1: Bar – connection count per SSID ─────────────────────────────
new Chart(document.getElementById('chartBar'), {{
  type: 'bar',
  data: {{
    labels: ssidLabels,
    datasets: [{{
      label: 'Connections',
      data: connCounts,
      backgroundColor: ssidLabels.map((_, i) => COLORS[i % COLORS.length])
    }}]
  }},
  options: {{
    responsive: true,
    plugins: {{ legend: {{ display: false }} }},
    scales:  {{ y: {{ beginAtZero: true, ticks: {{ precision: 0 }} }} }}
  }}
}});

// ── Chart 2: Pie – SSID stay-time distribution ───────────────────────────
new Chart(document.getElementById('chartPie'), {{
  type: 'pie',
  data: {{
    labels: ssidLabels,
    datasets: [{{
      data: staySecs,
      backgroundColor: ssidLabels.map((_, i) => COLORS[i % COLORS.length])
    }}]
  }},
  options: {{
    responsive: true,
    plugins: {{
      tooltip: {{
        callbacks: {{
          label: ctx => {{
            // Calculate percentage of total stay time for the tooltip label
            const total = ctx.dataset.data.reduce((a, b) => a + b, 0);
            const pct   = total ? ((ctx.parsed / total) * 100).toFixed(1) : 0;
            return ` ${{ctx.label}}: ${{pct}}%`;
          }}
        }}
      }}
    }}
  }}
}});

// ── Chart 3: Timeline bar – connections per hour ─────────────────────────
new Chart(document.getElementById('chartTimeline'), {{
  type: 'bar',
  data: {{
    labels: timeLabels,
    datasets: [{{
      label: 'Connections',
      data: timeValues,
      backgroundColor: '#2e75b6',
      borderRadius: 4
    }}]
  }},
  options: {{
    responsive: true,
    scales: {{
      x: {{ ticks: {{ maxRotation: 45, minRotation: 30 }} }},
      y: {{ beginAtZero: true, ticks: {{ precision: 0 }} }}
    }}
  }}
}});

// ── Chart 4: Grouped bar – connections vs failures per SSID ─────────────
new Chart(document.getElementById('chartConnFail'), {{
  type: 'bar',
  data: {{
    labels: ssidLabels,
    datasets: [
      {{ label: 'Connections', data: connCounts, backgroundColor: '#70ad47' }},
      {{ label: 'Failures',    data: failCounts, backgroundColor: '#c00000' }}
    ]
  }},
  options: {{
    responsive: true,
    scales: {{ y: {{ beginAtZero: true, ticks: {{ precision: 0 }} }} }}
  }}
}});
</script>
</body>
</html>
"""

    with open(output_path, "w", encoding="utf-8") as fh:
        fh.write(html)
    print(f"[+] HTML report saved:  {output_path}")
