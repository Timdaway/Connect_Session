"""
summarizer.py
-------------
Step 4 – Compute global KPI statistics from session and failure records.

build_summary() is intentionally a pure aggregation function with no I/O and
no Excel / HTML imports.  This makes it easy to unit-test independently and
keeps the data-computation layer cleanly separated from the presentation layer.

Both write_excel() and write_html() receive the summary dict and embed its
values in their respective output formats.

Summary dict keys
~~~~~~~~~~~~~~~~~
  total_attempts       : int              – Event 8000 count
  total_connects       : int              – Event 8001 count
  total_disconnects    : int              – Event 8003 count
  total_errors         : int              – Total failure events
  total_new_connections: int              – Event 8000 count where SSID differed from
                                           the immediately preceding Event 8000 (SSID switch)
  unique_ssids         : int              – Distinct SSID count
  network_adapters  : list[str]        – Sorted unique adapter names seen in sessions
  local_mac_address : str              – Local hardware (MAC) address of this machine
  avg_conn_interval : timedelta | None – Average 8000→8001 duration
  min_conn_interval : timedelta | None – Fastest 8000→8001 observed
  max_conn_interval : timedelta | None – Slowest 8000→8001 observed
  error_by_type     : dict[int, int]   – Failure count keyed by event ID
  all_hour_rows     : list[tuple]      – (hour_str, conns, discs, cycles, fails) for every hour
  top_hours         : list[tuple]      – Top 10 hours ranked by full cycles (desc)
"""

from collections import defaultdict
from datetime import timedelta
import uuid


def _get_local_mac() -> str:
    """Return the local hardware MAC address formatted as AA:BB:CC:DD:EE:FF."""
    mac_int = uuid.getnode()
    return ":".join(f"{(mac_int >> (8 * i)) & 0xFF:02X}" for i in range(5, -1, -1))


def build_summary(sessions: list[dict], failure_records: list[dict]) -> dict:
    """
    Aggregate sessions and failure_records into a flat summary dictionary.

    Per-hour bucketing
    ------------------
    For each session we bucket by the hour of:
      • event_8001_ts  → hour_conn  (a connection happened in this hour)
      • event_8003_ts  → hour_disc  (a disconnect happened in this hour)
      • event_8001_ts  (only if event_8003_ts is also set)
                       → hour_cycle (a full connect→disconnect cycle this hour)

    For each failure record we bucket by:
      • failure_ts     → hour_fail  (a failure happened in this hour)

    The 'top_hours' list picks the 10 hours with the most full cycles, then
    most connections (both descending).  These represent the most-active /
    most-problematic periods visible in the log.

    Parameters
    ----------
    sessions        : list[dict]  – Output of session_builder.build_sessions()
    failure_records : list[dict]  – Output of session_builder.build_sessions()

    Returns
    -------
    dict  – Summary statistics (see module docstring for full key list).
    """

    # ── Headline counts ──────────────────────────────────────────────────────
    total_attempts       = sum(1 for s in sessions if s["event_8000_ts"])
    total_connects       = sum(1 for s in sessions if s["event_8001_ts"])
    total_disconnects    = sum(1 for s in sessions if s["event_8003_ts"])
    total_errors         = len(failure_records)
    total_new_connections = sum(1 for s in sessions if s.get("is_new_connection"))
    # Use a set comprehension so each SSID is counted only once.
    unique_ssids         = len({s["ssid"] for s in sessions})

    # Unique adapter names (excluding placeholder "Unknown").
    network_adapters = sorted({
        s["adapter"] for s in sessions
        if s.get("adapter") and s["adapter"] != "Unknown"
    })

    # Local MAC address of the machine running the analysis.
    local_mac_address = _get_local_mac()

    # ── Connection-success interval statistics (8000 → 8001) ─────────────────
    # Only sessions where BOTH Event 8000 and Event 8001 were captured
    # contribute a valid interval to the average/min/max calculation.
    intervals = [
        s["conn_success_interval"].total_seconds()
        for s in sessions
        if s["conn_success_interval"] is not None
    ]
    avg_interval = timedelta(seconds=sum(intervals) / len(intervals)) if intervals else None
    min_interval = timedelta(seconds=min(intervals))                   if intervals else None
    max_interval = timedelta(seconds=max(intervals))                   if intervals else None

    # ── Error breakdown by failure event type ────────────────────────────────
    # e.g. {8002: 3, 8027: 1} means Event 8002 was recorded 3 times, etc.
    error_by_type: dict[int, int] = defaultdict(int)
    for rec in failure_records:
        error_by_type[rec["failure_event_id"]] += 1

    # ── Per-hour activity buckets ────────────────────────────────────────────
    hour_conn:  dict[str, int] = defaultdict(int)   # connections per hour
    hour_disc:  dict[str, int] = defaultdict(int)   # disconnections per hour
    hour_cycle: dict[str, int] = defaultdict(int)   # full cycles per hour
    hour_fail:  dict[str, int] = defaultdict(int)   # failures per hour

    for s in sessions:
        if s["event_8001_ts"]:
            _h = s["event_8001_ts"].strftime("%Y-%m-%d %H:00")
            hour_conn[_h] += 1

            # A full cycle requires both a connect AND a disconnect event.
            if s["event_8003_ts"]:
                hour_cycle[_h] += 1

        if s["event_8003_ts"]:
            # Bucket disconnects by the disconnect hour (may differ from connect hour
            # for long-running connections that span an hour boundary).
            _h2 = s["event_8003_ts"].strftime("%Y-%m-%d %H:00")
            hour_disc[_h2] += 1

    for rec in failure_records:
        if rec["failure_ts"]:
            _h = rec["failure_ts"].strftime("%Y-%m-%d %H:00")
            hour_fail[_h] += 1

    # Build a unified, chronologically sorted hour list covering every hour
    # that appears in any of the four activity buckets.
    all_hours = sorted(
        set(hour_conn) | set(hour_disc) | set(hour_cycle) | set(hour_fail)
    )
    # Tuple layout: (hour_str, conn_count, disc_count, cycle_count, fail_count)
    hour_rows = [
        (_h, hour_conn[_h], hour_disc[_h], hour_cycle[_h], hour_fail[_h])
        for _h in all_hours
    ]

    # Top 10: primary sort = full cycles desc, secondary = connections desc.
    # These are the "busiest" / "most-active" connection moments in the trace.
    top_hours = sorted(hour_rows, key=lambda x: (x[3], x[1]), reverse=True)[:10]

    print(
        f"[+] Summary: {total_connects} connects, {total_disconnects} disconnects, "
        f"{total_errors} errors, {unique_ssids} SSIDs, "
        f"{total_new_connections} new-connection SSID switches."
    )

    return {
        "total_attempts":        total_attempts,
        "total_connects":        total_connects,
        "total_disconnects":     total_disconnects,
        "total_errors":          total_errors,
        "total_new_connections": total_new_connections,
        "unique_ssids":          unique_ssids,
        "network_adapters":  network_adapters,
        "local_mac_address": local_mac_address,
        "avg_conn_interval": avg_interval,
        "min_conn_interval": min_interval,
        "max_conn_interval": max_interval,
        "error_by_type":     dict(error_by_type),   # Convert from defaultdict for cleaner repr
        "all_hour_rows":     hour_rows,
        "top_hours":         top_hours,
    }
