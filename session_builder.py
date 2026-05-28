"""
session_builder.py
------------------
Step 3 – Correlate raw events into session records and failure records.

Session matching logic
~~~~~~~~~~~~~~~~~~~~~~
Events are processed in chronological order using two "pending" dictionaries
(keyed by SSID) that track open connection attempts and successes:

  pending_8000[ssid]  – the most-recent un-resolved Event 8000 for an SSID
  pending_8001[ssid]  – the most-recent un-resolved Event 8001 for an SSID

Rules
-----
  8000 (attempt)  →  8001 (success)   same SSID
      Connection-success interval = 8001.timestamp - 8000.timestamp

  8001 (success)  →  8003 (disconnect)  same SSID
      Stay duration = 8003.timestamp - 8001.timestamp
      Session status changes "connected"  →  "disconnected"

  8000 (attempt)  →  failure event (8002/8004/..)   same SSID
      Failure is printed to the console and stored in failure_records.
      The pending 8000 entry is cleared so the next 8000 starts fresh.

  8003 with no matching open 8001
      Stored as an orphan session with status="disconnect_only" so nothing
      is silently lost from the report.

Returns
-------
  sessions        : list[dict]   – one entry per connect/disconnect cycle
  failure_records : list[dict]   – one entry per failure event after a 8000
"""

from event_definitions import FAILURE_EVENT_IDS, FAILURE_EVENT_DESCRIPTIONS
from helpers import fmt_td


def build_sessions(events: list[dict]) -> tuple[list[dict], list[dict]]:
    """
    Iterate the chronologically sorted *events* list and build session and
    failure records according to the matching rules described in the module
    docstring.

    Parameters
    ----------
    events : list[dict]
        Output of log_parser.parse_log().

    Returns
    -------
    sessions : list[dict]
        One dict per connect/disconnect cycle (or orphan disconnect).
        Keys:
            computer, adapter, ssid,
            event_8000_ts      (datetime | None),
            event_8001_ts      (datetime | None),
            event_8003_ts      (datetime | None),
            conn_success_interval (timedelta | None),
            stay_duration         (timedelta | None),
            is_new_connection     (bool) – True when this Event 8000 targeted a
                                           different SSID than the previous 8000,
                                           indicating a deliberate network switch.
            status                (str: "connected" | "disconnected" | "disconnect_only")

    failure_records : list[dict]
        One dict per failure event that followed an open Event 8000.
        Keys:
            computer, adapter, ssid,
            event_8000_ts      (datetime | None),
            failure_event_id   (int),
            failure_ts         (datetime | None),
            elapsed_after_8000 (str HH:MM:SS or "N/A"),
            description        (str),
            failure_reason     (str),
            reason_code        (str)
    """
    sessions:        list[dict] = []
    failure_records: list[dict] = []

    # Pending connection attempts keyed by SSID:
    #   8000 entries wait here until matched with 8001 or a failure event.
    pending_8000: dict[str, dict] = {}

    # Pending successful connections keyed by SSID:
    #   8001 entries wait here until matched with 8003 (disconnect).
    pending_8001: dict[str, dict] = {}

    # Track the SSID from the most-recent Event 8000 so we can detect
    # when the next 8000 targets a *different* SSID ("New Connection").
    prev_8000_ssid: str | None = None

    for ev in events:
        ssid = ev["ssid"]
        eid  = ev["event_id"]

        # ── Event 8000: new connection attempt ──────────────────────────────
        if eid == 8000:
            # Mark whether this attempt is targeting a different SSID than
            # the immediately preceding Event 8000 (i.e. a "New Connection").
            ev["is_new_connection"] = (
                prev_8000_ssid is not None and ssid != prev_8000_ssid
            )
            prev_8000_ssid = ssid

            # Overwrite any previously open attempt for this SSID.
            # This handles the case where an attempt was abandoned without
            # triggering a failure event (e.g. driver-level silent retry).
            pending_8000[ssid] = ev

        # ── Failure events: 8002, 8004, 8015, 8020, 8021, 8027, 11006 ──────
        elif eid in FAILURE_EVENT_IDS:
            attempt = pending_8000.get(ssid)

            # Ignore spurious failure events that have no open 8000 context.
            if not attempt:
                continue

            description = FAILURE_EVENT_DESCRIPTIONS.get(eid, "Unknown failure event")
            raw_reason  = ev["failure_reason"] or "(no reason text in log)"
            reason_code = ev["reason_code"]     or "N/A"

            # Calculate how long after the attempt the failure occurred.
            elapsed = (
                fmt_td(ev["timestamp"] - attempt["timestamp"])
                if ev["timestamp"] and attempt["timestamp"]
                else "N/A"
            )

            # ── Print structured failure notice to the console ────────────
            print()
            print(f"  [FAILURE] Event {eid} detected after Event 8000")
            print(f"    SSID          : {ssid}")
            print(f"    Computer      : {ev['computer']}")
            print(f"    Adapter       : {ev['adapter']}")
            print(f"    Event 8000 @  : {attempt['timestamp']}")
            print(f"    Failure @     : {ev['timestamp']}")
            print(f"    Elapsed       : {elapsed}")
            print(f"    Description   : {description}")
            print(f"    Failure Reason: {raw_reason}")
            print(f"    Reason Code   : {reason_code}")

            # ── Store full detail for Excel / HTML failure tab ────────────
            failure_records.append({
                "computer":           ev["computer"],
                "adapter":            ev["adapter"],
                "ssid":               ssid,
                "event_8000_ts":      attempt["timestamp"],
                "failure_event_id":   eid,
                "failure_ts":         ev["timestamp"],
                "raw_failure_ts":     ev.get("raw_date_str", ""),
                "elapsed_after_8000": elapsed,
                "description":        description,
                "failure_reason":     raw_reason,
                "reason_code":        reason_code,
            })

            # The attempt has definitively failed; remove it so that the next
            # Event 8000 on this SSID starts a clean context.
            pending_8000.pop(ssid, None)

        # ── Event 8001: connection successful ────────────────────────────────
        elif eid == 8001:
            # Register this success so a later 8003 can close the session.
            pending_8001[ssid] = ev

            # Pop the matching 8000 attempt (if any) and compute the interval.
            conn_attempt          = pending_8000.pop(ssid, None)
            conn_success_interval = None
            if conn_attempt and conn_attempt["timestamp"] and ev["timestamp"]:
                conn_success_interval = ev["timestamp"] - conn_attempt["timestamp"]

            # Open a new session entry; event_8003_ts and stay_duration will
            # be filled in when the corresponding 8003 arrives.
            sessions.append({
                "computer":              ev["computer"],
                "adapter":               ev["adapter"],
                "ssid":                  ssid,
                # Event 8000 fields
                "event_8000_ts":         conn_attempt["timestamp"] if conn_attempt else None,
                "event_8000_id":         conn_attempt["event_id"] if conn_attempt else None,
                "event_8000_desc":       conn_attempt.get("description", "") if conn_attempt else "",
                "event_8000_raw_ts":     conn_attempt.get("raw_date_str", "") if conn_attempt else "",
                # Whether this 8000 targeted a different SSID than the previous 8000
                "is_new_connection":     conn_attempt.get("is_new_connection", False) if conn_attempt else False,
                # Event 8001 fields
                "event_8001_ts":         ev["timestamp"],
                "event_8001_id":         ev["event_id"],
                "event_8001_desc":       ev.get("description", ""),
                "event_8001_raw_ts":     ev.get("raw_date_str", ""),
                # Event 8003 fields (filled in when 8003 arrives)
                "event_8003_ts":         None,
                "event_8003_id":         None,
                "event_8003_desc":       "",
                "event_8003_raw_ts":     "",
                "conn_success_interval": conn_success_interval,
                "stay_duration":         None,   # Filled in when Event 8003 arrives
                "status":                "connected",
            })

        # ── Event 8003: disconnected ──────────────────────────────────────────
        elif eid == 8003:
            # Walk backward through the sessions list to find the most-recent
            # open ("connected") session for this SSID.  Walking in reverse
            # ensures we match the correct session when the same SSID has
            # multiple connection cycles in the log.
            matched = None
            for sess in reversed(sessions):
                if sess["ssid"] == ssid and sess["status"] == "connected":
                    matched = sess
                    break

            if matched and matched["event_8001_ts"] and ev["timestamp"]:
                # Close the session: record the disconnect time and stay duration.
                matched["event_8003_ts"]      = ev["timestamp"]
                matched["event_8003_id"]      = ev["event_id"]
                matched["event_8003_desc"]    = ev.get("description", "")
                matched["event_8003_raw_ts"]  = ev.get("raw_date_str", "")
                matched["stay_duration"]      = ev["timestamp"] - matched["event_8001_ts"]
                matched["status"]             = "disconnected"
            else:
                # No open session found – record as an orphan disconnect.
                sessions.append({
                    "computer":              ev["computer"],
                    "adapter":               ev["adapter"],
                    "ssid":                  ssid,
                    "event_8000_ts":         None,
                    "event_8000_id":         None,
                    "event_8000_desc":       "",
                    "event_8000_raw_ts":     "",
                    "is_new_connection":     False,
                    "event_8001_ts":         None,
                    "event_8001_id":         None,
                    "event_8001_desc":       "",
                    "event_8001_raw_ts":     "",
                    "event_8003_ts":         ev["timestamp"],
                    "event_8003_id":         ev["event_id"],
                    "event_8003_desc":       ev.get("description", ""),
                    "event_8003_raw_ts":     ev.get("raw_date_str", ""),
                    "conn_success_interval": None,
                    "stay_duration":         None,
                    "status":                "disconnect_only",
                })

            # The SSID is now disconnected; clear the pending_8001 entry.
            pending_8001.pop(ssid, None)

    print(
        f"\n[+] Built {len(sessions)} session records, "
        f"{len(failure_records)} failure records."
    )
    return sessions, failure_records
