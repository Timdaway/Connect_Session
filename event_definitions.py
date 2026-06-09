"""
event_definitions.py
--------------------
Defines the WLAN-AutoConfig event IDs of interest and their human-readable
descriptions.  Centralising them here means every other module imports from
one single place – no duplication, easy to extend.

WLAN-AutoConfig event overview
~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
8000  – Connection attempt started              (always the first event in a cycle)
8001  – Connection successful                   (handshake and auth completed)
8003  – Disconnected from network               (normal or unexpected disconnect)

Failure / error events (can appear after 8000 instead of 8001):
8002  – WLAN AutoConfig service failed to connect to a wireless network
8004  – 802.1X authentication failed – failed to connect to a wireless network because of an 802.1X authentication failure
8015  – Limited network connection – Trigger automatic recovery or reset of your wireless adapter to restore internet connection
8020  – Authentication failure (802.1X security RADIUS server rejected your computer's login credentials)
8021  – 802.1X authentication process was forcibly terminated by the server or the client during an active connection
8027  – EAP method rejected/terminated (Unsupported or invalid EAP method)
11006 – Wireless connection attempt failed due to a security or authentication error
"""

# ---------------------------------------------------------------------------
# Failure event ID set
# Used as a fast membership test: `if event_id in FAILURE_EVENT_IDS`
# ---------------------------------------------------------------------------
FAILURE_EVENT_IDS: set[int] = {8002, 8004, 8015, 8020, 8021, 8027, 11006}

# ---------------------------------------------------------------------------
# Human-readable descriptions keyed by event ID
# Shown in:
#   • Console output when a failure is detected during session building
#   • "Connection Failures" sheet in the Excel workbook
#   • "Connection Failures" tab in the HTML report
# ---------------------------------------------------------------------------
FAILURE_EVENT_DESCRIPTIONS: dict[int, str] = {
    8002:  "WLAN AutoConfig service failed to connect to a wireless network",
    8004:  "802.1X authentication failed – failed to connect to a wireless network because of an 802.1X authentication failure",
    8015:  "Limited network connection – Trigger automatic recovery or reset of your wireless adapter to restore internet connection",
    8020:  "Authentication failure (802.1X security RADIUS server rejected your computer's login credentials)",
    8021:  "802.1X authentication process was forcibly terminated by the server or the client during an active connection",
    8027:  "EAP method rejected/terminated (Unsupported or invalid EAP method)",
    11006: "Wireless connection attempt failed due to a security or authentication error",
}
