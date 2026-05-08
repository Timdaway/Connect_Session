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
8002  – Connection aborted / cancelled before completion
8004  – Association with the access point failed
8015  – Connection attempt timed out (no peer response / auth timeout)
8020  – Network rejected the connection or is out of range
8021  – Peer-to-peer / Wi-Fi Direct group-owner negotiation failed
8027  – Network not available (SSID not found, bad auth mode, driver error)
11006 – Wireless security handshake stopped (802.1X / WPA / WPA2 failure)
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
    8002:  "Connection aborted – the wireless connection attempt was stopped or cancelled before completing",
    8004:  "Association failed – could not associate with the wireless access point (AP rejected or timeout)",
    8015:  "Connection attempt failed – no response from peer or authentication timed out",
    8020:  "Wireless network connection was rejected or the network is out of range",
    8021:  "Peer-to-peer / group-owner negotiation failed",
    8027:  "Network not available – SSID not found, unsupported auth mode, or driver error",
    11006: "Wireless security stopped – 802.1X / WPA / WPA2 authentication or key-exchange error",
}
