"""
WRT_Dump.py
---------------
Step 7

Action 1 : open Command Prompt with Administrator privileges to path : C:\Program Files\Intel\WRT2 and run this script
Action 2 : run command : cde dump_collect
Action 3 : wait for 10s and run command: cde generate_report
Action 4 : create a new folder at C:\Temp , folder naming with DUT "Syetem Name" and system date and time 
           Add assertion : Create new folder at C:\Temp successfully
           Add assertion : Create new folder at C:\Temp fail

Action 5 : copy the latest zip file from path : C:\OSData\SystemData\Temp\WRT2G\Reports and upload to Action 4 new created folder 
              Add assertion : copy latest WRT zip file to Action 4 new created folder successfully
              Add assertion : copy latest WRT zip file to Action 4 new created folder fail

Action 6 : copy log_exporter.py Step 1 WLANAutoConfig.xml , excel_writer.py Step 5 excel and html_writer.py Step 6 html to Action 4 new created folder
                Add assertion : copy WLANAutoConfig.xml file to Action 4 new created folder successfully
                Add assertion : copy WLANAutoConfig.xml file to Action 4 new created folder fail
                Add assertion : copy excel file to Action 4 new created folder successfully
                Add assertion : copy excel file to Action 4 new created folder fail
                Add assertion : copy html file to Action 4 new created folder successfully
                Add assertion : copy html file to Action 4 new created folder fail


Action 7 : Connect to share folder path : \\ger.corp.intel.com\ec\proj\ha\ICG\WIFI\Timdaway_Upload
           Credentials are NOT hard-coded. On first run the user is prompted
           to enter their own Username/Password via the GUI credential dialog.
           On a successful connection the profile is saved to Windows Credential
           Manager (cmdkey) and reused silently on future runs.
           If the saved credential is rejected by the server it is cleared
           automatically and the user is prompted to re-enter.
           Add assertion : connect to Timdaway_Upload share folder successfully
           Add assertion : connect to Timdaway_Upload share folder fail
           If Log-in fail, ask user to re-input correct credential and try to connect again until success or user choose to exit

Action 8 : Copy Action 4 new created folder include Action 5~6 files to \\ger.corp.intel.com\ec\proj\ha\ICG\WIFI\Timdaway_Upload
           Add assertion : upload new Log folder to Timdaway_Upload successfully
           Add assertion : upload new Log folder to Timdaway_Upload fail

"""

import ctypes
import glob
import os
import shutil
import socket
import subprocess
import sys
import time
from datetime import datetime

from config import LOG_PATH, OUTPUT_EXCEL, OUTPUT_HTML

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------
CDE_WORK_DIR = r"C:\Program Files\Intel\WRT2"
LOCAL_TEMP   = r"C:\Temp"
WRT_REPORTS  = r"C:\OSData\SystemData\Temp\WRT2G\Reports"
SHARE_PATH   = r"\\ger.corp.intel.com\ec\proj\ha\ICG\WIFI\Timdaway_Upload"
# Credential target used with Windows Credential Manager (cmdkey).
# This is the hostname portion of SHARE_PATH and must match what cmdkey stores.
CRED_TARGET  = "ger.corp.intel.com"


# ---------------------------------------------------------------------------
# Action 1 – Elevation helpers
# ---------------------------------------------------------------------------

def _is_admin() -> bool:
    try:
        return bool(ctypes.windll.shell32.IsUserAnAdmin())
    except Exception:
        return False


def _ensure_admin() -> None:
    """Re-launch with UAC elevation if not already running as Administrator."""
    if not _is_admin():
        print("[!] Not running as Administrator – requesting elevation via UAC ...")
        script = os.path.abspath(sys.argv[0])
        ret = ctypes.windll.shell32.ShellExecuteW(
            None, "runas", sys.executable, f'"{script}"', CDE_WORK_DIR, 1
        )
        if ret <= 32:
            sys.exit("[ERROR] Elevation failed. Please rerun as Administrator.")
        sys.exit(0)
    else:
        os.chdir(CDE_WORK_DIR)
        print(f"[*] Action 1 – Working directory set to: {CDE_WORK_DIR}")


# ---------------------------------------------------------------------------
# Action 2 & 3 – CDE commands
# ---------------------------------------------------------------------------

def _run_cde_commands() -> None:
    """
    Action 2 : run 'cde dump_collect'
    Action 3 : wait 10 s then run 'cde generate_report'
    """
    print("[*] Action 2 – Running: cde dump_collect ...")
    subprocess.run("cde dump_collect", shell=True, check=True, cwd=CDE_WORK_DIR)

    print("[*] Action 3 – Waiting 10 s before generate_report ...")
    time.sleep(10)

    print("[*] Action 3 – Running: cde generate_report ...")
    subprocess.run("cde generate_report", shell=True, check=True, cwd=CDE_WORK_DIR)


# ---------------------------------------------------------------------------
# Action 4 – Create local staging folder at C:\Temp
# ---------------------------------------------------------------------------

def _create_local_folder() -> str | None:
    """
    Create  C:\\Temp\\<SystemName>_<YYYYMMDD_HHMMSS>  as the local staging folder.

    Assertion : Create new folder at C:\\Temp successfully
    Assertion : Create new folder at C:\\Temp fail
    """
    system_name = socket.gethostname()
    timestamp   = datetime.now().strftime("%Y%m%d_%H%M%S")
    folder_name = f"{system_name}_{timestamp}"
    local_folder = os.path.join(LOCAL_TEMP, folder_name)
    try:
        os.makedirs(local_folder, exist_ok=True)
        print(f"[PASS] Create new folder at C:\\Temp successfully: {local_folder}")
        return local_folder
    except Exception as exc:
        print(f"[FAIL] Create new folder at C:\\Temp fail\n       {exc}")
        return None


# ---------------------------------------------------------------------------
# Action 5 – Copy latest WRT zip to local staging folder
# ---------------------------------------------------------------------------

def _copy_wrt_zip(local_folder: str) -> None:
    """
    Find the newest .zip in WRT_REPORTS and copy it to the local staging folder.

    Assertion : copy latest WRT zip file to Action 4 new created folder successfully
    Assertion : copy latest WRT zip file to Action 4 new created folder fail
    """
    zips = glob.glob(os.path.join(WRT_REPORTS, "*.zip"))
    if not zips:
        print(
            f"[FAIL] copy latest WRT zip file to Action 4 new created folder fail\n"
            f"       No .zip files found in {WRT_REPORTS}"
        )
        return

    latest_zip = max(zips, key=os.path.getmtime)
    try:
        shutil.copy2(latest_zip, local_folder)
        print(
            f"[PASS] copy latest WRT zip file to Action 4 new created folder successfully"
            f" ({os.path.basename(latest_zip)})"
        )
    except Exception as exc:
        print(
            f"[FAIL] copy latest WRT zip file to Action 4 new created folder fail\n"
            f"       {exc}"
        )


# ---------------------------------------------------------------------------
# Action 6 – Copy analysis files to local staging folder
# ---------------------------------------------------------------------------

def _copy_file(src: str, label: str, local_folder: str) -> None:
    """
    Copy a single file to the local staging folder and print a pass/fail assertion.

    Assertion : copy <label> file to Action 4 new created folder successfully
    Assertion : copy <label> file to Action 4 new created folder fail
    """
    if not os.path.isfile(src):
        print(
            f"[FAIL] copy {label} file to Action 4 new created folder fail\n"
            f"       Source not found: {src}"
        )
        return
    try:
        shutil.copy2(src, local_folder)
        print(
            f"[PASS] copy {label} file to Action 4 new created folder successfully"
            f" ({os.path.basename(src)})"
        )
    except Exception as exc:
        print(
            f"[FAIL] copy {label} file to Action 4 new created folder fail\n"
            f"       {exc}"
        )


# ---------------------------------------------------------------------------
# Credential helpers – Windows Credential Manager (cmdkey)
# ---------------------------------------------------------------------------

def _has_saved_credential() -> bool:
    """Return True if a credential for CRED_TARGET exists in Windows Credential Manager."""
    result = subprocess.run(
        ["cmdkey", f"/list:{CRED_TARGET}"],
        capture_output=True, text=True,
    )
    return CRED_TARGET.lower() in result.stdout.lower()


def _get_saved_username() -> str | None:
    """
    Return the username stored in Windows Credential Manager for CRED_TARGET,
    or None if no credential profile is saved.
    Used by app_ui._ask_credentials() to pre-fill the Username field.
    """
    result = subprocess.run(
        ["cmdkey", f"/list:{CRED_TARGET}"],
        capture_output=True, text=True,
    )
    for line in result.stdout.splitlines():
        stripped = line.strip()
        if stripped.lower().startswith("user:"):
            return stripped.split(":", 1)[1].strip()
    return None


def _save_credential(user: str, password: str) -> None:
    """Save user/password for CRED_TARGET to Windows Credential Manager."""
    subprocess.run(
        ["cmdkey", f"/add:{CRED_TARGET}", f"/user:{user}", f"/pass:{password}"],
        capture_output=True,
    )
    print(f"[+] Credentials for {CRED_TARGET} saved to Windows Credential Manager.")
    print(f"[+] Future runs will connect silently. Clear via: cmdkey /delete:{CRED_TARGET}")


def _delete_credential() -> None:
    """Remove the saved credential for CRED_TARGET from Windows Credential Manager."""
    subprocess.run(["cmdkey", f"/delete:{CRED_TARGET}"], capture_output=True)
    print(f"[*] Expired/invalid credential for {CRED_TARGET} removed from Credential Manager.")


# ---------------------------------------------------------------------------
# Action 7 – Connect to Timdaway_Upload share (with credential profile)
# ---------------------------------------------------------------------------

def _connect_share() -> bool:
    """
    Mount Timdaway_Upload share via 'net use'.

    Credential profile behaviour
    ~~~~~~~~~~~~~~~~~~~~~~~~~~~~
    • If Windows Credential Manager already holds a valid entry for
      CRED_TARGET the connection is attempted silently (no user prompt).
    • On the very first run (or after a credential is deleted/expires)
      the attempt will fail; the user is then prompted via the GUI
      credential dialog to enter their own Username and Password.
    • After a successful connection with user-supplied credentials the
      profile is saved to Windows Credential Manager so subsequent runs
      connect silently without any prompt.
    • If the server rejects the saved credential it is automatically
      deleted and the user is asked to re-enter.

    Assertion : connect to Timdaway_Upload share folder successfully
    Assertion : connect to Timdaway_Upload share folder fail
    """
    user:     str | None = None
    password: str | None = None

    while True:
        # Disconnect any stale mapping first (ignore errors).
        subprocess.run(
            ["net", "use", SHARE_PATH, "/delete", "/yes"],
            capture_output=True,
        )

        if user and password:
            # Use credentials explicitly supplied by the user this iteration.
            cmd = [
                "net", "use", SHARE_PATH,
                f"/user:{user}", password,
                "/persistent:no",
            ]
        else:
            # No explicit credentials supplied this iteration.
            # Windows will automatically use any matching entry saved in
            # Credential Manager (from a previous successful run) or fall
            # back to the current domain / SSO session.
            cmd = ["net", "use", SHARE_PATH, "/persistent:no"]

        result = subprocess.run(cmd, capture_output=True, text=True)

        if result.returncode == 0:
            if user and password:
                # Persist the working credentials for future silent logins.
                _save_credential(user, password)
            print("[PASS] connect to Timdaway_Upload share folder successfully")
            return True

        print(
            f"[FAIL] connect to Timdaway_Upload share folder fail\n"
            f"       {result.stderr.strip()}"
        )

        # If a previously-saved credential was tried and failed, remove it.
        if _has_saved_credential():
            _delete_credential()

        # Ask the user whether to retry with new credentials or exit.
        # In GUI mode this is routed through app_ui._ui_input → _ask_retry dialog.
        choice = input(
            "\n  [?] Connection failed. Options:\n"
            "      1 – Enter credentials and retry\n"
            "      2 – Exit\n"
            "  Enter choice [1/2]: "
        ).strip()

        if choice != "1":
            print("[*] User chose to exit. Aborting upload.")
            return False

        # In GUI mode this single prompt is routed to _ask_credentials(),
        # which shows a combined username + password dialog and returns
        # the two values joined by a null-byte separator (\x00).
        # In headless / CLI mode a plain "user\x00password" string is expected.
        raw = input("__CREDENTIALS_NEEDED__").strip()
        if "\x00" in raw:
            user, _, password = raw.partition("\x00")
        else:
            # Fallback for CLI usage: prompt individually via stdin.
            user     = input("  Enter username (e.g. GAR\\<IT User Name>): ").strip()
            password = input("  Enter password: ").strip()


# ---------------------------------------------------------------------------
# Action 8 – Copy local staging folder to Timdaway_Upload share
# ---------------------------------------------------------------------------

def _upload_folder_to_share(local_folder: str) -> None:
    """
    Copy the entire local staging folder (and all its contents) to the
    Timdaway_Upload share.

    Assertion : upload new Log folder to Timdaway_Upload successfully
    Assertion : upload new Log folder to Timdaway_Upload fail
    """
    dest = os.path.join(SHARE_PATH, os.path.basename(local_folder))
    try:
        shutil.copytree(local_folder, dest, dirs_exist_ok=True)
        print(
            f"[PASS] upload new Log folder to Timdaway_Upload successfully"
            f" ({os.path.basename(local_folder)})"
        )
    except Exception as exc:
        print(f"[FAIL] upload new Log folder to Timdaway_Upload fail\n       {exc}")


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main() -> None:
    # Action 1 – ensure elevated process and set working directory
    _ensure_admin()

    # Action 2 & 3 – CDE dump + report
    _run_cde_commands()

    # Action 4 – create local staging folder at C:\Temp
    local_folder = _create_local_folder()
    if local_folder is None:
        sys.exit(1)

    # Action 5 – copy latest WRT zip to local staging folder
    _copy_wrt_zip(local_folder)

    # Action 6 – copy WLANAutoConfig.xml, Excel, HTML to local staging folder
    _copy_file(LOG_PATH,     "WLANAutoConfig.xml", local_folder)
    _copy_file(OUTPUT_EXCEL, "excel",              local_folder)
    _copy_file(OUTPUT_HTML,  "html",               local_folder)

    # Action 7 – connect to Timdaway_Upload share (retry on failure)
    if not _connect_share():
        sys.exit(1)

    # Action 8 – copy local staging folder to share
    _upload_folder_to_share(local_folder)

    print("\n[*] Step 7 complete – all uploads finished.")


if __name__ == "__main__":
    main()
