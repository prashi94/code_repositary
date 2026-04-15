# -*- coding: utf-8 -*-
"""
SSIS VS Automation

Included behaviors:
- LOCK: If lock file exists -> skip (atomic lock, race-proof).
- Build always treated as success.
- Always press F5 and continue (never fail precheck on DtsDebugHost).
- Files_found alerts are delayed: sent ONLY together with VS-running-after-10s email.
- CANCEL detection added:
  1) If DtsDebugHost was seen running then disappears -> CANCELLED (Debug host stopped)
  2) If VS window disappears -> CANCELLED (VS closed by user)
  3) If no progress for a while (no new output + no debughost) -> CANCELLED (No progress)
- Teams Workflows webhook group chat notifications (Adaptive Cards), best-effort.
- Email AND Teams notifications both include:
    Input files (In_Process), Loaded files (Loaded), Error files with first line preview.
"""

import os, sys, time, json, re, signal, subprocess, logging
from datetime import datetime
from logging.handlers import RotatingFileHandler

try:
    import msvcrt
except Exception:
    msvcrt = None

from pywinauto.application import Application
from pywinauto.keyboard import send_keys
from pywinauto import Desktop

try:
    from pywinauto import clipboard as pw_clipboard
except Exception:
    pw_clipboard = None

try:
    import pythoncom
except Exception:
    pythoncom = None

import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText

import urllib.request

# =============================== CONFIG ===============================
MONITOR_PATH  = r"\\usmkevfile002\shared005\CSM-Contracts-MKE\IBE Upload\In_Process"
LOADED_PATH   = r"\\usmkevfile002\shared005\CSM-Contracts-MKE\IBE Upload\Loaded"
ERROR_PATH    = r"\\usmkevfile002\shared005\CSM-Contracts-MKE\IBE Upload\Error"

SOLUTION_FILE = r"C:\Users\NBatra\Desktop\SFA_DataQuality_CSM\SFA_DataQuality_CSMSSIS\SFA_DataQuality_CSMSSIS.sln"
DTSX_FILENAME = "IBETool_Golden_BICOE_with_MasterTables_Rev1.dtsx"

WAIT_AFTER_FILES_SECONDS       = 5
VS_RUNNING_EMAIL_DELAY_SECONDS = 10

LOCK_FILE = r"C:\Users\PT3\use_ssis\ssis_automation.lock"

SMTP_SERVER  = "USMKESRV7802"
SMTP_PORT    = 25
SENDER_EMAIL = "prashanth.t@rockwellautomation.com"

MAIL_GROUPS = {
    "admin":         {"to": ["prashanth.t@rockwellautomation.com"], "cc": ["Nainakshi.Batra@rockwellautomation.com"]},
    "files_found":   {"to": [], "cc": []},
    "vs_running":    {"to": [], "cc": []},
    "success":       {"to": ["prashanth.t@rockwellautomation.com"], "cc": ["Nainakshi.Batra@rockwellautomation.com"]},
    "error":         {"to": ["prashanth.t@rockwellautomation.com"], "cc": ["Nainakshi.Batra@rockwellautomation.com"]},
    "precheck_fail": {"to": [], "cc": []},
}

LOG_DIR         = r"C:\Users\PT3\use_ssis\logs"
RUN_SUMMARY_DIR = r"C:\Users\PT3\use_ssis\run_summaries"
STATUS_DIR      = r"C:\Users\PT3\use_ssis\ssis_status"

MAX_RUNTIME_SECONDS  = 4 * 3600
POLL_SECONDS         = 15
HEARTBEAT_SECONDS    = 60

STOP_DEBUGGING_AFTER_STATUS  = True
FORCE_KILL_DEBUGHOST_ON_STOP = True

VS_WINDOW_MISS_LIMIT   = 5
CLIPBOARD_COPY_RETRIES = 3

SEND_FILES_FOUND_EMAIL = True
SEND_VS_RUNNING_EMAIL  = True

BUILD_SOLUTION_BEFORE_F5 = True
BUILD_WAIT_SECONDS       = 30

F5_RETRY_ATTEMPTS      = 3
F5_RETRY_SLEEP_SECONDS = 1.5

TIMEOUT_NOTIFY_INTERVAL_SECONDS  = 3600
CONTINUOUS_TIMEOUT_NOTIFICATIONS = True

DEBUGHOST_MISSING_STREAK_LIMIT  = 3
NO_PROGRESS_GRACE_SECONDS       = 120
NO_PROGRESS_START_AFTER_SECONDS = 60

# ===================== TEAMS WORKFLOWS WEBHOOK CONFIG =====================
WORKFLOW_CHAT_NAME = "Monthly 1:1 with Sanchari Ray"

WORKFLOW_WEBHOOKS = {
    "Monthly 1:1 with Sanchari Ray": (
        "https://default855b093e734045c79f0c9615041589.3e.environment.api.powerplatform.com:443"
        "/powerautomate/automations/direct/workflows/fe2aa7c9db8243d5aa23f4baee43bd05"
        "/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0"
        "&sig=F0OOZlnLrc7dmsfbOkI7HOGt-i5hc1nhy6VcP7Nz5M4"
    ),
}

SEND_WORKFLOW_NOTIFICATIONS = True
WORKFLOW_NOTIFY_ON = {
    "files_found":   True,
    "precheck_fail": False,
    "build_fail":    False,
    "f5_fail":       False,
    "vs_running":    False,
    "timeout":       False,
    "success":       True,
    "error":         True,
    "cancelled":     True,
}

# =============================== STATE ===============================
DEBUG_STARTED        = False
status_file          = None
INTERRUPT_REQUESTED  = False
INTERRUPT_LOGGED     = False
INTERRUPT_REASON     = ""
BASELINE_LINES       = 0
LAST_FINISHED_STATUS = None
LAST_GOOD_TEXT       = ""
LAST_GOOD_TS         = 0.0
LOCK_ACQUIRED        = False

# =============================== LOGGING ===============================
def setup_logging():
    os.makedirs(LOG_DIR, exist_ok=True)
    lg = logging.getLogger("vs_ssis")
    lg.setLevel(logging.INFO)
    handler = RotatingFileHandler(
        os.path.join(LOG_DIR, "automation_vs.log"),
        maxBytes=5_000_000,
        backupCount=5
    )
    handler.setFormatter(logging.Formatter("%(asctime)s %(levelname)s: %(message)s"))
    if not lg.handlers:
        lg.addHandler(handler)
    else:
        lg.handlers = [handler]
    return lg

logger = setup_logging()
os.makedirs(RUN_SUMMARY_DIR, exist_ok=True)
os.makedirs(STATUS_DIR, exist_ok=True)

def log_status(msg: str):
    global status_file
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    if status_file:
        try:
            with open(status_file, "a", encoding="utf-8") as f:
                f.write(f"[{now}] {msg}\n")
        except Exception:
            pass
    print(msg)
    logger.info(msg)

def format_duration(started_at, ended_at):
    try:
        fmt = "%Y-%m-%d %H:%M:%S"
        s = datetime.strptime(started_at, fmt)
        e = datetime.strptime(ended_at, fmt)
        d = e - s
        secs = int(d.total_seconds())
        h, m, s2 = secs // 3600, (secs % 3600) // 60, secs % 60
        return f"{h:02d}:{m:02d}:{s2:02d}"
    except Exception:
        return "N/A"

def write_run_summary(status, reason=None, started=None, ended=None, files=None, terminal_line=None):
    duration = format_duration(started, ended) if started and ended else "N/A"
    now  = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    path = os.path.join(RUN_SUMMARY_DIR, f"run_{now}.json")
    payload = {
        "status":        status,
        "reason":        reason or "",
        "terminal_line": terminal_line or "",
        "started_at":    started or "",
        "ended_at":      ended or "",
        "duration":      duration,
        "package":       DTSX_FILENAME,
        "engine":        "VisualStudio",
        "files":         files or [],
    }
    with open(path, "w", encoding="utf-8") as f:
        json.dump(payload, f, indent=2)
    return path

# =============================== FILE HELPERS ===============================
def list_files_in_path(folder_path):
    """Return sorted list of filenames in a UNC/local folder. Returns [] on error."""
    try:
        return sorted(os.listdir(folder_path))
    except Exception as e:
        log_status(f"[FileList] Could not list '{folder_path}': {e}")
        return []

def read_first_line_of_file(folder_path, filename):
    """Read the first non-empty line of a file. Returns descriptive string on error."""
    try:
        full_path = os.path.join(folder_path, filename)
        with open(full_path, "r", encoding="utf-8", errors="replace") as fh:
            for line in fh:
                line = line.strip()
                if line:
                    return line
    except Exception as e:
        return f"(Could not read file: {e})"
    return "(empty file)"

def collect_file_info(status):
    """
    Collect Input, Loaded, and Error file details based on job status.
    Returns a dict with keys: input_files, loaded_files, error_files, error_previews.
    error_previews is a dict of {filename: first_line}.
    Loaded/Error are only read when status warrants it (SUCCEEDED or FAILED).
    """
    loaded_files   = []
    error_files    = []
    error_previews = {}

    if status in ("SUCCEEDED", "FAILED"):
        loaded_files = list_files_in_path(LOADED_PATH)
        error_files  = list_files_in_path(ERROR_PATH)
        error_previews = {
            f: read_first_line_of_file(ERROR_PATH, f) for f in error_files
        }

    return {
        "loaded_files":   loaded_files,
        "error_files":    error_files,
        "error_previews": error_previews,
    }

# ===================== TEAMS WORKFLOWS (Adaptive Card) =====================
def _workflow_url():
    name = (WORKFLOW_CHAT_NAME or "").strip()
    return (WORKFLOW_WEBHOOKS.get(name) or "").strip()

def _status_color(event_type: str) -> str:
    return {
        "success":       "good",
        "error":         "attention",
        "precheck_fail": "attention",
        "timeout":       "warning",
        "cancelled":     "warning",
        "files_found":   "accent",
        "vs_running":    "accent",
    }.get(event_type, "default")

def _format_file_list_for_teams(files):
    """Format a file list as a single string for Teams FactSet values."""
    if not files:
        return "(none)"
    return "\n".join(files)

def _format_error_files_for_teams(error_files, error_previews):
    """
    Format error files with their first-line previews for Teams FactSet.
    Each entry: filename | first line
    """
    if not error_files:
        return "(none)"
    parts = []
    for f in error_files:
        preview = error_previews.get(f, "")
        parts.append(f"{f}\n  → {preview}" if preview else f)
    return "\n".join(parts)

def build_adaptive_card(
    title: str,
    message: str,
    facts: dict = None,
    event_type: str = "default",
    input_files: list = None,
    loaded_files: list = None,
    error_files: list = None,
    error_previews: dict = None,
):
    """
    Build a Teams Adaptive Card with:
    - Status header block
    - Facts table (status details)
    - Separate TextBlocks for Input Files, Loaded Files, Error Files (with first lines)
    """
    facts         = facts or {}
    input_files   = input_files or []
    loaded_files  = loaded_files or []
    error_files   = error_files or []
    error_previews = error_previews or {}

    color = _status_color(event_type)

    body = [
        {
            "type":    "TextBlock",
            "text":    title,
            "weight":  "Bolder",
            "size":    "Medium",
            "color":   color,
            "wrap":    True,
        },
        {
            "type":    "TextBlock",
            "text":    message or "",
            "wrap":    True,
            "spacing": "Small",
            "color":   "Default",
        },
    ]

    # ---- Status facts ----
    fact_items = [{"title": str(k), "value": str(v)} for k, v in facts.items()]
    if fact_items:
        body.append({"type": "FactSet", "facts": fact_items, "spacing": "Medium"})

    # ---- Separator ----
    body.append({"type": "TextBlock", "text": "---", "spacing": "Medium", "color": "Default", "wrap": True})

    # ---- Input files ----
    body.append({
        "type":   "TextBlock",
        "text":   "Input Files (In_Process)",
        "weight": "Bolder",
        "size":   "Small",
        "color":  "Accent",
        "wrap":   True,
        "spacing": "Small",
    })
    body.append({
        "type":      "TextBlock",
        "text":      _format_file_list_for_teams(input_files),
        "wrap":      True,
        "fontType":  "Monospace",
        "size":      "Small",
        "color":     "Default",
        "spacing":   "Small",
    })

    # ---- Loaded files (only if provided) ----
    if loaded_files is not None:
        body.append({
            "type":   "TextBlock",
            "text":   "Loaded Files (Loaded)",
            "weight": "Bolder",
            "size":   "Small",
            "color":  "Good",
            "wrap":   True,
            "spacing": "Small",
        })
        body.append({
            "type":     "TextBlock",
            "text":     _format_file_list_for_teams(loaded_files),
            "wrap":     True,
            "fontType": "Monospace",
            "size":     "Small",
            "color":    "Default",
            "spacing":  "Small",
        })

    # ---- Error files (only if provided) ----
    if error_files is not None:
        body.append({
            "type":   "TextBlock",
            "text":   "Error Files (Error) — first line shown",
            "weight": "Bolder",
            "size":   "Small",
            "color":  "Attention",
            "wrap":   True,
            "spacing": "Small",
        })
        body.append({
            "type":     "TextBlock",
            "text":     _format_error_files_for_teams(error_files, error_previews),
            "wrap":     True,
            "fontType": "Monospace",
            "size":     "Small",
            "color":    "Default",
            "spacing":  "Small",
        })

    card = {
        "$schema": "http://adaptivecards.io/schemas/adaptive-card.json",
        "type":    "AdaptiveCard",
        "version": "1.4",
        "body":    body,
    }
    return card

def build_workflow_payload(card: dict):
    return {
        "type": "message",
        "attachments": [
            {"contentType": "application/vnd.microsoft.card.adaptive", "content": card}
        ],
    }

def post_to_workflow(webhook_url: str, payload: dict) -> str:
    data = json.dumps(payload).encode("utf-8")
    req  = urllib.request.Request(
        webhook_url, data=data, headers={"Content-Type": "application/json"}
    )
    with urllib.request.urlopen(req, timeout=20) as resp:
        return resp.read().decode("utf-8", errors="ignore")

def notify_workflow(
    event_type: str,
    title: str,
    message: str,
    facts: dict = None,
    input_files: list = None,
    loaded_files: list = None,
    error_files: list = None,
    error_previews: dict = None,
):
    """
    Post an Adaptive Card to Teams.
    Includes Input / Loaded / Error file sections when provided.
    """
    if not SEND_WORKFLOW_NOTIFICATIONS:
        return
    if not WORKFLOW_NOTIFY_ON.get(event_type, False):
        return
    url = _workflow_url()
    if not url:
        log_status(f"[Workflows] No webhook URL configured for chat '{WORKFLOW_CHAT_NAME}'. Skipping.")
        return
    try:
        card = build_adaptive_card(
            title          = title,
            message        = message,
            facts          = facts or {},
            event_type     = event_type,
            input_files    = input_files or [],
            loaded_files   = loaded_files,
            error_files    = error_files,
            error_previews = error_previews or {},
        )
        payload = build_workflow_payload(card)
        post_to_workflow(url, payload)
        log_status(f"[Workflows] Posted '{event_type}' to group chat '{WORKFLOW_CHAT_NAME}'.")
    except Exception as e:
        log_status(f"[Workflows] Failed to post message: {e}")

# =============================== LOCK (atomic, race-proof) ===============================
def check_and_set_lock():
    global LOCK_ACQUIRED
    os.makedirs(os.path.dirname(LOCK_FILE), exist_ok=True)
    log_status(f"[LOCK] Path: {LOCK_FILE}")
    try:
        fd = os.open(LOCK_FILE, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            f.write(json.dumps({"pid": os.getpid(), "ts": time.time()}))
        LOCK_ACQUIRED = True
        log_status("[LOCK] Acquired.")
    except FileExistsError:
        log_status("[LOCK] Exists -> SKIP.")
        sys.exit(0)
    except Exception as e:
        log_status(f"[LOCK] Error -> SKIP. {e}")
        sys.exit(0)

def remove_lock():
    global LOCK_ACQUIRED
    if not LOCK_ACQUIRED:
        return
    try:
        if os.path.exists(LOCK_FILE):
            os.remove(LOCK_FILE)
            log_status("[LOCK] Released.")
    except Exception:
        pass

# =============================== SIGNAL ===============================
def signal_handler(sig, frame):
    global INTERRUPT_REQUESTED, INTERRUPT_LOGGED, INTERRUPT_REASON
    INTERRUPT_REQUESTED = True
    INTERRUPT_REASON    = f"Interrupted externally (signal={sig})"
    if not INTERRUPT_LOGGED:
        log_status(f"Received signal {sig}. Will try final read+mail, then exit.")
        INTERRUPT_LOGGED = True

signal.signal(signal.SIGINT,  signal_handler)
signal.signal(signal.SIGTERM, signal_handler)

# =============================== COUNTDOWN ===============================
def console_countdown(wait_seconds, message="Waiting... (press Enter to skip)"):
    if wait_seconds <= 0:
        return
    for remaining in range(int(wait_seconds), 0, -1):
        print(f"{message} — {remaining} seconds remaining", end="\r")
        time.sleep(1)
        if msvcrt:
            try:
                if msvcrt.kbhit():
                    ch = msvcrt.getch()
                    if ch in (b"\r", b"\n"):
                        print("\nSkipped wait by Enter.")
                        return
            except Exception:
                pass
    print()

# =============================== EMAIL ===============================
def _resolve_mail_group(group_key):
    group   = MAIL_GROUPS.get(group_key, {})
    to_list = [e for e in group.get("to", []) if e]
    cc_list = [e for e in group.get("cc", []) if e]
    if not to_list and not cc_list:
        admin   = MAIL_GROUPS.get("admin", {})
        to_list = [e for e in admin.get("to", []) if e]
        cc_list = [e for e in admin.get("cc", []) if e]
    return to_list, cc_list

def send_mail(group_key, subject, body_html):
    to_list, cc_list = _resolve_mail_group(group_key)
    recipients = (to_list or []) + (cc_list or [])
    if not recipients:
        log_status(f"[Mail] No recipients for group '{group_key}' — skipping '{subject}'.")
        return
    msg = MIMEMultipart("alternative")
    msg["From"]    = SENDER_EMAIL
    msg["To"]      = ", ".join(to_list)
    if cc_list:
        msg["Cc"]  = ", ".join(cc_list)
    msg["Subject"] = subject
    msg.attach(MIMEText(body_html, "html", "utf-8"))
    try:
        with smtplib.SMTP(SMTP_SERVER, SMTP_PORT, timeout=30) as server:
            server.ehlo()
            server.sendmail(SENDER_EMAIL, recipients, msg.as_string())
        log_status(f"[Mail] Sent '{subject}' -> {recipients}")
    except Exception as e:
        logger.error(f"[Mail] Failed to send '{subject}': {e}")
        log_status(f"[Mail] ERROR sending '{subject}': {e}")

def _file_list_html(files, empty_label="(none)"):
    if not files:
        return f"<i>{empty_label}</i>"
    items = "".join(f"<li>{f}</li>" for f in files)
    return f"<ul style='margin:4px 0 4px 16px;padding:0'>{items}</ul>"

def _error_files_html(error_files, error_previews):
    if not error_files:
        return "<i>(none)</i>"
    rows = []
    for fname in error_files:
        first_line = error_previews.get(fname, "(empty or unreadable)")
        rows.append(
            f"<li>"
            f"<b>{fname}</b><br>"
            f"<span style='color:#b00000;font-family:Consolas,monospace;font-size:12px'>"
            f"{first_line}"
            f"</span>"
            f"</li>"
        )
    return "<ul style='margin:4px 0 4px 16px;padding:0'>" + "".join(rows) + "</ul>"

def send_files_found_email(file_list):
    subject   = "Files detected for SSIS automation"
    body_html = f"""
<html><body style="font-family:Segoe UI,Arial,sans-serif">
<p>Hello,</p>
<p>The following files were detected in the <b>In_Process</b> folder:</p>
{_file_list_html(file_list)}
</body></html>
"""
    send_mail("files_found", subject, body_html)

def send_vs_running_email(vs_title: str, files_for_run=None):
    title         = (vs_title or "Visual Studio").strip() or "Visual Studio"
    files_for_run = files_for_run or []
    subject       = "SSIS Automation – Visual Studio running (post_f5)"
    body_html     = f"""
<html><body style="font-family:Segoe UI,Arial,sans-serif">
<p>Hello,</p>
<p>Automation has <b>triggered F5</b>. After {VS_RUNNING_EMAIL_DELAY_SECONDS} seconds,
Visual Studio is still <b>running</b>.</p>
<p><b>Window title:</b> {title}</p>
<p><b>Package (manual open):</b> {DTSX_FILENAME}</p>
<p><b>Input files:</b></p>
{_file_list_html(sorted(files_for_run))}
</body></html>
"""
    send_mail("vs_running", subject, body_html)

def send_status_email(
    status, reason, terminal_line,
    started_at, ended_at, duration, package, files,
    loaded_files=None, error_files=None, error_previews=None,
):
    """
    Send the job-status email.
    Includes Input Files always.
    Includes Loaded Files and Error Files (with first-line preview) when provided.
    """
    group_key    = "success" if status == "SUCCEEDED" else "error"
    status_color = "#1a7a00" if status == "SUCCEEDED" else "#b00000"

    loaded_files   = loaded_files or []
    error_files    = error_files or []
    error_previews = error_previews or {}

    base_section = f"""
<table style="border-collapse:collapse;width:100%;max-width:680px">
  <tr>
    <td style="padding:6px 10px;font-weight:bold;width:160px;color:#555">Package</td>
    <td style="padding:6px 10px">{package}</td>
  </tr>
  <tr style="background:#f7f7f7">
    <td style="padding:6px 10px;font-weight:bold;color:#555">Status</td>
    <td style="padding:6px 10px;font-weight:bold;color:{status_color}">{status}</td>
  </tr>
  <tr>
    <td style="padding:6px 10px;font-weight:bold;color:#555">Reason</td>
    <td style="padding:6px 10px">{reason or '-'}</td>
  </tr>
  <tr style="background:#f7f7f7">
    <td style="padding:6px 10px;font-weight:bold;color:#555">Started</td>
    <td style="padding:6px 10px">{started_at}</td>
  </tr>
  <tr>
    <td style="padding:6px 10px;font-weight:bold;color:#555">Ended</td>
    <td style="padding:6px 10px">{ended_at}</td>
  </tr>
  <tr style="background:#f7f7f7">
    <td style="padding:6px 10px;font-weight:bold;color:#555">Duration</td>
    <td style="padding:6px 10px">{duration}</td>
  </tr>
</table>
"""

    terminal_section = ""
    if terminal_line:
        terminal_section = f"""
<p style="margin-top:12px"><b>Terminal Output Line:</b></p>
<pre style="background:#f3f3f3;padding:8px;white-space:pre-wrap;
            border-left:4px solid #aaa;font-size:12px">{terminal_line}</pre>
"""

    input_section = f"""
<p style="margin-top:14px"><b>Input Files</b>
  <span style="color:#555;font-size:12px">(In_Process folder)</span>:</p>
{_file_list_html(sorted(files) if files else [])}
"""

    loaded_section = f"""
<p style="margin-top:14px"><b>Loaded Files</b>
  <span style="color:#555;font-size:12px">(Loaded folder)</span>:</p>
{_file_list_html(loaded_files)}
"""

    error_section = f"""
<p style="margin-top:14px"><b>Error Files</b>
  <span style="color:#555;font-size:12px">(Error folder — first line of each file shown)</span>:</p>
{_error_files_html(error_files, error_previews)}
"""

    body_html = f"""
<html>
<body style="font-family:Segoe UI,Arial,sans-serif;color:#222;max-width:720px;margin:0 auto">
<p>Hello,</p>
<p>The SSIS automation job has completed. Summary below:</p>
{base_section}
{terminal_section}
{input_section}
{loaded_section}
{error_section}
<hr style="margin-top:20px;border:none;border-top:1px solid #ddd">
<p style="font-size:11px;color:#888">This is an automated notification from the SSIS VS Automation script.</p>
</body>
</html>
"""
    subject = f"SSIS Job Status: {status} – {package}"
    send_mail(group_key, subject, body_html)

# =============================== VS / PROCESS HELPERS ===============================
def list_txt_files(path):
    try:
        return [f for f in os.listdir(path) if f.lower().endswith(".txt")]
    except Exception:
        return []

def _tasklist_devenv_pids():
    try:
        out  = subprocess.check_output(
            ["tasklist", "/FI", "IMAGENAME eq devenv.exe", "/FO", "CSV", "/NH"],
            text=True, timeout=10,
        )
        pids = []
        for line in out.splitlines():
            line = line.strip()
            if not line or line.startswith("INFO:"):
                continue
            parts = [p.strip().strip('"') for p in line.split(",")]
            if len(parts) >= 2 and parts[0].lower() == "devenv.exe":
                try:
                    pids.append(int(parts[1]))
                except Exception:
                    pass
        return pids
    except Exception:
        return []

def attach_to_existing_vs(solution_file: str = None):
    sol_name = os.path.splitext(os.path.basename(solution_file))[0] if solution_file else None
    pids     = _tasklist_devenv_pids()
    if not pids:
        return None, None, None

    def _try(pid):
        app = Application(backend="uia").connect(process=pid, timeout=3)
        win = app.window(title_re=r".*Visual Studio.*")
        if not win.exists(timeout=2):
            try:
                win = app.top_window()
            except Exception:
                return None
        title = win.window_text() or ""
        try:
            win.set_focus()
        except Exception:
            pass
        return app, title

    for pid in pids:
        try:
            res = _try(pid)
            if not res:
                continue
            app, title = res
            if sol_name and sol_name.lower() in title.lower():
                return app, pid, title
        except Exception:
            continue

    for pid in pids:
        try:
            res = _try(pid)
            if not res:
                continue
            app, title = res
            return app, pid, title
        except Exception:
            continue

    return None, None, None

def is_vs_running(vs_pid: int):
    if not vs_pid:
        return False
    try:
        out = subprocess.check_output(
            ["tasklist", "/FI", f"PID eq {vs_pid}"], text=True, timeout=5
        )
        return "devenv.exe" in out.lower()
    except Exception:
        return False

def vs_window_exists(app):
    try:
        return app.window(title_re=r".*Visual Studio.*").exists(timeout=1)
    except Exception:
        try:
            _ = app.top_window()
            return True
        except Exception:
            return False

def dtsdebughost_running():
    try:
        out = subprocess.check_output(["tasklist"], text=True, timeout=5)
        return "DtsDebugHost.exe" in out
    except Exception:
        return False

def dismiss_vs_popups(vs_pid=None):
    if not vs_pid:
        return 0
    try:
        desktop = Desktop(backend="uia")
        wins    = desktop.windows(process=vs_pid)
    except Exception:
        return 0
    handled = 0
    for w in wins:
        try:
            cls       = (getattr(w.element_info, 'class_name', '') or '').strip()
            is_dialog = (cls == '#32770')
            try:
                has_btn = bool(w.descendants(control_type="Button"))
            except Exception:
                has_btn = False
            if not is_dialog and not has_btn:
                continue
            try:
                w.set_focus()
                time.sleep(0.1)
            except Exception:
                pass
            for bn in ["OK", "Yes", "Close", "Continue", "Retry", "Don't Save", "Dont Save"]:
                try:
                    b = w.child_window(title=bn, control_type="Button")
                    if b.exists(timeout=0.2):
                        b.click_input()
                        handled += 1
                        time.sleep(0.2)
                        break
                except Exception:
                    continue
        except Exception:
            continue
    return handled

def release_stuck_modifiers():
    try:
        send_keys(
            '{VK_LMENU up}{VK_RMENU up}{VK_LWIN up}{VK_RWIN up}'
            '{VK_LCONTROL up}{VK_RCONTROL up}{VK_LSHIFT up}{VK_RSHIFT up}'
        )
    except Exception:
        pass

# =============================== OUTPUT READING ===============================
def ensure_output_window(app, vs_pid=None):
    try:
        dismiss_vs_popups(vs_pid)
        vs = app.window(title_re=r".*Visual Studio.*")
        vs.set_focus()
        time.sleep(0.05)
    except Exception:
        pass
    try:
        send_keys("^%o")
        time.sleep(0.15)
    except Exception:
        pass
    try:
        vs   = app.window(title_re=r".*Visual Studio.*")
        pane = vs.child_window(title_re=r"^Output$", control_type="Pane")
        if not pane.exists(timeout=0.2):
            pane = vs.child_window(title_re=r".*Output.*", control_type="Pane")
        if pane.exists(timeout=0.2):
            pane.click_input()
            time.sleep(0.05)
    except Exception:
        pass

def _clipboard_get_text_safe():
    if not pw_clipboard:
        return ""
    try:
        return pw_clipboard.GetData() or ""
    except Exception:
        return ""

def _clipboard_set_text_safe(text: str):
    if not pw_clipboard:
        return
    try:
        pw_clipboard.SetData(text or "")
    except Exception:
        pass

def _try_send_copy_to_output_control(app) -> bool:
    try:
        vs         = app.window(title_re=r".*Visual Studio.*")
        candidates = []
        for title_re, ctype in [(r"^Output$", "Pane"), (r".*Output.*", "Pane")]:
            try:
                candidates.append(vs.child_window(title_re=title_re, control_type=ctype))
            except Exception:
                pass
        for ctype in ["Document", "Edit"]:
            try:
                candidates.append(vs.child_window(control_type=ctype))
            except Exception:
                pass
        for c in candidates:
            try:
                if c and c.exists(timeout=0.2):
                    c.set_focus()
                    time.sleep(0.05)
                    c.type_keys("^a^c", set_foreground=True)
                    return True
            except Exception:
                continue
    except Exception:
        pass
    return False

def read_vs_output_clipboard(app, vs_pid=None) -> str:
    ensure_output_window(app, vs_pid=vs_pid)
    prev_clip = _clipboard_get_text_safe()
    for _ in range(CLIPBOARD_COPY_RETRIES):
        try:
            sent = _try_send_copy_to_output_control(app)
            if not sent:
                try:
                    app.window(title_re=r".*Visual Studio.*").set_focus()
                    time.sleep(0.05)
                except Exception:
                    pass
                send_keys("^a"); time.sleep(0.05)
                send_keys("^c"); time.sleep(0.15)
                try:
                    send_keys("{END}")
                except Exception:
                    pass
            t = _clipboard_get_text_safe()
            if t and str(t).strip():
                _clipboard_set_text_safe(prev_clip)
                return str(t)
        except Exception:
            pass
        time.sleep(0.15)
    _clipboard_set_text_safe(prev_clip)
    return ""

def normalize_text(t: str) -> str:
    return (t or "").replace("\r\n", "\n").replace("\r", "\n")

# =============================== BUILD (always success) ===============================
def build_solution(app, vs_pid=None, wait_seconds=BUILD_WAIT_SECONDS) -> (bool, str):
    try:
        dismiss_vs_popups(vs_pid)
        release_stuck_modifiers()
        app.window(title_re=r".*Visual Studio.*").set_focus()
        time.sleep(0.2)
        ensure_output_window(app, vs_pid=vs_pid)
        send_keys("^+b")
        time.sleep(0.6)
    except Exception as e:
        return True, f"Build trigger exception but proceeding anyway: {e}"

    start     = time.time()
    last_tail = ""
    while time.time() - start < max(3, int(wait_seconds)):
        dismiss_vs_popups(vs_pid)
        t = normalize_text(read_vs_output_clipboard(app, vs_pid=vs_pid))
        if t.strip():
            last_tail = "\n".join(t.split("\n")[-40:])
        time.sleep(1.0)
    return True, "Build attempted (ignored)."

# =============================== F5 (always continue) ===============================
def start_debugging_direct(app, vs_pid=None) -> (bool, str):
    try:
        dismiss_vs_popups(vs_pid)
        release_stuck_modifiers()
        app.window(title_re=r".*Visual Studio.*").set_focus()
        time.sleep(0.2)
        last_note = ""
        for attempt in range(1, F5_RETRY_ATTEMPTS + 1):
            dismiss_vs_popups(vs_pid)
            send_keys("{F5}")
            time.sleep(F5_RETRY_SLEEP_SECONDS)
            if dtsdebughost_running():
                return True, f"F5 sent (attempt {attempt}) and DtsDebugHost started"
            last_note = f"F5 sent (attempt {attempt}); DtsDebugHost not detected yet (continuing)."
        return True, last_note or "F5 sent; continuing."
    except Exception as e:
        return True, f"F5 send exception but continuing anyway: {e}"

# =============================== STOP/KILL ===============================
def stop_debugging(app, vs_pid=None):
    release_stuck_modifiers()
    try:
        for _ in range(3):
            dismiss_vs_popups(vs_pid)
            try:
                app.window(title_re=r".*Visual Studio.*").set_focus()
            except Exception:
                pass
            time.sleep(0.1)
            send_keys("+{F5}")
            time.sleep(1.0)
            if not dtsdebughost_running():
                return True
        return not dtsdebughost_running()
    except Exception:
        return False

def force_kill_debughost():
    try:
        subprocess.run(["taskkill", "/IM", "DtsDebugHost.exe", "/T", "/F"], timeout=10)
        return True
    except Exception:
        return False

def stop_or_kill(app, vs_pid):
    actions = []
    if STOP_DEBUGGING_AFTER_STATUS:
        ok = stop_debugging(app, vs_pid=vs_pid)
        actions.append(f"Stop Debugging (Shift+F5): {'OK' if ok else 'FAILED'}")
        time.sleep(0.5)
        if FORCE_KILL_DEBUGHOST_ON_STOP and dtsdebughost_running():
            killed = force_kill_debughost()
            actions.append(f"Force kill DtsDebugHost.exe: {'OK' if killed else 'FAILED'}")
            time.sleep(0.5)
    return "; ".join(actions)

# =============================== WATCH LOOP ===============================
def set_baseline_after_f5(app, vs_pid):
    global BASELINE_LINES, LAST_GOOD_TEXT, LAST_GOOD_TS
    time.sleep(1.0)
    t = normalize_text(read_vs_output_clipboard(app, vs_pid=vs_pid))
    if t.strip():
        LAST_GOOD_TEXT = t
        LAST_GOOD_TS   = time.time()
        lines          = [ln for ln in t.split("\n") if ln.strip()]
        BASELINE_LINES = len(lines)
        log_status(f"Baseline set after F5. Baseline lines={BASELINE_LINES}")

def safe_read_output(app, vs_pid):
    global LAST_GOOD_TEXT, LAST_GOOD_TS
    t = normalize_text(read_vs_output_clipboard(app, vs_pid=vs_pid))
    if t.strip():
        LAST_GOOD_TEXT = t
        LAST_GOOD_TS   = time.time()
        return t
    return ""

def get_new_lines_since_baseline(current_text: str):
    global BASELINE_LINES
    if not current_text.strip():
        return []
    cur_lines = [ln for ln in current_text.split("\n") if ln.strip()]
    if len(cur_lines) < BASELINE_LINES:
        BASELINE_LINES = len(cur_lines)
        return []
    new_lines       = cur_lines[BASELINE_LINES:]
    BASELINE_LINES += len(new_lines)
    return new_lines

FINISHED_RE = re.compile(
    r"finished:\s*(success|succeeded|failure|failed|canceled|cancelled)\b", re.IGNORECASE
)
EXITLINE_RE = re.compile(
    r"The program\s+\['\"?\[?\d+\]?\s*DtsDebugHost\.exe(?:\s*:\s*DTS)?['\"?\]?\s+"
    r"has exited with code\s+\[-\]?\d+\s*\(0x[0-9A-Fa-f]+\)\.?",
    re.IGNORECASE
)

def map_finished_word_to_status(word: str):
    w = (word or "").strip().lower()
    if w in ("success", "succeeded"):
        return "SUCCEEDED"
    if w in ("failure", "failed"):
        return "FAILED"
    if w in ("canceled", "cancelled"):
        return "CANCELLED"
    return None

def detect_terminal_line(line: str):
    if not line:
        return None, None
    m = FINISHED_RE.search(line)
    if m:
        return map_finished_word_to_status(m.group(1)), "Detected SSIS finished status line"
    if EXITLINE_RE.search(line):
        return "CANCELLED", "Detected DtsDebugHost exit line (manual stop or host exit)"
    return None, None

def watch_output_and_mail(vs_pid, app, files_for_run, vs_title_hint=""):
    global DEBUG_STARTED

    started        = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    start_ts       = time.time()
    last_heartbeat = time.time()

    vs_miss       = 0
    terminal_sent = False

    vs_running_mail_sent   = False
    files_found_alert_sent = False

    debughost_seen           = False
    debughost_missing_streak = 0

    last_progress_ts = time.time()

    timeout_notifications_started = False
    last_timeout_mail_ts          = None

    while True:
        now_ts  = time.time()
        elapsed = now_ts - start_ts

        dh = dtsdebughost_running()
        if dh:
            debughost_seen           = True
            debughost_missing_streak = 0
        else:
            if debughost_seen:
                debughost_missing_streak += 1

        # ---- CANCEL: VS closed by user ----
        if DEBUG_STARTED and not vs_window_exists(app):
            vs_miss += 1
            if vs_miss >= VS_WINDOW_MISS_LIMIT and not terminal_sent:
                ended  = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                dur    = format_duration(started, ended)
                status = "CANCELLED"
                reason = "VS closed by user"
                send_status_email(
                    status, reason, "", started, ended, dur, DTSX_FILENAME, files_for_run,
                    loaded_files=[], error_files=[], error_previews={},
                )
                notify_workflow(
                    "cancelled", f"SSIS Automation: {status}", reason,
                    facts={"Status": status, "Ended": ended, "Duration": dur},
                    input_files=sorted(files_for_run),
                    loaded_files=[],
                    error_files=[],
                    error_previews={},
                )
                stop_or_kill(app, vs_pid)
                return write_run_summary(status, reason, started, ended, files_for_run, "")
        else:
            vs_miss = 0

        # ---- After 10s: send files_found + vs_running notifications ----
        if (not vs_running_mail_sent) and elapsed >= VS_RUNNING_EMAIL_DELAY_SECONDS:
            if is_vs_running(vs_pid) and vs_window_exists(app):
                try:
                    title_now = app.window(title_re=r".*Visual Studio.*").window_text() or vs_title_hint
                except Exception:
                    title_now = vs_title_hint

                if not files_found_alert_sent:
                    if SEND_FILES_FOUND_EMAIL:
                        send_files_found_email(files_for_run)
                    notify_workflow(
                        "files_found",
                        title="SSIS Automation: Files detected",
                        message="Job triggered — VS running after 10 seconds.",
                        facts={"Package": DTSX_FILENAME},
                        input_files=sorted(files_for_run),
                        loaded_files=None,   # not applicable yet
                        error_files=None,    # not applicable yet
                    )
                    files_found_alert_sent = True

                if SEND_VS_RUNNING_EMAIL:
                    send_vs_running_email(title_now, files_for_run=files_for_run)
                vs_running_mail_sent = True

                notify_workflow(
                    "vs_running",
                    title="SSIS Automation: Visual Studio running",
                    message=f"VS still running after {VS_RUNNING_EMAIL_DELAY_SECONDS} seconds.",
                    facts={"WindowTitle": title_now, "Package": DTSX_FILENAME},
                    input_files=sorted(files_for_run),
                    loaded_files=None,
                    error_files=None,
                )

        if now_ts - last_heartbeat > HEARTBEAT_SECONDS:
            log_status(
                f"Monitoring... elapsed={int(elapsed)}s, debughost={dh}, baseline_lines={BASELINE_LINES}"
            )
            last_heartbeat = now_ts

        # ---- CANCEL: debug host stopped ----
        if (not terminal_sent) and debughost_seen and debughost_missing_streak >= DEBUGHOST_MISSING_STREAK_LIMIT:
            ended  = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            dur    = format_duration(started, ended)
            status = "CANCELLED"
            reason = "Debug host stopped (user canceled or job ended)"
            send_status_email(
                status, reason, "", started, ended, dur, DTSX_FILENAME, files_for_run,
                loaded_files=[], error_files=[], error_previews={},
            )
            notify_workflow(
                "cancelled", f"SSIS Automation: {status}", reason,
                facts={"Status": status, "Ended": ended, "Duration": dur},
                input_files=sorted(files_for_run),
                loaded_files=[],
                error_files=[],
                error_previews={},
            )
            stop_or_kill(app, vs_pid)
            return write_run_summary(status, reason, started, ended, files_for_run, "")

        # ---- CANCEL: no progress for too long ----
        if (not terminal_sent) and (elapsed >= NO_PROGRESS_START_AFTER_SECONDS):
            if (not dh) and (time.time() - last_progress_ts >= NO_PROGRESS_GRACE_SECONDS):
                ended  = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                dur    = format_duration(started, ended)
                status = "CANCELLED"
                reason = "No progress detected (no Output changes and debug host not running)"
                send_status_email(
                    status, reason, "", started, ended, dur, DTSX_FILENAME, files_for_run,
                    loaded_files=[], error_files=[], error_previews={},
                )
                notify_workflow(
                    "cancelled", f"SSIS Automation: {status}", reason,
                    facts={"Status": status, "Ended": ended, "Duration": dur},
                    input_files=sorted(files_for_run),
                    loaded_files=[],
                    error_files=[],
                    error_previews={},
                )
                stop_or_kill(app, vs_pid)
                return write_run_summary(status, reason, started, ended, files_for_run, "")

        # ---- Timeout notifications (job keeps running) ----
        if (elapsed >= MAX_RUNTIME_SECONDS) and (not terminal_sent) and CONTINUOUS_TIMEOUT_NOTIFICATIONS:
            should_notify = False
            if not timeout_notifications_started:
                should_notify = True
            elif last_timeout_mail_ts and (now_ts - last_timeout_mail_ts) >= TIMEOUT_NOTIFY_INTERVAL_SECONDS:
                should_notify = True
            if should_notify:
                ended = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                dur   = format_duration(started, ended)
                send_status_email(
                    "TIMEOUT", "Still running after max runtime", "",
                    started, ended, dur, DTSX_FILENAME, files_for_run,
                    loaded_files=[], error_files=[], error_previews={},
                )
                notify_workflow(
                    "timeout", "SSIS Automation: TIMEOUT",
                    "Still running after max runtime",
                    facts={"Ended": ended, "Duration": dur},
                    input_files=sorted(files_for_run),
                    loaded_files=None,
                    error_files=None,
                )
                timeout_notifications_started = True
                last_timeout_mail_ts          = now_ts
                log_status("Timeout notification sent (job still running).")

        # ---- Read Output and detect terminal line ----
        cur_text = safe_read_output(app, vs_pid)
        if not cur_text.strip():
            time.sleep(POLL_SECONDS)
            continue

        new_lines = get_new_lines_since_baseline(cur_text)
        if new_lines:
            last_progress_ts = time.time()

        for ln in new_lines:
            ln = ln.strip()
            st, reason = detect_terminal_line(ln)
            if st:
                terminal_sent = True
                ended = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                dur   = format_duration(started, ended)

                # ---- Collect file details from all three folders ----
                file_info      = collect_file_info(st)
                loaded_files   = file_info["loaded_files"]
                error_files    = file_info["error_files"]
                error_previews = file_info["error_previews"]

                # ---- Send email (same detail as Teams) ----
                send_status_email(
                    st, reason, ln, started, ended, dur, DTSX_FILENAME, files_for_run,
                    loaded_files=loaded_files,
                    error_files=error_files,
                    error_previews=error_previews,
                )

                # ---- Send Teams notification (same detail as email) ----
                event_type = (
                    "success"   if st == "SUCCEEDED" else
                    "cancelled" if st == "CANCELLED" else
                    "error"
                )
                notify_workflow(
                    event_type,
                    f"SSIS Automation: {st}",
                    reason,
                    facts={
                        "Status":        st,
                        "Duration":      dur,
                        "Started":       started,
                        "Ended":         ended,
                        "Terminal line": ln,
                    },
                    input_files    = sorted(files_for_run),
                    loaded_files   = loaded_files,
                    error_files    = error_files,
                    error_previews = error_previews,
                )

                stop_or_kill(app, vs_pid)
                return write_run_summary(st, reason, started, ended, files_for_run, ln)

        time.sleep(POLL_SECONDS)

# =============================== MAIN ===============================
def monitor_and_run():
    check_and_set_lock()

    global status_file, DEBUG_STARTED, BASELINE_LINES, LAST_FINISHED_STATUS
    global LAST_GOOD_TEXT, LAST_GOOD_TS, INTERRUPT_REASON
    DEBUG_STARTED        = False
    BASELINE_LINES       = 0
    LAST_FINISHED_STATUS = None
    LAST_GOOD_TEXT       = ""
    LAST_GOOD_TS         = 0.0
    INTERRUPT_REASON     = ""

    app      = None
    vs_pid   = None
    vs_title = ""

    try:
        initial_files = list_txt_files(MONITOR_PATH)
        if not initial_files:
            return  # silent skip

        console_countdown(
            WAIT_AFTER_FILES_SECONDS,
            message="Waiting for more files before SSIS automation... (press Enter to skip)"
        )
        after_wait_files = list_txt_files(MONITOR_PATH)
        files_for_run    = sorted({*initial_files, *after_wait_files})

        app, vs_pid, vs_title = attach_to_existing_vs(SOLUTION_FILE)
        if not app or not vs_pid:
            notify_workflow(
                "precheck_fail", "SSIS Automation: Precheck failed",
                "Visual Studio not open / not attachable.",
                facts={"Files": ", ".join(files_for_run)},
                input_files=files_for_run,
                loaded_files=None,
                error_files=None,
            )
            return

        status_file = os.path.join(
            STATUS_DIR, f"ssis_status_{datetime.now().strftime('%Y-%m-%d_%H-%M-%S')}.txt"
        )
        try:
            with open(status_file, "w", encoding="utf-8") as f:
                f.write(f"SSIS triggered at: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
        except Exception:
            pass

        dismiss_vs_popups(vs_pid)
        release_stuck_modifiers()

        ensure_output_window(app, vs_pid=vs_pid)
        try:
            send_keys("^a"); time.sleep(0.05)
            send_keys("{DEL}"); time.sleep(0.1)
        except Exception:
            pass

        if BUILD_SOLUTION_BEFORE_F5:
            log_status("Building solution (Ctrl+Shift+B)...")
            ok, detail = build_solution(app, vs_pid=vs_pid, wait_seconds=BUILD_WAIT_SECONDS)
            log_status(f"Build step (ignored): {detail}")

        log_status("Triggering SSIS execution (F5) - manual tab assumed...")
        ok, detail = start_debugging_direct(app, vs_pid=vs_pid)
        log_status(f"F5 step: {detail}")

        DEBUG_STARTED = True
        set_baseline_after_f5(app, vs_pid)
        return watch_output_and_mail(vs_pid, app, files_for_run, vs_title_hint=vs_title)

    finally:
        remove_lock()

if __name__ == "__main__":
    try:
        if pythoncom:
            pythoncom.CoInitialize()
    except Exception:
        pass

    monitor_and_run()
