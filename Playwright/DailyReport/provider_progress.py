import csv
import os
import re
import sys
import tempfile
from datetime import datetime
from pathlib import Path


PROGRESS_FIELDS = ("account", "status", "rows", "filename", "error", "details", "started_at", "finished_at")

# When each ID started and finished, for the hub's live summary. IDs run one
# after another, so an ID starts when the one before it finished (the first ID
# when this script started). A retried ID gets new times.
_RUN_STARTED = datetime.now()
_ID_TIMES = {}  # account label -> (status, started, finished)


def _now_text(moment=None):
    return (moment or datetime.now()).isoformat(timespec="seconds")


def _id_times(label, status):
    known = _ID_TIMES.get(label)
    if known and known[0] == status:
        return known[1], known[2]
    finished = datetime.now()
    latest = max((times[2] for times in _ID_TIMES.values()), default=_RUN_STARTED)
    started = latest if latest <= finished else _RUN_STARTED
    _ID_TIMES[label] = (status, started, finished)
    return started, finished


# .env username prefix for each bot folder (Account_NN -> <PREFIX>_NN_USERNAME).
ACCOUNT_ENV_PREFIXES = {"mrobo": "MROBOTICS", "realrobo": "ACCOUNT"}


def account_label(result):
    """Show the account's username instead of the slot name (Account_01).
    Falls back to the slot name when no username is known."""
    for field in ("username", "id_name"):
        value = str(result.get(field) or "").strip()
        if value:
            return value
    name = str(result.get("account") or "")
    match = re.fullmatch(r"Account_(\d+)", name)
    if match:
        prefix = os.environ.get("RUPEEBIZ_ACCOUNT_ENV_PREFIX") or ACCOUNT_ENV_PREFIXES.get(
            Path(sys.argv[0] or "").resolve().parent.name.lower(), "")
        if prefix:
            username = (os.environ.get(f"{prefix}_{match.group(1)}_USERNAME") or "").strip()
            if username:
                return username
    return name


def save_provider_progress(results):
    progress_path = os.environ.get("RUPEEBIZ_PROGRESS_FILE")
    if not progress_path:
        return

    path = Path(progress_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    records = []
    for result in results:
        file_path = result.get("file_path") or ""
        filename = (
            result.get("filename")
            or result.get("downloaded_file")
            or (Path(file_path).name if file_path else "")
        )
        if "operators_completed" in result:
            details = "Completed: " + (result.get("operators_completed") or "None")
        elif "operators_attempted" in result or "operators_clicked" in result:
            attempted = result.get("operators_attempted") or "None"
            clicked = result.get("operators_clicked") or "None"
            details = f"Attempted: {attempted}; Clicked: {clicked}"
        else:
            details = result.get("details", "")
        label = account_label(result)
        started, finished = _id_times(label, str(result.get("status", "")))
        records.append({
            "started_at": _now_text(started),
            "finished_at": _now_text(finished),
            "account": label,
            "status": result.get("status", ""),
            "rows": result.get("rows", ""),
            "filename": filename,
            "error": key_error(result["error"]) if result.get("error") else "",
            "details": details,
        })

    temporary_path = None
    try:
        with tempfile.NamedTemporaryFile(
            mode="w",
            newline="",
            encoding="utf-8-sig",
            dir=path.parent,
            prefix=path.name + ".",
            suffix=".tmp",
            delete=False,
        ) as progress_file:
            temporary_path = Path(progress_file.name)
            writer = csv.DictWriter(progress_file, fieldnames=PROGRESS_FIELDS)
            writer.writeheader()
            writer.writerows(records)
        os.replace(temporary_path, path)
    finally:
        if temporary_path and temporary_path.exists():
            temporary_path.unlink()


def report_alert(title, message, level="error"):
    """One alert for the hub to show as its own pop-up while the run goes on
    (for example "Roam All Rech II Erech · Login refused"). level: error / warning / info."""
    alert_path = os.environ.get("RUPEEBIZ_ALERT_FILE")
    message = re.sub(r"\s+", " ", re.sub(r"[\u200b-\u200f\u2060\ufeff]", "", str(message or ""))).strip()
    title = re.sub(r"\s+", " ", str(title or "")).strip()
    if not alert_path or not (title or message):
        return
    try:
        path = Path(alert_path)
        path.parent.mkdir(parents=True, exist_ok=True)
        with path.open("a", encoding="utf-8") as file:
            file.write(f"{level}\t{title[:120]}\t{message[:300]}\n")
    except OSError:
        pass


# Known problems -> the one line a person needs (the full text stays in the run log).
_KEY_ERRORS = (
    (r"invalid\W*(user\W*-?\W*name|login|credential|password)|wrong\W*password|incorrect\W*(user|password)"
     r"|authentication failed|user\W*name or password",
     "Login refused: wrong username or password. Check this ID in Provider Credentials."),
    (r"invalid\W*ip|ip\W*(and|&|/)\W*location|location (is )?not allowed",
     "Login blocked by the portal: invalid IP / location. Also check the saved password for this ID."),
    (r"captcha", "The portal asked for a captcha. Log in once by hand in the bot Chrome."),
    (r"(account|user|id)\W+(is\W+)?(blocked|locked|suspended|disabled|deactivated)",
     "This ID is blocked or locked on the portal."),
    (r"\botp\b.*(invalid|wrong|expired|not accepted)|(invalid|wrong|expired)\W+otp",
     "The OTP was wrong or expired. Run this API again and type the new code within 90 seconds."),
    (r"Login error due to OTP",
     "Needs a login OTP. Run it again, open the bot's Chrome from the taskbar and type the code within 90 seconds."),
    (r"net::ERR_|ERR_NAME_NOT_RESOLVED|ERR_CONNECTION|ERR_INTERNET|getaddrinfo|Name or service not known",
     "The portal website could not be reached. Check the internet, then press Retry failed only."),
    (r"connect_over_cdp|ECONNREFUSED.*92\d\d|127\.0\.0\.1:92\d\d",
     "The bot Chrome is not open. Start it with run.bat and try again."),
    (r"Target (page, context or browser|closed)|browser has been closed|Browser closed",
     "The bot's Chrome was closed during the run. Leave it open (minimized is fine) and run again."),
    (r"is open in Excel|PermissionError|Permission denied",
     "The Excel file is open. Close it in Excel, then press Retry failed only."),
    (r"no credentials|username (is )?(missing|not set)|password (is )?(missing|not set)",
     "No username or password saved for this ID in Provider Credentials."),
    (r"Timeout \d+ms exceeded|timed out|TimeoutError",
     "The portal took too long to respond. It is often busy; press Retry failed only in a few minutes."),
    (r"UnicodeEncodeError|charmap",
     "The portal's message had a character Windows could not print. Restart run.bat and try again."),
)


def key_error(error):
    """The key reason for an error, in one short line, without technical detail."""
    text = re.sub(r"[​-‏⁠﻿]", "", str(error or ""))
    for pattern, message in _KEY_ERRORS:
        if re.search(pattern, text, re.I):
            return message
    text = re.split(r"(?:Call log:|=====|Traceback)", text)[0]
    lines = [line.strip() for line in text.splitlines() if line.strip()]
    line = lines[0] if lines else "Unknown error."
    line = re.sub(r"^(?:[A-Za-z_.]+(?:Error|Exception)|FAILED|Error|Reason):\s*", "", line)
    return line[:160] + ("…" if len(line) > 160 else "")
