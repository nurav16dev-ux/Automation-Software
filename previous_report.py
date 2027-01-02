"""Finds the previous Daily Stock Report when nobody uploads one.

Looked at, for the same business date and only for a time before the chosen cutoff:
* the report in Desktop\\DAILY REPORT STORE\\DAILY STOCK REPORT, as last saved (so the team's changes
  saved in that file are included), its Old versions folder and the day folders used before, and
* the previous reports people uploaded earlier for that day.
The latest report time wins; for the same time, the copy saved or uploaded last.
"""

from datetime import date, datetime, time
from pathlib import Path
import re

from report_database import (BASE, OLD_VERSIONS, connect_db, daily_stock_folder, default_stock_folder, is_locked, month_folder,
                             report_folder)

# "Daily stock report 01-01-2027 4 PM.xlsm", and the older "Daily stock report New 01-01-2027_12 PM (2).xlsm", "..._10am.xlsm", "..._4_Pm.xlsm", "..._2-30 PM.xlsm"
NAME = re.compile(r"daily stock report (?:new +)?(\d{2})-(\d{2})-(\d{4})[ _]+(\d{1,2})(?:-(\d{2}))?[ _]*([ap]m)\b.*\.xlsm", re.I)
AUTO_PREFIX = "Auto - "  # stored name of a file the portal picked itself; not counted as an upload


def report_time(name, day):
    """The cutoff in a full report's file name, or None when it is another day or another kind of file."""
    match = NAME.fullmatch(name.strip())
    if not match or (int(match[3]), int(match[2]), int(match[1])) != (day.year, day.month, day.day):
        return None
    hour, minute = int(match[4]), int(match[5] or 0)
    if not 1 <= hour <= 12 or minute > 59:
        return None
    return time(hour % 12 + (12 if match[6].lower() == "pm" else 0), minute)


def _saved_files(day):
    folders = [report_folder(day)]
    for working in {daily_stock_folder(), default_stock_folder()}:
        folders += [working, month_folder(working / OLD_VERSIONS, day)]
    for folder in folders:
        if not folder.is_dir():
            continue
        for path in folder.iterdir():
            at = report_time(path.name, day)
            if at is not None and path.is_file():
                yield {"at": at, "when": datetime.fromtimestamp(path.stat().st_mtime).astimezone(), "name": path.name,
                       "path": path, "source": "saved", "open": is_locked(path)}


def _uploaded_files(day):
    with connect_db() as conn:
        rows = conn.execute(
            "SELECT f.original_filename, f.storage_key, f.uploaded_at FROM app.report_files f "
            "JOIN app.report_runs r ON r.id = f.report_run_id "
            "WHERE r.business_date = %s AND f.source_type = 'previous_report' "
            "AND r.status NOT IN ('failed', 'validating')", (day,)).fetchall()
    for name, key, uploaded in rows:
        at, path = report_time(name, day), BASE / key
        if at is not None and path.is_file():
            yield {"at": at, "when": uploaded.astimezone(), "name": name, "path": path, "source": "uploaded", "open": False}


def find_previous(day: date, cutoff: time):
    """The report to build on, or None."""
    found = [item for item in (*_saved_files(day), *_uploaded_files(day)) if item["at"] < cutoff]
    return max(found, key=lambda item: (item["at"], item["when"]), default=None)
