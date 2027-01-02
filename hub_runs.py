"""Local copy of the hub's finished runs, used next to app.hub_downloads.

Today and Processing History used to read only PostgreSQL. When the database
could not be reached (or a row was not written), both pages stayed empty even
though downloads ran. Every finished run is now also appended to
.runtime/hub-runs.jsonl, and runs that only left a progress file behind
(.runtime/provider-progress/<job>.csv + .log) are rebuilt from the log heading.
"""
import csv
import json
import re
import threading
from datetime import datetime
from pathlib import Path

BASE = Path(__file__).resolve().parent
RUNS_FILE = BASE / ".runtime" / "hub-runs.jsonl"
PROGRESS_DIR = BASE / ".runtime" / "provider-progress"
_lock = threading.Lock()

OK_STATUSES = {"SUCCESS", "CLICKED", "SAVED", "COMPLETED", "DONE", "UPDATED", "DOWNLOADED", "NO DATA YET", "NOT SET UP"}


def save(row: dict):
    """Append one finished run. Never raises."""
    try:
        RUNS_FILE.parent.mkdir(parents=True, exist_ok=True)
        with _lock, RUNS_FILE.open("a", encoding="utf-8") as file:
            file.write(json.dumps(row, ensure_ascii=False, default=str) + "\n")
        return True
    except OSError:
        return False


def _aware(text):
    try:
        value = datetime.fromisoformat(str(text))
    except (TypeError, ValueError):
        return None
    return value if value.tzinfo else value.astimezone()


def _saved(since):
    rows = []
    try:
        with RUNS_FILE.open(encoding="utf-8") as file:
            for line in file:
                try:
                    row = json.loads(line)
                except ValueError:
                    continue
                finished = _aware(row.get("finished_at"))
                if finished and finished >= since:
                    rows.append(row)
    except OSError:
        pass
    return rows


_HEADINGS = [  # log heading -> provider, label, operation
    (re.compile(r"REALROBO PURCHASE UPDATE"), "realrobo", "RealROBO", "update"),
    (re.compile(r"M-?ROBOTICS PURCHASE UPDATE|MROBO PURCHASE UPDATE"), "mrobo", "MROBO", "update"),
    (re.compile(r"REALROBO (STATISTICS|AUTOMATION)"), "realrobo", "RealROBO", "stat"),
    (re.compile(r"M-?ROBOTICS (STATISTICS|AUTOMATION)|MROBO (STATISTICS|AUTOMATION)"), "mrobo", "MROBO", "stat"),
    (re.compile(r"^(.+?) (BALANCE|OPENING)", re.M), None, None, "ocpm"),
    (re.compile(r"^(.+?) TRANSACTION (DOWNLOAD|HISTORY)", re.M), None, None, "transactions"),
]
_REQUESTED = re.compile(r"Requested:\s*(\d{1,2} \w{3} \d{4})(?:\s*to\s*(\d{1,2} \w{3} \d{4}))?")


def _from_log(text):
    head = "\n".join(line.strip() for line in text.splitlines()[:40])
    for pattern, provider, label, operation in _HEADINGS:
        match = pattern.search(head)
        if match:
            if label is None:
                label = match.group(1).strip().title()
                provider = re.sub(r"[^a-z0-9]+", "", label.lower())
            return provider, label, operation
    return None


def _day(text):
    try:
        return datetime.strptime(text, "%d %b %Y").date().isoformat()
    except (TypeError, ValueError):
        return None


def _rebuilt(since, known):
    """Runs that left only a progress file: label and operation come from the log heading."""
    rows = []
    try:
        logs = [p for p in PROGRESS_DIR.glob("*.log")
                if datetime.fromtimestamp(p.stat().st_mtime).astimezone() >= since]
    except OSError:
        return rows
    for log in logs:
        job_id = log.stem
        if job_id in known:
            continue
        try:
            with log.open(encoding="utf-8", errors="replace") as file:
                text = file.read(8000)  # the heading and "Requested:" line are at the top
        except OSError:
            continue
        what = _from_log(text)
        if not what:
            continue
        provider, label, operation = what
        accounts = []
        try:
            with log.with_suffix(".csv").open(newline="", encoding="utf-8-sig") as file:
                accounts = list(csv.DictReader(file))
        except (OSError, csv.Error):
            pass
        good = sum((a.get("status") or "").strip().upper() in OK_STATUSES for a in accounts)
        bad = len(accounts) - good
        starts = [a.get("started_at") for a in accounts if a.get("started_at")]
        finished = datetime.fromtimestamp(log.stat().st_mtime).astimezone()
        requested = _REQUESTED.search(text)
        date_from = _day(requested.group(1)) if requested else None
        date_to = _day(requested.group(2)) if requested and requested.group(2) else date_from
        if not date_from and starts:
            date_from = date_to = starts[0][:10]
        errors = [a.get("error") for a in accounts if a.get("error")]
        rows.append({
            "job_id": job_id, "provider": provider, "label": label, "operation": operation, "account": None,
            "date_from": date_from, "date_to": date_to, "started_by": None,
            "started_at": _aware(min(starts)).isoformat() if starts and _aware(min(starts)) else None,
            "finished_at": finished.isoformat(timespec="seconds"),
            "status": "completed" if accounts and not bad else "failed",
            "detail": (f"{good} of {len(accounts)} IDs done" + (f" · {errors[0]}" if errors else ""))[:500]
            if accounts else "No ID results were saved.",
            "file_path": None, "file_name": None, "row_count": None, "rebuilt": True,
        })
    return rows


def merge(db_rows, since, limit=1000):
    """Database rows first; then saved and rebuilt runs the database does not have."""
    known = {row.get("job_id") for row in db_rows if row.get("job_id")}
    extra = []
    for row in _saved(since):
        if row.get("job_id") not in known:
            known.add(row.get("job_id"))
            extra.append(row)
    extra.extend(_rebuilt(since, known))
    for row in extra:
        path = row.get("file_path")
        row["file_exists"] = bool(path) and Path(path).is_file()
    rows = list(db_rows) + extra
    rows.sort(key=lambda row: str(row.get("finished_at") or ""), reverse=True)
    return rows[:limit]


ID_FIELDS = ("account", "status", "rows", "filename", "error", "details", "started_at", "finished_at")


def accounts(job_id):
    """The IDs of one run, from .runtime/provider-progress/<job_id>.csv (empty when it is gone)."""
    if not job_id or not re.fullmatch(r"[0-9a-f]{32}", str(job_id)):
        return []
    try:
        with (PROGRESS_DIR / f"{job_id}.csv").open(newline="", encoding="utf-8-sig") as file:
            return [{k: (row.get(k) or "") for k in ID_FIELDS} for row in csv.DictReader(file)]
    except (OSError, csv.Error):
        return []
