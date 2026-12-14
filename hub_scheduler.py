"""Scheduled downloads: the hub starts chosen downloads by itself at set times.

Schedules and every scheduled run are kept in PostgreSQL:
  app.hub_schedules       what to run, at what time, on which days, for which date
  app.hub_schedule_runs   each run: when it started and finished, and how it went

Times are this PC's own clock (India time on the office PC). The hub must be running
(run.bat) with the bot Chrome open. If the PC was off at the set time, the job runs as
soon as the hub starts again on the same day, so that day is not skipped.
Only one download can run at a time, so scheduled jobs wait their turn.
"""
import json
import queue
import re
import threading
import time
from datetime import date, datetime, timedelta

from report_database import connect_db

DAYS = ("mon", "tue", "wed", "thu", "fri", "sat", "sun")
DATE_RULES = {"yesterday": 1, "today": 0}
CHECK_SECONDS = 30
BUSY_WAIT_SECONDS = 60          # another download is running: try again after this
MISSED_GRACE_MINUTES = 30        # a timer missed by more than this (PC/hub off) is skipped, not caught up
WAIT_TICK_SECONDS = 5           # the wait step checks for Stop this often
BUSY_GIVE_UP_HOURS = 3

# What a schedule can run: key -> (label, [(provider, operation), ...] or a special list)
JOBS = {
    "mrobo:stat": "MROBO Statistics",
    "mrobo:export": "MROBO Export",
    "mrobo:purchase": "MROBO Purchase",
    "realrobo:stat": "RealROBO Statistics",
    "realrobo:export": "RealROBO Export",
    "realrobo:purchase": "RealROBO Purchase",
    "apis:all": "All APIs (every active API, one after another)",
}

DDL = """
CREATE SCHEMA IF NOT EXISTS app;
CREATE TABLE IF NOT EXISTS app.hub_schedules (
    id serial PRIMARY KEY,
    job text NOT NULL,
    run_time text NOT NULL,
    days text NOT NULL DEFAULT 'mon,tue,wed,thu,fri,sat,sun',
    date_rule text NOT NULL DEFAULT 'yesterday',
    enabled boolean NOT NULL DEFAULT true,
    created_by text,
    created_at timestamptz NOT NULL DEFAULT now(),
    last_run_date date,
    last_status text,
    last_detail text
);
CREATE TABLE IF NOT EXISTS app.hub_schedule_runs (
    id bigserial PRIMARY KEY,
    schedule_id integer REFERENCES app.hub_schedules(id) ON DELETE SET NULL,
    job text NOT NULL,
    report_date date,
    started_at timestamptz NOT NULL DEFAULT now(),
    finished_at timestamptz,
    status text NOT NULL DEFAULT 'running',
    detail text
);
ALTER TABLE app.hub_schedules ADD COLUMN IF NOT EXISTS steps jsonb;
"""

# One timer for a whole page: these steps run one after another, each after the last one ends.
FLOW_PROVIDERS = {"mrobo": "MROBO", "realrobo": "RealROBO"}
# "robo": one combined timer for both portals, in this fixed order:
# MROBO update, RealROBO update, a wait, MROBO's 3 sheets, then RealROBO's 3 sheets.
ROBO_FLOW = "robo"
ROBO_DOWNLOADS = ("stat", "purchase", "export")
WAIT_MAX_MINUTES = 120
FLOW_OPERATIONS = {"update": "Update Purchase", "stat": "Statistics", "purchase": "Purchase Report",
                   "export": "Export Report"}

_ready = False


def ensure_schema():
    global _ready
    if not _ready:
        with connect_db() as conn:
            conn.execute(DDL)
        _ready = True


def validate(job: str, run_time: str, days, date_rule: str):
    if (job not in JOBS and not re.fullmatch(r"apis:[a-z0-9_]+(:\d{2})?", job or "")
            and not re.fullmatch(r"flow:(mrobo|realrobo|robo)", job or "")):
        raise ValueError("Choose what to download.")
    if not re.fullmatch(r"([01]\d|2[0-3]):[0-5]\d", run_time or ""):
        raise ValueError("Choose a time like 09:30.")
    days = [d for d in (days or []) if d in DAYS]
    if not days:
        raise ValueError("Choose at least one day.")
    if date_rule not in DATE_RULES:
        raise ValueError("Choose yesterday's or today's date.")
    return ",".join(d for d in DAYS if d in days)


def create(job, run_time, days, date_rule, created_by):
    ensure_schema()
    days_text = validate(job, run_time, days, date_rule)
    with connect_db() as conn:
        # A schedule made for a time already passed today waits for its next day.
        today_done = run_time <= datetime.now().strftime("%H:%M")
        row = conn.execute(
            "INSERT INTO app.hub_schedules (job, run_time, days, date_rule, created_by, last_run_date) "
            "VALUES (%s, %s, %s, %s, %s, %s) RETURNING id",
            (job, run_time, days_text, date_rule, created_by, date.today() if today_done else None)).fetchone()
    return row[0]


def set_for_job(job, run_time, date_rule, created_by):
    """Timer box on a download card: change that card's timer, or add one (every day)."""
    ensure_schema()
    validate(job, run_time, DAYS, date_rule)
    with connect_db() as conn:
        row = conn.execute("SELECT id FROM app.hub_schedules WHERE job = %s ORDER BY id LIMIT 1", (job,)).fetchone()
        if row:
            today_done = run_time <= datetime.now().strftime("%H:%M")
            # New time already passed today: start from tomorrow. Later today: run today at the new time.
            conn.execute("UPDATE app.hub_schedules SET run_time = %s, date_rule = %s, enabled = true, "
                         "last_run_date = %s WHERE id = %s",
                         (run_time, date_rule, date.today() if today_done else None, row[0]))
            return row[0]
    return create(job, run_time, list(DAYS), date_rule, created_by)


def clean_flow_steps(steps):
    """[{operation, date_rule}] in the fixed page order, only known steps."""
    chosen = {}
    for step in steps or []:
        operation = (step or {}).get("operation")
        if operation in FLOW_OPERATIONS:
            rule = step.get("date_rule") if step.get("date_rule") in DATE_RULES else "yesterday"
            chosen[operation] = {"operation": operation, "date_rule": rule}
    cleaned = [chosen[op] for op in FLOW_OPERATIONS if op in chosen]
    if not cleaned:
        raise ValueError("Tick at least one step.")
    return cleaned


def clean_robo_steps(steps):
    """Combined MROBO + RealROBO steps in the fixed order, with the wait between updates and downloads."""
    updates, downloads, minutes = set(), {}, 0
    for step in steps or []:
        step = step or {}
        operation, provider = step.get("operation"), step.get("provider")
        if operation == "wait":
            try:
                minutes = max(0, min(WAIT_MAX_MINUTES, int(step.get("minutes") or 0)))
            except (TypeError, ValueError):
                raise ValueError("Wait must be a number of minutes.")
        elif provider in FLOW_PROVIDERS and operation == "update":
            updates.add(provider)
        elif provider in FLOW_PROVIDERS and operation in ROBO_DOWNLOADS:
            rule = step.get("date_rule") if step.get("date_rule") in DATE_RULES else "yesterday"
            downloads[(provider, operation)] = rule
    cleaned = [{"provider": p, "operation": "update"} for p in FLOW_PROVIDERS if p in updates]
    if cleaned and downloads and minutes:
        cleaned.append({"operation": "wait", "minutes": minutes})
    cleaned += [{"provider": p, "operation": op, "date_rule": downloads[(p, op)]}
                for p in FLOW_PROVIDERS for op in ROBO_DOWNLOADS if (p, op) in downloads]
    if not updates and not downloads:
        raise ValueError("Tick at least one step.")
    return cleaned


def set_flow(provider, run_time, steps, created_by):
    """A daily timer (MROBO, RealROBO, or both as "robo"): save its time and steps."""
    if provider not in FLOW_PROVIDERS and provider != ROBO_FLOW:
        raise ValueError("Unknown page.")
    job = f"flow:{provider}"
    cleaned = clean_robo_steps(steps) if provider == ROBO_FLOW else clean_flow_steps(steps)
    validate(job, run_time, DAYS, "yesterday")
    ensure_schema()
    today_done = run_time <= datetime.now().strftime("%H:%M")
    with connect_db() as conn:
        row = conn.execute("SELECT id FROM app.hub_schedules WHERE job = %s ORDER BY id LIMIT 1", (job,)).fetchone()
        if row:
            conn.execute("UPDATE app.hub_schedules SET run_time = %s, steps = %s, enabled = true, "
                         "last_run_date = %s WHERE id = %s",
                         (run_time, json.dumps(cleaned), date.today() if today_done else None, row[0]))
            return row[0]
        return conn.execute(
            "INSERT INTO app.hub_schedules (job, run_time, days, date_rule, created_by, last_run_date, steps) "
            "VALUES (%s, %s, %s, 'yesterday', %s, %s, %s) RETURNING id",
            (job, run_time, ",".join(DAYS), created_by, date.today() if today_done else None,
             json.dumps(cleaned))).fetchone()[0]


def set_enabled(schedule_id: int, enabled: bool):
    ensure_schema()
    with connect_db() as conn:
        return conn.execute("UPDATE app.hub_schedules SET enabled = %s WHERE id = %s",
                            (enabled, schedule_id)).rowcount


def delete(schedule_id: int):
    ensure_schema()
    with connect_db() as conn:
        return conn.execute("DELETE FROM app.hub_schedules WHERE id = %s", (schedule_id,)).rowcount


def job_label(job: str) -> str:
    if job in JOBS:
        return JOBS[job]
    if job == f"flow:{ROBO_FLOW}":
        return "MROBO + RealROBO daily flow"
    if job.startswith("flow:"):
        return FLOW_PROVIDERS.get(job[5:], job[5:]) + " daily flow"
    parts = job.split(":")
    if job.startswith("apis:") and len(parts) == 3:
        return f"{JOBS.get('apis:' + parts[1], parts[1].upper()).split(' (')[0]} - ID {parts[2]}"
    return job



def list_all():
    ensure_schema()
    with connect_db() as conn:
        schedules = conn.execute(
            "SELECT id, job, run_time, days, date_rule, enabled, created_by, last_run_date, last_status, last_detail, "
            "steps FROM app.hub_schedules ORDER BY run_time, id").fetchall()
        runs = conn.execute(
            "SELECT id, schedule_id, job, report_date, started_at, finished_at, status, detail "
            "FROM app.hub_schedule_runs ORDER BY started_at DESC LIMIT 30").fetchall()
    return {
        "schedules": [{"id": r[0], "job": r[1], "label": job_label(r[1]), "time": r[2], "days": r[3].split(","),
                       "date_rule": r[4], "enabled": r[5], "created_by": r[6],
                       "last_run_date": r[7].isoformat() if r[7] else None, "last_status": r[8],
                       "last_detail": r[9], "steps": r[10]} for r in schedules],
        "runs": [{"id": r[0], "schedule_id": r[1], "job": r[2], "label": job_label(r[2]),
                  "report_date": r[3].isoformat() if r[3] else None, "started_at": r[4].isoformat(),
                  "finished_at": r[5].isoformat() if r[5] else None, "status": r[6], "detail": r[7]}
                 for r in runs],
        "jobs": JOBS,
    }


def due_schedules(now: datetime):
    """Schedules whose time has come today and that have not run today.

    A time missed by more than MISSED_GRACE_MINUTES (hub or PC was off) is not caught up later:
    it is marked "missed" and waits for its next day, so nothing starts by surprise."""
    ensure_schema()
    day = DAYS[now.weekday()]
    cutoff_time = now - timedelta(minutes=MISSED_GRACE_MINUTES)
    cutoff = cutoff_time.strftime("%H:%M") if cutoff_time.date() == now.date() else "00:00"
    with connect_db() as conn:
        rows = conn.execute(
            "SELECT id, job, date_rule, steps, run_time FROM app.hub_schedules WHERE enabled AND run_time <= %s "
            "AND (last_run_date IS NULL OR last_run_date < %s) AND position(%s in days) > 0 ORDER BY run_time, id",
            (now.strftime("%H:%M"), now.date(), day)).fetchall()
        due = []
        for schedule_id, job, date_rule, steps, run_time in rows:
            if run_time < cutoff:
                conn.execute("UPDATE app.hub_schedules SET last_run_date = %s, last_status = 'missed', "
                             "last_detail = %s WHERE id = %s",
                             (now.date(), f"Skipped: the hub was not running at {run_time}. "
                                          "It will run at its next time.", schedule_id))
                continue
            conn.execute("UPDATE app.hub_schedules SET last_run_date = %s, last_status = 'queued', "
                         "last_detail = NULL WHERE id = %s", (now.date(), schedule_id))
            due.append((schedule_id, job, date_rule, steps))
    return due


class Scheduler:
    """Background thread: finds due schedules and runs them one at a time.

    run_step(provider, operation, report_date) must start one download and return its job id,
    raise BusyError if another download is running, or raise another error to fail the step.
    wait_step(job_id) must block until that download ends and return (status, detail).
    api_providers() returns the API keys that have at least one active ID."""

    class BusyError(Exception):
        pass

    def __init__(self, run_step, wait_step, api_providers, log, stop_step=None):
        self.run_step, self.wait_step, self.api_providers, self.log = run_step, wait_step, api_providers, log
        self.stop_step = stop_step
        self.jobs = queue.Queue()
        self.started = False
        self.current = None          # the run going on now (see live())
        self.stop_by = None
        self._lock = threading.Lock()

    def live(self):
        with self._lock:
            if not self.current:
                return None
            data = dict(self.current)
            data["steps"] = [dict(step) for step in self.current["steps"]]
            handle = data.pop("handle", None)
            data["kind"], data["job_id"] = handle if handle else (None, None)
            return data

    def stop(self, who, schedule_id=None):
        """Stop the run going on now (only that schedule's run when schedule_id is given)."""
        with self._lock:
            if not self.current or (schedule_id is not None and self.current["schedule_id"] != schedule_id):
                return False
            self.stop_by = who
            handle = self.current.get("handle")
        if self.stop_step and handle:
            self.stop_step(handle, who)
        return True

    def start(self):
        if self.started:
            return
        self.started = True
        try:
            ensure_schema()
            with connect_db() as conn:
                # Runs cut off by a hub restart: say so instead of showing "running" forever.
                conn.execute("UPDATE app.hub_schedule_runs SET status = 'stopped', finished_at = now(), "
                             "detail = 'The hub was closed while this was running.' WHERE status = 'running'")
                conn.execute("UPDATE app.hub_schedules SET last_status = 'stopped', "
                             "last_detail = 'The hub was closed before this finished.' "
                             "WHERE last_status IN ('queued', 'running')")
        except Exception:
            pass
        threading.Thread(target=self._watch, name="hub-scheduler", daemon=True).start()
        threading.Thread(target=self._work, name="hub-scheduler-worker", daemon=True).start()

    def run_now(self, schedule_id: int):
        ensure_schema()
        with connect_db() as conn:
            row = conn.execute("SELECT id, job, date_rule, steps FROM app.hub_schedules WHERE id = %s",
                               (schedule_id,)).fetchone()
            if row:
                conn.execute("UPDATE app.hub_schedules SET last_status = 'queued', last_detail = NULL "
                             "WHERE id = %s", (schedule_id,))
        if row:
            self.jobs.put(row)
        return bool(row)

    def _watch(self):
        while True:
            try:
                for row in due_schedules(datetime.now()):
                    self.jobs.put(row)
            except Exception:
                pass  # database briefly unavailable: try again next round
            time.sleep(CHECK_SECONDS)

    def _steps(self, job, date_rule="yesterday", steps=None):
        """[(provider, operation, account, report_date)] for one schedule; account "" means every ID."""
        def day(rule):
            return date.today() - timedelta(days=DATE_RULES.get(rule, 1))
        parts = job.split(":")
        if job == f"flow:{ROBO_FLOW}":
            return [("wait", "wait", str(step["minutes"]), None) if step["operation"] == "wait"
                    else (step["provider"], step["operation"], "",
                          None if step["operation"] == "update" else day(step.get("date_rule")))
                    for step in clean_robo_steps(steps)]
        if parts[0] == "flow":
            return [(parts[1], step["operation"], "", day(step.get("date_rule")))
                    for step in clean_flow_steps(steps)]
        if parts[0] != "apis":
            return [(parts[0], parts[1], "", day(date_rule))]
        if parts[1] == "all":
            return [(name, "transactions", "", day(date_rule)) for name in self.api_providers()]
        return [(parts[1], "transactions", parts[2] if len(parts) == 3 else "", day(date_rule))]

    def _work(self):
        while True:
            schedule_id, job, date_rule, steps = self.jobs.get()
            report_date = date.today() - timedelta(days=DATE_RULES.get(date_rule, 1))
            run_id = None
            try:
                plan = self._steps(job, date_rule, steps)
                if job.startswith("flow:"):
                    report_date = None  # each step has its own date
                with connect_db() as conn:
                    run_id = conn.execute(
                        "INSERT INTO app.hub_schedule_runs (schedule_id, job, report_date) VALUES (%s, %s, %s) "
                        "RETURNING id", (schedule_id, job, report_date)).fetchone()[0]
                    conn.execute("UPDATE app.hub_schedules SET last_status = 'running' WHERE id = %s",
                                 (schedule_id,))
                self.log("Scheduled run started", {"job": job_label(job),
                                                   "date": report_date.isoformat() if report_date else "per step"})
                results = []
                with self._lock:
                    self.stop_by = None
                    self.current = {"schedule_id": schedule_id, "job": job, "label": job_label(job), "handle": None,
                                    "started_at": datetime.now().isoformat(timespec="seconds"),
                                    "steps": [{"provider": p, "operation": o, "account": a,
                                               "date": d.isoformat() if d and o != "update" else None,
                                               "state": "waiting", "started_at": None, "finished_at": None,
                                               "detail": ""} for p, o, a, d in plan]}
                for index, (provider, operation, account, step_date) in enumerate(plan):
                    step = self.current["steps"][index]
                    if self.stop_by:
                        step["state"], step["detail"] = "skipped", f"Stopped by {self.stop_by}"
                        label = (f"Wait {account} minutes" if operation == "wait" else
                                 f"{FLOW_PROVIDERS.get(provider, provider)} {FLOW_OPERATIONS.get(operation, operation)}")
                        results.append((provider, False, f"{label}: skipped (stopped by {self.stop_by})"))
                        continue
                    step["state"] = "running"
                    step["started_at"] = datetime.now().isoformat(timespec="seconds")
                    result = self._run_one(provider, operation, step_date, account)
                    step["state"], step["detail"] = ("done" if result[1] else "failed"), result[2]
                    step["finished_at"] = datetime.now().isoformat(timespec="seconds")
                    results.append(result)
                    if run_id:  # show progress step by step
                        with connect_db() as conn:
                            conn.execute("UPDATE app.hub_schedule_runs SET detail = %s WHERE id = %s",
                                         ("; ".join(r[2] for r in results)[:4000], run_id))
                failed = [r for r in results if not r[1]]
                status = "done" if not failed else ("failed" if len(failed) == len(results) else "partly failed")
                if self.stop_by:
                    status = "stopped"
                detail = "; ".join(r[2] for r in results)[:4000] or "Nothing to run."
            except Exception as error:  # never let one bad run stop the scheduler
                status, detail = "failed", f"{error.__class__.__name__}: {error}"[:4000]
            with self._lock:
                self.current = None
            try:
                with connect_db() as conn:
                    if run_id:
                        conn.execute("UPDATE app.hub_schedule_runs SET finished_at = now(), status = %s, detail = %s "
                                     "WHERE id = %s", (status, detail, run_id))
                    conn.execute("UPDATE app.hub_schedules SET last_status = %s, last_detail = %s WHERE id = %s",
                                 (status, detail[:1000], schedule_id))
            except Exception:
                pass
            self.log("Scheduled run finished", {"job": job_label(job), "status": status, "detail": detail[:500]})

    def _run_one(self, provider, operation, report_date, account=""):
        """(name, ok, detail) for one download, waiting while another download is running."""
        if operation == "wait":
            return self._wait(int(account or 0))
        name = (f"{FLOW_PROVIDERS.get(provider, provider)} {FLOW_OPERATIONS.get(operation, operation)}"
                + (f" ID {account}" if account else "")
                + (f" ({report_date.strftime('%d-%m-%Y')})" if report_date and operation != "update" else ""))
        give_up = time.time() + BUSY_GIVE_UP_HOURS * 3600
        while True:
            if self.stop_by:
                return name, False, f"{name}: stopped by {self.stop_by} before it started"
            try:
                job_id = self.run_step(provider, operation, report_date, account)
                with self._lock:
                    if self.current is not None:
                        self.current["handle"] = job_id
                break
            except self.BusyError:
                if time.time() > give_up:
                    return name, False, f"{name}: another download kept running for {BUSY_GIVE_UP_HOURS} hours"
                time.sleep(BUSY_WAIT_SECONDS)
            except Exception as error:
                return name, False, f"{name}: could not start ({error})"
        status, detail = self.wait_step(job_id)
        with self._lock:
            if self.current is not None:
                self.current["handle"] = None
        ok = status in ("completed", "done", "success")
        return name, ok, f"{name}: {status}{(' - ' + detail) if detail else ''}"

    def _wait(self, minutes):
        """The pause between the updates and the downloads; Stop ends it early."""
        name = f"Wait {minutes} minutes"
        end = time.time() + minutes * 60
        while time.time() < end:
            if self.stop_by:
                return "wait", False, f"{name}: stopped by {self.stop_by}"
            with self._lock:
                if self.current is not None:
                    left = max(0, int(end - time.time()))
                    for step in self.current["steps"]:
                        if step["operation"] == "wait" and step["state"] == "running":
                            step["detail"] = f"{left // 60} min {left % 60:02d} s left"
            time.sleep(min(WAIT_TICK_SECONDS, max(0.0, end - time.time())))
        return "wait", True, f"{name}: done"
