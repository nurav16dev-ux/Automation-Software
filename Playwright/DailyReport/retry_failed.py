"""Run every failed ID once more after the first loop has finished.

Used by the hub's MROBO / RealROBO bots (Statistics, Export, Purchase, Update Purchase)
and the API transaction downloads. Only "try again" failures are retried: timeouts, a page or element Playwright could not
reach, a closed tab, a download that did not arrive. A wrong username or password, or a
login that is missing from .env, is not retried, because a second try would fail the
same way (and can lock the ID).
"""
import re
import time

# Errors that a second attempt cannot fix.
NO_RETRY = re.compile(
    r"invalid\s*(user|login|credential|password)"
    r"|incorrect|wrong\s*password|password\s*(is\s*)?(missing|blank|empty|not\s*set)"
    r"|(username|login|credentials?)\s*(is\s*|are\s*)?(missing|blank|empty|not\s*(set|configured))"
    r"|missing\s*(username|password|login|credential)"
    r"|account\s*(is\s*)?(blocked|locked|disabled|suspended|inactive)"
    r"|\botp\b"
    r"|invalid\s*ip|ip\s*(and|/)\s*location",  # the portal refuses this PC: a retry only wastes time
    re.IGNORECASE,
)


# MROBO / RealROBO: a failure while signing in is tried again only once (the one
# retry pass below), never more, so an ID is signed in at most twice per run.
LOGIN_FAILURE = re.compile(
    r"log\s*-?\s*in|sign\s*-?\s*in|dashboard\s*not\s*reached|did\s*not\s*reach\s*the\s*dashboard"
    r"|\bpin\b|\botp\b|captcha",
    re.IGNORECASE,
)


# True while the retry pass runs. Update Purchase then never accepts a portal
# confirm / OK prompt and never clicks an operator again that was already clicked.
IN_RETRY = False


# Only these first-pass results are tried again (not "CONFIG ERROR", "NO DATA", "EXCEL OPEN" ...).
RETRY_STATUSES = {"FAILED", "PARTIAL", "ERROR", "TIMEOUT", "DOWNLOAD FAILED"}


def should_retry(result, ok_statuses=(), no_login_retry=False):
    if str(result.get("status", "")).strip().upper() not in RETRY_STATUSES:
        return False
    error = " ".join(str(result.get(k) or "") for k in ("error", "details")).replace("\u200b", "")
    return not NO_RETRY.search(error)


def retry_failed_once(accounts, results, run_one, ok_statuses, save, label=lambda a: a["name"],
                      no_login_retry=False):
    """accounts[i] produced results[i]. Each retryable failure is run once more with
    run_one(account); its result replaces the first one. save(results) is called after
    every change so the hub's live summary follows along.
    no_login_retry=True (MROBO / RealROBO): the log says which retries are a login retry;
    there is only this one pass, so a failed login is retried once and never more."""
    ok = {s.upper() for s in ok_statuses}
    todo = [i for i, result in enumerate(results) if i < len(accounts) and should_retry(result, ok)]
    if not todo:
        return results

    print("\n" + "=" * 65)
    print(f"RETRYING {len(todo)} FAILED ID(S) ONCE MORE")
    print("=" * 65)
    global IN_RETRY
    IN_RETRY = True
    try:
        _retry_each(todo, accounts, results, run_one, ok, save, label, no_login_retry)
        # Still failing because the portal was busy or slow: wait a minute, then one last try.
        # Never a login failure (an ID is signed in at most twice per run) and never a wrong login.
        busy = [i for i in todo if should_retry(results[i], ok) and _busy_failure(results[i])
                and not (no_login_retry and LOGIN_FAILURE.search(str(results[i].get("error") or "")))]
        if busy:
            print("\n" + "=" * 65)
            print(f"THE PORTAL WAS BUSY: WAITING {BUSY_WAIT_SECONDS} SECONDS, THEN TRYING {len(busy)} ID(S) ONE LAST TIME")
            print("=" * 65)
            time.sleep(BUSY_WAIT_SECONDS)
            _retry_each(busy, accounts, results, run_one, ok, save, label, no_login_retry)
    finally:
        IN_RETRY = False
    return results


# "The portal took too long" and other busy-site failures: worth one more try after a pause.
BUSY_FAILURE = re.compile(
    r"timeout|timed\s*out|took\s*too\s*long|busy|try\s*again\s*later|too\s*many\s*requests"
    r"|\b(429|500|502|503|504)\b|net::err_|err_connection|err_timed_out|did\s*not\s*(load|arrive|appear)",
    re.IGNORECASE,
)
BUSY_WAIT_SECONDS = 60


def _busy_failure(result):
    text = " ".join(str(result.get(k) or "") for k in ("error", "details"))
    return bool(BUSY_FAILURE.search(text))


def _retry_each(todo, accounts, results, run_one, ok, save, label, no_login_retry):
    for number, i in enumerate(todo, start=1):
        account = accounts[i]
        first = results[i]
        login = no_login_retry and LOGIN_FAILURE.search(str(first.get("error") or ""))
        kind = "LOGIN RETRY (last login try for this ID)" if login else "RETRY"
        print(f"\n{kind} {number}/{len(todo)}: {label(account)} (first error: {first.get('error') or first.get('status')})")
        results[i] = {**first, "status": "RETRYING", "error": ""}
        save(results)
        try:
            result = run_one(account)
        except Exception as error:  # one ID's retry must not stop the others
            result = {**first, "error": str(error)}
        if str(result.get("status", "")).upper() in ok:
            print(f"RETRY OK: {label(account)}")
        else:
            print(f"RETRY FAILED AGAIN: {label(account)} -> {result.get('error') or result.get('status')}")
        results[i] = result
        save(results)
