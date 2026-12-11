"""Run every failed ID once more after the first loop has finished.

Used by the hub's MROBO / RealROBO bots (Statistics, Export, Purchase, Update Purchase)
and the API transaction downloads. Only "try again" failures are retried: timeouts, a page or element Playwright could not
reach, a closed tab, a download that did not arrive. A wrong username or password, or a
login that is missing from .env, is not retried, because a second try would fail the
same way (and can lock the ID).
"""
import re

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


# Only these first-pass results are tried again (not "CONFIG ERROR", "NO DATA", "EXCEL OPEN" ...).
RETRY_STATUSES = {"FAILED", "PARTIAL", "ERROR", "TIMEOUT", "DOWNLOAD FAILED"}


def should_retry(result, ok_statuses=()):
    if str(result.get("status", "")).strip().upper() not in RETRY_STATUSES:
        return False
    error = " ".join(str(result.get(k) or "") for k in ("error", "details"))
    return not NO_RETRY.search(error.replace("\u200b", ""))


def retry_failed_once(accounts, results, run_one, ok_statuses, save, label=lambda a: a["name"]):
    """accounts[i] produced results[i]. Each retryable failure is run once more with
    run_one(account); its result replaces the first one. save(results) is called after
    every change so the hub's live summary follows along."""
    ok = {s.upper() for s in ok_statuses}
    todo = [i for i, result in enumerate(results) if i < len(accounts) and should_retry(result, ok)]
    if not todo:
        return results

    print("\n" + "=" * 65)
    print(f"RETRYING {len(todo)} FAILED ID(S) ONCE MORE")
    print("=" * 65)
    for number, i in enumerate(todo, start=1):
        account = accounts[i]
        first = results[i]
        print(f"\nRETRY {number}/{len(todo)}: {label(account)} (first error: {first.get('error') or first.get('status')})")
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
    return results
