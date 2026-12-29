"""Read a login OTP from Gmail in the bot's own Chrome (read-only by design).

Used by Recharge Exchange and Ambika, whose logins email a one-time code. The bot's Chrome
(port 9222) must be signed in to the Gmail account that receives the code.

What this module does in Gmail, and nothing else:
  * opens ONE new tab on the Gmail INBOX (no typing: Gmail's keyboard shortcuts
    could archive or delete mail). The inbox shows a new email the moment it
    arrives; Gmail's search can lag a minute or more behind, so the inbox is faster;
  * reads the text of the list rows (sender, subject, preview line) and keeps only
    the rows from the portal (its name or email address matches the search words);
  * many portals put the code further down the email than Gmail's preview line
    ("... OTP Details : 123456"), so when a NEW email from the portal has no code in
    its preview, the bot opens that conversation by its link (no click, no key) and
    reads the newest message in it, then goes back to the list;
  * if nothing arrives in the inbox for a while (the email may have gone to the
    Updates or Promotions tab), it looks in All Mail, which holds every tab;
  * never clicks, never opens an email, never presses a key;
  * closes the tab when done.
The code is never printed, logged or saved. Only emails that appear AFTER the
login button was clicked are used, so an old code is never reused.

Settings (optional, in Playwright/DailyReport/.env; none are secrets):
  REX_OTP_FROM_GMAIL=0          turn the Gmail reading off (type the OTP by hand)
  REX_OTP_GMAIL_ACCOUNT=0       which signed-in Google account: 0, 1, ... or its email
  REX_OTP_SENDER=rechargeexchange   Gmail search text for the sender
"""
import os
import re
import time
from datetime import datetime, timedelta
from urllib.parse import quote

GMAIL_RESULT_ROWS = "div[role=main] tr.zA"
OTP_NEAR_WORD = re.compile(
    r"(?:otp|one[\s-]*time|verification|login|code|pin)\D{0,40}?\b(\d{4,8})\b", re.I)
ANY_CODE = re.compile(r"(?<![\d:/.,-])\b(\d{6})\b(?![\d:/.,-])")


def enabled(environ=None):
    environ = os.environ if environ is None else environ
    return (environ.get("REX_OTP_FROM_GMAIL") or "1").strip().lower() not in ("0", "no", "false", "off")


def _account(environ):
    return quote((environ.get("REX_OTP_GMAIL_ACCOUNT") or "0").strip() or "0", safe="@.")


def match_words(environ=None, query=None):
    """Lower-case words without spaces; a row is the portal's when one of them is in it
    (its text or the sender's address), e.g. "rechargeexchange" matches "Recharge Exchange"."""
    environ = os.environ if environ is None else environ
    # Recharge Exchange mails come from "admin" with the subject "Otp For Login".
    text = query or (environ.get("REX_OTP_SENDER") or "rechargeexchange") + " otpforlogin"
    words = [re.sub(r"[^a-z0-9]", "", word.lower()) for word in re.split(r"[\s,|]+", text)]
    return [word for word in words if len(word) >= 3 and word not in ("from", "newer", "older")]


def row_matches(row, words):
    flat = re.sub(r"[^a-z0-9]", "", (row or "").lower())
    return any(word in flat for word in words)


def inbox_url(environ=None, view="inbox"):
    environ = os.environ if environ is None else environ
    return f"https://mail.google.com/mail/u/{_account(environ)}/#{view}"


def search_url(environ=None, query=None):
    """Gmail search link. query: words to look for (e.g. "ambika"), instead of the
    Recharge Exchange sender."""
    environ = os.environ if environ is None else environ
    account = (environ.get("REX_OTP_GMAIL_ACCOUNT") or "0").strip() or "0"
    if query:
        query = f"{query} newer_than:1d"
    else:
        sender = (environ.get("REX_OTP_SENDER") or "rechargeexchange").strip() or "rechargeexchange"
        query = f"from:({sender}) newer_than:1d"
    return f"https://mail.google.com/mail/u/{quote(account, safe='@.')}/#search/{quote(query, safe='')}"


# Only an email that talks about an OTP can hold the code. The same sender also mails
# other things (Recharge Exchange's "Stock Credit" with amounts like 500000).
OTP_EMAIL = re.compile(r"\botp\b|one[\s-]*time[\s-]*(?:password|code|pin)|verification\s*code|login\s*code", re.I)


def is_otp_email(text):
    return bool(OTP_EMAIL.search(text or ""))


# The time written inside the email, e.g. "at 26-Dec-2026 05:48:22 PM" (Recharge Exchange)
# or "26/12/2026 17:48". A code is used only if its email is from this login.
EMAIL_TIME = re.compile(
    r"(\d{1,2})[-/ ]([A-Za-z]{3,9}|\d{1,2})[-/ ](\d{4})[ ,T]+(\d{1,2}):(\d{2})(?::(\d{2}))?\s*([AaPp][Mm])?")
MONTHS = {m: i for i, m in enumerate(["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"], 1)}


def email_time(text):
    """The newest date-and-time written in the email text, or None."""
    found = []
    for day, month, year, hour, minute, second, half in EMAIL_TIME.findall(text or ""):
        try:
            month_no = int(month) if month.isdigit() else MONTHS.get(month[:3].lower())
            hour_no = int(hour)
            if half:
                hour_no = hour_no % 12 + (12 if half.lower() == "pm" else 0)
            found.append(datetime(int(year), int(month_no), int(day), hour_no, int(minute), int(second or 0)))
        except (TypeError, ValueError):
            continue
    return max(found) if found else None


def sent_too_early(text, since, slack_seconds=60):
    """True if the email's own time (or Gmail's "6:01 PM") shows it was sent before this login."""
    stamp = email_time(text)
    if stamp is not None:
        return (since - stamp).total_seconds() > slack_seconds
    found = ROW_TIME.findall(text or "")
    if found:
        minutes = (datetime.now() - since).total_seconds() / 60
        return not is_recent(text, minutes + slack_seconds / 60)
    return False


def masked(code):
    """"49****": enough to compare with the email in Gmail, without writing the whole code."""
    return code[:2] + "*" * max(0, len(code) - 2)


def time_note(text):
    """The time the email itself shows, for the log."""
    stamp = email_time(text)
    if stamp is not None:
        return stamp.strftime("%d-%b %I:%M:%S %p")
    found = ROW_TIME.search(text or "")
    return f"Gmail time {found.group(0)}" if found else "no time shown"


def extract_code(text):
    """The OTP in one result row's text, or '' if there isn't a clear one."""
    text = re.sub(r"\s+", " ", text or "")
    match = OTP_NEAR_WORD.search(text)
    if match:
        return match.group(1)
    codes = set(ANY_CODE.findall(text))
    return codes.pop() if len(codes) == 1 else ""


ROW_TIME = re.compile(r"\b(\d{1,2}):(\d{2})\s*([AaPp])\.?\s*[Mm]\b")


def is_recent(row, minutes, now=None):
    """True if a result row's time (Gmail shows "6:09 PM" for today's emails) is
    within the last `minutes`. Older days show a date, so they are never recent."""
    found = ROW_TIME.findall(row or "")
    if not found:
        return False
    hour, minute, half = found[-1]
    hour = int(hour) % 12 + (12 if half.lower() == "p" else 0)
    now = now or datetime.now()
    sent = now.replace(hour=hour, minute=int(minute), second=0, microsecond=0)
    age = (now - sent).total_seconds()
    return -120 <= age <= minutes * 60 + 60


def new_rows(before, now):
    """Result rows that were not there (or read differently) before login."""
    seen = set(before)
    return [row for row in now if row not in seen]


class GmailOtpWatcher:
    """Open before clicking Login (to note what is already in the inbox), then
    wait_for_code() once the portal asks for the OTP."""

    def __init__(self, context, environ=None, query=None):
        self.context = context
        self.environ = os.environ if environ is None else environ
        self.words = match_words(self.environ, query)
        self.url = inbox_url(self.environ)
        self.view = "inbox"
        self.tab = None
        self.before = []
        self.problem = ""
        self.opened_at = time.time()
        self.recent_minutes = None
        self.login_started = None  # epoch seconds the portal login began: older codes are never used
        self.threads = {}   # row text -> Gmail conversation id, to open one whose code is not in the preview
        self.tried = set()

    def _open(self, view):
        self.view = view
        self.tab.goto(inbox_url(self.environ, view), wait_until="domcontentloaded", timeout=45000)

    def _rows(self, first=False, reload=False):
        """The portal's rows in the list now shown (newest first). The inbox updates by
        itself when an email arrives, so most reads need no reload."""
        if first:
            self._open("inbox")
        elif reload:
            self.tab.reload(wait_until="domcontentloaded", timeout=45000)
        if not self.tab.url.startswith("https://mail.google.com/"):  # sign-in or Gmail's welcome page
            raise RuntimeError("Gmail is not signed in in the bot's Chrome")
        try:
            self.tab.locator(GMAIL_RESULT_ROWS).first.wait_for(state="visible", timeout=8000 if first or reload else 1500)
        except Exception:
            return []  # empty list
        rows = self.tab.locator(GMAIL_RESULT_ROWS).evaluate_all(
            "rows => rows.slice(0, 25).map(r => [r.innerText, "
            "[...r.querySelectorAll('[email]')].map(e => e.getAttribute('email')).join(' '), "
            "(r.querySelector('[data-legacy-thread-id]') || {getAttribute: () => ''}).getAttribute('data-legacy-thread-id') || '', "
            "(r.querySelector('.y2') || {textContent: ''}).textContent])")
        found = []
        for text, emails, thread, snippet in rows:
            text = re.sub(r"\s+", " ", text or "").strip()
            # The preview's full text (the list cuts it off on screen).
            full = re.sub(r"\s+", " ", snippet or "").strip()
            if full and full not in text:
                text = f"{text} {full}"
            if row_matches(text + " " + (emails or ""), self.words):
                found.append(text)
                if thread:
                    self.threads[text] = thread
        return found[:8]

    def _code_from_thread(self, row, since=None):
        """Open the conversation of a new row by its link and read the newest message's code."""
        thread = self.threads.get(row)
        if not thread:
            return ""
        back = self.view
        try:
            self.tab.goto(inbox_url(self.environ, f"{back}/{thread}"), wait_until="domcontentloaded", timeout=45000)
            bodies = self.tab.locator("div[role=main] div.a3s")
            bodies.last.wait_for(state="visible", timeout=10000)
            body = bodies.last.inner_text()  # the newest message is the last one
            if since is not None and sent_too_early(body, since):
                print(f"Skipped an older OTP email in the opened mail ({time_note(body)}).")
                return ""
            return extract_code(body)
        except Exception:
            return ""
        finally:
            try:
                self._open(back)
            except Exception:
                pass

    def start(self, opener_page=None, recent_minutes=None):
        """recent_minutes: Gmail is opened only after the portal asked for the OTP, so
        an email from the last few minutes may already be the code: keep those usable."""
        try:
            self.opened_at = time.time()
            self.recent_minutes = recent_minutes
            self.tab = self.context.new_page()  # no bring_to_front: Chrome stays minimized
            self.before = self._rows(first=True)
            if recent_minutes:
                self.before = [row for row in self.before if not is_recent(row, recent_minutes)]
            print(f"Gmail opened for the OTP ({len(self.before)} older matching email(s) ignored).")
            return True
        except Exception as error:
            self.problem = str(error)
            if "not signed in" in self.problem:
                # Leave Google's sign-in page open so you can sign in to Gmail once;
                # the next run then reads the OTP by itself. The bot never types there.
                self.tab = None
                self.problem = ("Gmail is not signed in in the bot's Chrome. A Gmail tab was left open: "
                                "sign in there once, then the next run reads the OTP by itself")
            else:
                self.close()
            return False

    def wait_for_code(self, timeout_seconds=90, poll_seconds=2, reload_every=15, all_mail_after=40):
        """Reads the inbox every 2 seconds (it updates by itself) and reloads it every 15
        seconds in case Gmail missed a push. After 40 seconds without the email it also
        looks in All Mail, in case Gmail filed it under Updates or Promotions."""
        if self.tab is None:
            return ""
        started = time.time()
        deadline = started + timeout_seconds
        last_reload = started
        while time.time() < deadline:
            try:
                reload = time.time() - last_reload >= reload_every
                if self.view == "inbox" and time.time() - started >= all_mail_after:
                    self._open("all")  # every tab, newest first
                    reload, last_reload = False, time.time()
                    # All Mail also lists older, already-used codes: only emails from
                    # since Gmail was opened (plus a minute) may be the new code.
                    window = (time.time() - self.opened_at) / 60 + 1 + (self.recent_minutes or 0)
                    self.before += [row for row in self._rows() if not is_recent(row, window)]
                elif reload:
                    last_reload = time.time()
                since = (datetime.fromtimestamp(self.login_started) if self.login_started
                         else datetime.fromtimestamp(self.opened_at) - timedelta(minutes=self.recent_minutes or 0))
                for row in new_rows(self.before, self._rows(reload=reload)):
                    if not is_otp_email(row):
                        continue  # e.g. a wallet / stock credit mail from the same sender
                    code = extract_code(row)
                    if code and self.login_started and time_note(row) == "no time shown":
                        # No time anywhere: it cannot be proved to be this login's code, so it is not typed.
                        if row not in self.tried:
                            print(f"Skipped an OTP email {masked(code)} that shows no time (cannot tell if it is new).")
                            self.tried.add(row)
                        continue
                    if code and sent_too_early(row, since):
                        if row not in self.tried:
                            print(f"Skipped an older OTP email {masked(code)} ({time_note(row)}; "
                                  f"login began {since:%I:%M:%S %p}).")
                            self.tried.add(row)
                        continue  # never open an old email: its thread can hold other old codes
                    if not code and row not in self.tried:
                        self.tried.add(row)
                        code = self._code_from_thread(row, since)
                    if code:
                        print(f"OTP email found {int(time.time() - started)} s after Gmail was checked: "
                              f"code {masked(code)} ({time_note(row)}; login began {since:%I:%M:%S %p}).")
                        return code
            except Exception as error:
                self.problem = str(error)
                return ""
            time.sleep(poll_seconds)
        self.problem = f"no new email with a code within {timeout_seconds} seconds"
        return ""

    def close(self):
        try:
            if self.tab is not None:
                self.tab.close()
        except Exception:
            pass
        self.tab = None
