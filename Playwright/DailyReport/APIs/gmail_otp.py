"""Read a login OTP from Gmail in the bot's own Chrome (read-only by design).

Used by Recharge Exchange and Ambika, whose logins email a one-time code. The bot's Chrome
(port 9222) must be signed in to the Gmail account that receives the code.

What this module does in Gmail, and nothing else:
  * opens ONE new tab and goes straight to a Gmail search link (no typing:
    Gmail's keyboard shortcuts could archive or delete mail);
  * reads the text of the search results list (sender, subject, preview line);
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
from datetime import datetime
from urllib.parse import quote

GMAIL_RESULT_ROWS = "div[role=main] tr.zA"
OTP_NEAR_WORD = re.compile(
    r"(?:otp|one[\s-]*time|verification|login|code|pin)\D{0,40}?\b(\d{4,8})\b", re.I)
ANY_CODE = re.compile(r"(?<![\d:/.,-])\b(\d{6})\b(?![\d:/.,-])")


def enabled(environ=None):
    environ = os.environ if environ is None else environ
    return (environ.get("REX_OTP_FROM_GMAIL") or "1").strip().lower() not in ("0", "no", "false", "off")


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
        self.url = search_url(environ, query)
        self.tab = None
        self.before = []
        self.problem = ""

    def _rows(self, first=False):
        if first:
            self.tab.goto(self.url, wait_until="domcontentloaded", timeout=45000)
        else:
            self.tab.reload(wait_until="domcontentloaded", timeout=45000)  # fresh search results
        if not self.tab.url.startswith("https://mail.google.com/"):  # sign-in or Gmail's welcome page
            raise RuntimeError("Gmail is not signed in in the bot's Chrome")
        try:
            self.tab.locator(GMAIL_RESULT_ROWS).first.wait_for(state="visible", timeout=8000)
        except Exception:
            return []  # no matching email yet
        return [re.sub(r"\s+", " ", text).strip() for text in self.tab.locator(GMAIL_RESULT_ROWS).all_inner_texts()[:8]]

    def start(self, opener_page=None, recent_minutes=None):
        """recent_minutes: Gmail is opened only after the portal asked for the OTP, so
        an email from the last few minutes may already be the code: keep those usable."""
        try:
            self.tab = self.context.new_page()
            self.tab.bring_to_front()  # visible, so you can see the bot checking Gmail
            self.before = self._rows(first=True)
            if recent_minutes:
                self.before = [row for row in self.before if not is_recent(row, recent_minutes)]
            print(f"Gmail opened for the OTP ({len(self.before)} older matching email(s) ignored).")
            if opener_page is not None:
                opener_page.bring_to_front()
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

    def wait_for_code(self, timeout_seconds=90, poll_seconds=6):
        if self.tab is None:
            return ""
        deadline = time.time() + timeout_seconds
        while time.time() < deadline:
            try:
                for row in new_rows(self.before, self._rows()):
                    code = extract_code(row)
                    if code:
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
