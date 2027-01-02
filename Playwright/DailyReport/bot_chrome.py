"""The bots' own Chrome (remote debugging on port 9222, started by run.bat).

If that Chrome is closed during a run, every later ID used to fail with
"Target page, context or browser has been closed". LiveChrome checks the
connection before each ID: when Chrome is gone it opens it again exactly as
run.bat does (minimized, same profile) and reconnects, so only the ID that was
running at that moment fails, and the retry pass runs it again.
"""
import os
import subprocess
import time
import urllib.request
from pathlib import Path

CDP_URL = "http://127.0.0.1:9222"


def ready(timeout=2):
    try:
        with urllib.request.urlopen(CDP_URL + "/json/version", timeout=timeout) as response:
            return response.status == 200
    except Exception:
        return False


def open_chrome():
    """Start the bot Chrome with the same switches as run.bat (Windows only)."""
    if os.name != "nt":
        return False
    profile = Path(os.environ.get("LOCALAPPDATA", "")) / "RupeeBiz" / "PlaywrightChrome"
    subprocess.Popen(["cmd", "/c", "start", "", "/min", "chrome.exe", "--start-minimized",
                      "--disable-features=HttpsUpgrades,HttpsFirstBalancedModeAutoEnable",
                      "--disable-background-timer-throttling", "--disable-backgrounding-occluded-windows",
                      "--disable-renderer-backgrounding", "--remote-debugging-port=9222",
                      f"--user-data-dir={profile}"], stdin=subprocess.DEVNULL,
                     stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    return True


def ensure_open(wait_seconds=20):
    """True when the bot Chrome answers, opening it first if it is closed."""
    if ready():
        return True
    print("The bot Chrome is closed. Opening it again (minimized)...")
    try:
        open_chrome()
    except OSError as error:
        print(f"Could not start the bot Chrome: {error}")
    for _ in range(wait_seconds):
        time.sleep(1)
        if ready():
            print("Bot Chrome is open again.")
            return True
    return False


class LiveChrome:
    """Keeps one CDP connection to the bot Chrome, reconnecting when it was closed."""

    def __init__(self, playwright, cdp=CDP_URL, on_context=None):
        self.playwright = playwright
        self.cdp = cdp
        self.on_context = on_context  # e.g. configure_location, run again on every new connection
        self._browser = None
        self._context = None

    def _connected(self):
        try:
            return self._browser is not None and self._browser.is_connected()
        except Exception:
            return False

    def browser(self):
        if self._connected():
            return self._browser
        first = self._browser is None
        if not first:
            print("\nThe bot Chrome was closed during the run. Reconnecting...")
        ensure_open()
        try:
            self._browser = self.playwright.chromium.connect_over_cdp(self.cdp)
        except Exception as error:
            raise RuntimeError("Could not connect to the bot Chrome. Start it with run.bat "
                               "(remote debugging on port 9222) and keep it open.") from error
        self._context = None
        print("Connected to Chrome through CDP." if first else "Reconnected to the bot Chrome.")
        return self._browser

    def context(self):
        """The Chrome profile's own context (contexts[0])."""
        browser = self.browser()
        if self._context is None or self._context not in browser.contexts:
            if not browser.contexts:
                raise RuntimeError("Chrome CDP connection has no existing browser context. "
                                   "Close Chrome and restart it with run.bat.")
            self._context = browser.contexts[0]
            if self.on_context:
                self.on_context(self._context)
        return self._context
