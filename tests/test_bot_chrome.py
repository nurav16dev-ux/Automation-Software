import sys
import unittest
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "Playwright" / "DailyReport"))
import bot_chrome  # noqa: E402


class FakeBrowser:
    def __init__(self):
        self.alive = True
        self.contexts = [object()]

    def is_connected(self):
        return self.alive


class FakePlaywright:
    def __init__(self):
        self.made = []
        self.chromium = self

    def connect_over_cdp(self, url):
        self.made.append(FakeBrowser())
        return self.made[-1]


class LiveChromeTest(unittest.TestCase):
    def test_reconnects_after_chrome_closed(self):
        pw = FakePlaywright()
        seen = []
        with mock.patch.object(bot_chrome, "ensure_open", return_value=True) as opened:
            live = bot_chrome.LiveChrome(pw, on_context=seen.append)
            first = live.context()
            self.assertIs(live.context(), first)
            self.assertEqual(len(pw.made), 1)
            pw.made[0].alive = False  # the person closed Chrome
            second = live.context()
            self.assertEqual(len(pw.made), 2)
            self.assertIsNot(second, first)
            self.assertEqual(seen, [first, second])  # location set again on the new connection
            self.assertEqual(opened.call_count, 2)

    def test_ensure_open_starts_chrome_when_closed(self):
        answers = iter([False, False, True])
        with mock.patch.object(bot_chrome, "ready", side_effect=lambda *a, **k: next(answers)), \
                mock.patch.object(bot_chrome, "open_chrome") as start, mock.patch.object(bot_chrome.time, "sleep"):
            self.assertTrue(bot_chrome.ensure_open())
            start.assert_called_once()

    def test_ensure_open_gives_up(self):
        with mock.patch.object(bot_chrome, "ready", return_value=False), \
                mock.patch.object(bot_chrome, "open_chrome"), mock.patch.object(bot_chrome.time, "sleep"):
            self.assertFalse(bot_chrome.ensure_open(wait_seconds=3))


class HubChromeCheckTest(unittest.TestCase):
    def test_start_opens_closed_chrome_and_reports_it(self):
        import hub_api
        answers = iter([False, True])
        with mock.patch.object(hub_api, "bot_chrome_ready", side_effect=lambda *a, **k: next(answers)), \
                mock.patch.object(hub_api, "_open_bot_chrome") as start, mock.patch.object(hub_api.time, "sleep"):
            note = hub_api.ensure_bot_chrome()
        start.assert_called_once()
        self.assertIn("opened again", note)

    def test_start_refused_when_chrome_cannot_open(self):
        import hub_api
        with mock.patch.object(hub_api, "bot_chrome_ready", return_value=False), \
                mock.patch.object(hub_api, "_open_bot_chrome"), mock.patch.object(hub_api.time, "sleep"):
            with self.assertRaises(hub_api.HTTPException) as caught:
                hub_api.ensure_bot_chrome()
        self.assertEqual(caught.exception.status_code, 409)

    def test_ready_chrome_needs_nothing(self):
        import hub_api
        with mock.patch.object(hub_api, "bot_chrome_ready", return_value=True), \
                mock.patch.object(hub_api, "_open_bot_chrome") as start:
            self.assertEqual(hub_api.ensure_bot_chrome(), "")
        start.assert_not_called()


if __name__ == "__main__":
    unittest.main()
