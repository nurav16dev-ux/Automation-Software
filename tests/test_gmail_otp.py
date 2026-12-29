import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "Playwright" / "DailyReport" / "APIs"))
import gmail_otp  # noqa: E402


class GmailOtpTests(unittest.TestCase):
    def test_code_next_to_otp_word(self):
        row = "Recharge Exchange Login OTP - Your OTP for login is 482913. Valid for 10 minutes 12:38 PM"
        self.assertEqual(gmail_otp.extract_code(row), "482913")

    def test_single_six_digit_number_without_keyword(self):
        self.assertEqual(gmail_otp.extract_code("Recharge Exchange - Use 551203 to sign in 12:38 PM"), "551203")

    def test_no_guessing_when_unclear(self):
        self.assertEqual(gmail_otp.extract_code("Recharge Exchange - Statement 2026 9876543210 12:38 PM"), "")
        self.assertEqual(gmail_otp.extract_code("Recharge Exchange - 111111 or 222222"), "")
        self.assertEqual(gmail_otp.extract_code(""), "")

    def test_only_rows_that_are_new_since_login(self):
        before = ["Recharge Exchange OTP is 111111 Dec 9"]
        now = ["Recharge Exchange (2) OTP is 222222 12:38 PM", "Recharge Exchange OTP is 111111 Dec 9"]
        self.assertEqual(gmail_otp.new_rows(before, now), ["Recharge Exchange (2) OTP is 222222 12:38 PM"])

    def test_search_link_and_switch(self):
        url = gmail_otp.search_url({"REX_OTP_GMAIL_ACCOUNT": "office@example.com"})
        self.assertTrue(url.startswith("https://mail.google.com/mail/u/office@example.com/#search/"))
        self.assertIn("rechargeexchange", url)
        self.assertTrue(gmail_otp.enabled({}))
        self.assertFalse(gmail_otp.enabled({"REX_OTP_FROM_GMAIL": "0"}))


    def test_search_link_for_other_portal(self):
        url = gmail_otp.search_url({}, query="ambika")
        self.assertIn("ambika%20newer_than%3A1d", url)
        self.assertNotIn("rechargeexchange", url)
        self.assertIn("rechargeexchange", gmail_otp.search_url({}))

    def test_recent_email_kept_when_gmail_opened_after_the_otp_prompt(self):
        from datetime import datetime
        now = datetime(2026, 12, 21, 18, 10)
        self.assertTrue(gmail_otp.is_recent("Ambika Your OTP is 123456 6:07 PM", 10, now))
        self.assertFalse(gmail_otp.is_recent("Ambika Your OTP is 123456 5:40 PM", 10, now))
        self.assertFalse(gmail_otp.is_recent("Ambika Your OTP is 123456 Dec 20", 10, now))


    def test_rows_are_matched_by_name_or_sender_address(self):
        words = gmail_otp.match_words({}, None)
        self.assertTrue(gmail_otp.row_matches("Recharge Exchange OTP 123456 6:07 PM", words))
        self.assertTrue(gmail_otp.row_matches("RX Team OTP 123456 noreply@rechargeexchange.com", words))
        self.assertFalse(gmail_otp.row_matches("Amazon Your order 6:07 PM", words))
        self.assertTrue(gmail_otp.row_matches("AMBIKA RECHARGE login", gmail_otp.match_words({}, "ambika")))
        self.assertEqual(gmail_otp.inbox_url({}), "https://mail.google.com/mail/u/0/#inbox")

    def test_a_non_otp_mail_from_the_same_sender_is_never_used(self):
        stock = ("admin 2 Stock Credit - Dear User Wallet Credited - TRUEHOST IT SERVICES PRIVATE "
                 "LIMITED(12014) Amount 500000 Regards Recharge Exchange 5:46 PM")
        otp = "admin 4 Otp For Login - Dear User One Time Password For Login 492212 at 26-Dec-2026 05:48:22 PM"
        self.assertFalse(gmail_otp.is_otp_email(stock))
        self.assertTrue(gmail_otp.is_otp_email(otp))
        self.assertTrue(gmail_otp.is_otp_email("Recharge Pee : LOGIN OTP - Login OTP As per your request"))
        self.assertEqual(gmail_otp.extract_code(otp), "492212")

    def test_an_otp_email_from_before_this_login_is_not_used(self):
        from datetime import datetime
        login = datetime(2026, 12, 26, 18, 5)
        self.assertEqual(gmail_otp.email_time("One Time Password For Login 492212 at 26-Dec-2026 05:48:22 PM"),
                         datetime(2026, 12, 26, 17, 48, 22))
        self.assertTrue(gmail_otp.sent_too_early("OTP 492212 at 26-Dec-2026 05:48:22 PM", login))
        self.assertFalse(gmail_otp.sent_too_early("OTP 551203 at 26-Dec-2026 06:05:40 PM", login))
        self.assertFalse(gmail_otp.sent_too_early("Login OTP 551203", login))  # no time written: allowed


class InboxWatchTests(unittest.TestCase):
    """A fake Gmail page: the new OTP email appears in the inbox without a reload."""

    def test_new_inbox_email_is_read_fast_and_old_codes_never_reused(self):
        import time
        try:
            from playwright.sync_api import sync_playwright
        except ImportError:
            self.skipTest("Playwright is not installed")
        if not Path("/usr/bin/google-chrome").exists():
            self.skipTest("No Chrome for the browser test")
        old = "Dec 20"  # an older email (Gmail shows a date for earlier days)
        page_html = """<html><body><div role=main><table><tbody id=list>
          <tr class=zA><td><span email="noreply@rechargeexchange.com">RX</span> Your OTP is 111111 %s</td></tr>
          <tr class=zA><td><span email="shop@amazon.in">Amazon</span> Code 999999 order</td></tr>
        </tbody></table></div><script>
          if (location.hash === "#inbox") setTimeout(() => {
            const tr = document.createElement("tr"); tr.className = "zA";
            tr.innerHTML = '<td><span email="noreply@rechargeexchange.com">RX</span> Your OTP is 482913 now</td>';
            document.getElementById("list").prepend(tr);
          }, 2500);
        </script></body></html>""" % old
        with sync_playwright() as p:
            browser = p.chromium.launch(executable_path="/usr/bin/google-chrome", headless=True)
            context = browser.new_context()
            context.route("https://mail.google.com/**", lambda route: route.fulfill(content_type="text/html", body=page_html))
            watcher = gmail_otp.GmailOtpWatcher(context, {})
            self.assertTrue(watcher.start())
            begun = time.time()
            self.assertEqual(watcher.wait_for_code(timeout_seconds=20), "482913")
            self.assertLess(time.time() - begun, 8)  # no 6-second reload cycle, no search lag
            watcher.close()

            # Nothing new arrives: after the switch to All Mail the old 111111 is NOT used.
            context.unroute("https://mail.google.com/**")
            quiet = page_html.replace("location.hash === \"#inbox\"", "false")
            context.route("https://mail.google.com/**", lambda route: route.fulfill(content_type="text/html", body=quiet))
            watcher = gmail_otp.GmailOtpWatcher(context, {})
            self.assertTrue(watcher.start())
            self.assertEqual(watcher.wait_for_code(timeout_seconds=6, all_mail_after=2), "")
            self.assertEqual(watcher.view, "all")
            watcher.close()
            browser.close()


    def test_code_below_the_preview_is_read_from_the_conversation(self):
        try:
            from playwright.sync_api import sync_playwright
        except ImportError:
            self.skipTest("Playwright is not installed")
        if not Path("/usr/bin/google-chrome").exists():
            self.skipTest("No Chrome for the browser test")
        # Like Rechargepee: "LOGIN OTP - Login OTP As per your request ... OTP Details" (no code in the list).
        page_html = """<html><body><div role=main id=main></div><script>
          let arrived = false;
          setTimeout(() => { arrived = true; draw(); }, 2000);
          function draw() {
            const main = document.getElementById("main");
            if (location.hash.startsWith("#inbox/") || location.hash.startsWith("#all/")) {
              main.innerHTML = '<div class="a3s">Old OTP 111111</div><div class="a3s">Login OTP As per your request we have generated OTP to login your account. OTP Details : 654321 Valid 5 min</div>';
              return;
            }
            const count = arrived ? 9 : 8;
            main.innerHTML = '<table><tbody><tr class="zA"><td><span email="otp@rechargepee.co.in">Recharge Pee</span> ' + count
              + ' <span data-legacy-thread-id="19abc"></span>Recharge Pee : LOGIN OTP <span class="y2">Login OTP As per your request we have generated OTP to login your account. OTP Details</span> '
              + (arrived ? '5:57 PM' : 'Dec 20') + '</td></tr></tbody></table>';
          }
          window.addEventListener("hashchange", draw); draw();
        </script></body></html>"""
        with sync_playwright() as p:
            browser = p.chromium.launch(executable_path="/usr/bin/google-chrome", headless=True)
            context = browser.new_context()
            context.route("https://mail.google.com/**", lambda route: route.fulfill(content_type="text/html", body=page_html))
            watcher = gmail_otp.GmailOtpWatcher(context, {}, query="rechargepee")
            self.assertTrue(watcher.start())
            self.assertEqual(watcher.wait_for_code(timeout_seconds=20), "654321")
            self.assertEqual(watcher.view, "inbox")  # went back to the list afterwards
            watcher.close()
            browser.close()


if __name__ == "__main__":
    unittest.main()
