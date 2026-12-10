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


if __name__ == "__main__":
    unittest.main()
