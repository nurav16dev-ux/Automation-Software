import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import hub_auth  # noqa: E402


class HubAuthTest(unittest.TestCase):
    def test_password_hash_round_trip(self):
        stored = hub_auth.hash_password("Strongpass123")
        self.assertTrue(stored.startswith("scrypt$"))
        self.assertNotIn("Strongpass123", stored)
        self.assertTrue(hub_auth.verify_password("Strongpass123", stored))
        self.assertFalse(hub_auth.verify_password("strongpass123", stored))
        self.assertFalse(hub_auth.verify_password("x", "garbage"))

    def test_password_rules(self):
        self.assertIsNotNone(hub_auth.password_problem("short1"))
        self.assertIsNotNone(hub_auth.password_problem("onlyletterslong"))
        self.assertIsNone(hub_auth.password_problem("letters12345"))

    def test_totp_matches_rfc6238_vector(self):
        # RFC 6238 SHA1 secret "12345678901234567890", T=59s -> 94287082 (last 6 digits 287082)
        import base64
        secret = base64.b32encode(b"12345678901234567890").decode()
        self.assertEqual(hub_auth._totp(secret, 59 // 30), "287082")
        step = hub_auth.check_totp(secret, "287 082", None, now=59)
        self.assertEqual(step, 1)
        self.assertIsNone(hub_auth.check_totp(secret, "287082", 1, now=59))  # already used
        self.assertIsNone(hub_auth.check_totp(secret, "000000", None, now=59))

    def test_redact_hides_secrets(self):
        out = hub_auth.redact({"username": "a", "password": "p", "nested": {"otp_code": "1"}, "date": "x"})
        self.assertEqual(out, {"username": "a", "password": "***", "nested": {"otp_code": "***"}, "date": "x"})

    def test_multipart_details_skip_file_contents(self):
        body = (b'--B\r\nContent-Disposition: form-data; name="business_date"\r\n\r\n2026-12-10\r\n'
                b'--B\r\nContent-Disposition: form-data; name="mrobo"; filename="m.xlsx"\r\n\r\nSECRETBYTES\r\n--B--\r\n')
        details = hub_auth._form_details("multipart/form-data; boundary=B", body, False)
        self.assertEqual(details["fields"], {"business_date": "2026-12-10"})
        self.assertEqual(details["files"], [{"field": "mrobo", "file": "m.xlsx"}])
        self.assertNotIn("SECRETBYTES", str(details))

    def test_mask_email_and_mode(self):
        import os
        self.assertEqual(hub_auth.mask_email("ritesh@rupeebiz.com"), "r***@rupeebiz.com")
        old = os.environ.get("RUPEEBIZ_HUB_TWO_STEP")
        try:
            for value, mode in (("email", "email"), ("Gmail", "email"), ("on", "app"), ("", "off"), ("off", "off")):
                os.environ["RUPEEBIZ_HUB_TWO_STEP"] = value
                self.assertEqual(hub_auth.two_step_mode(), mode)
        finally:
            if old is None:
                os.environ.pop("RUPEEBIZ_HUB_TWO_STEP", None)
            else:
                os.environ["RUPEEBIZ_HUB_TWO_STEP"] = old


if __name__ == "__main__":
    unittest.main()
