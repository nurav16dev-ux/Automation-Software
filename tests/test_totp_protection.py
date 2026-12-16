"""2-step (authenticator app) keys: encrypted in the database, removed when 2-step is email / off."""
import os
import sys
import tempfile
import time
import unittest
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import hub_auth  # noqa: E402

try:
    from report_database import connect_db
    with connect_db() as _conn:
        _conn.execute("SELECT 1")
    DB = True
except Exception:
    DB = False


@unittest.skipUnless(DB, "PostgreSQL test database not available")
class TotpProtectionTest(unittest.TestCase):
    def setUp(self):
        self.folder = tempfile.TemporaryDirectory()
        self.patches = [mock.patch.object(hub_auth, "TOTP_KEY_FILE", Path(self.folder.name) / "hub_totp.key"),
                        mock.patch.object(hub_auth, "_fernet", None),
                        mock.patch.dict(os.environ, {"RUPEEBIZ_HUB_TWO_STEP": "app"}),
                        mock.patch.object(hub_auth, "_schema_ready", False)]
        for patch in self.patches:
            patch.start()
        os.environ.pop("RUPEEBIZ_HUB_TOTP_KEY", None)
        hub_auth.ensure_schema()
        self.name = f"totp_test_{time.time_ns()}"
        hub_auth.create_user(self.name, "Strongpass123", "employee", None)
        self.user = hub_auth.get_user(self.name)

    def tearDown(self):
        with connect_db() as conn:
            conn.execute("DELETE FROM app.hub_users WHERE username = %s", (self.name,))
        for patch in reversed(self.patches):
            patch.stop()
        self.folder.cleanup()

    def stored(self):
        with connect_db() as conn:
            return conn.execute("SELECT totp_secret, totp_enabled FROM app.hub_users WHERE id = %s",
                                (self.user["id"],)).fetchone()

    def test_new_key_is_stored_encrypted_and_codes_still_work(self):
        secret = hub_auth.start_two_step_setup(self.user["id"])
        stored, _ = self.stored()
        self.assertTrue(stored.startswith("enc1:"))
        self.assertNotIn(secret, stored)
        code = hub_auth._totp(secret, int(time.time() // 30))
        hub_auth.check_code(self.user["id"], code)
        self.assertTrue(self.stored()[1])  # 2-step now on

    def test_plain_key_from_before_is_encrypted_at_hub_start(self):
        plain = hub_auth.new_totp_secret()
        with connect_db() as conn:
            conn.execute("UPDATE app.hub_users SET totp_secret = %s, totp_enabled = true WHERE id = %s",
                         (plain, self.user["id"]))
        hub_auth._schema_ready = False
        hub_auth.ensure_schema()
        stored, enabled = self.stored()
        self.assertTrue(stored.startswith("enc1:") and enabled)
        self.assertEqual(hub_auth.open_totp_secret(stored), plain)

    def test_email_or_off_mode_removes_the_keys(self):
        hub_auth.start_two_step_setup(self.user["id"])
        for mode in ("email", "off"):
            with connect_db() as conn:
                conn.execute("UPDATE app.hub_users SET totp_secret = 'x', totp_enabled = true WHERE id = %s",
                             (self.user["id"],))
            with mock.patch.dict(os.environ, {"RUPEEBIZ_HUB_TWO_STEP": mode}):
                hub_auth._schema_ready = False
                hub_auth.ensure_schema()
            self.assertEqual(self.stored(), (None, False), mode)

    def test_wrong_encryption_key_refuses_sign_in(self):
        hub_auth.start_two_step_setup(self.user["id"])
        hub_auth._fernet = None
        hub_auth.TOTP_KEY_FILE.write_bytes(b"")  # a different key is made
        hub_auth.TOTP_KEY_FILE.unlink()
        with self.assertRaises(hub_auth.AuthError):
            hub_auth.check_code(self.user["id"], "123456")


if __name__ == "__main__":
    unittest.main()
