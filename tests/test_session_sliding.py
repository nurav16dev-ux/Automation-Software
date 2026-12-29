import os
import unittest

import hub_auth
from report_database import connect_db


@unittest.skipUnless(os.environ.get("PGDATABASE"), "needs a test database")
class SlidingSessionTests(unittest.TestCase):
    def setUp(self):
        hub_auth.ensure_schema()
        with connect_db() as conn:
            conn.execute("DELETE FROM app.hub_users WHERE username = 'slide_a'")
        hub_auth.create_user("slide_a", "Strongpass123!x")
        with connect_db() as conn:
            self.user_id = conn.execute("SELECT id FROM app.hub_users WHERE username = 'slide_a'").fetchone()[0]

    def _ends_in_hours(self, token):
        with connect_db() as conn:
            return conn.execute("SELECT extract(epoch FROM expires_at - now()) / 3600 FROM app.hub_sessions "
                                "WHERE token_hash = %s", (hub_auth._token_hash(token),)).fetchone()[0]

    def test_using_the_hub_keeps_you_signed_in(self):
        token = hub_auth.create_session(self.user_id, "full", "127.0.0.1", "test")
        with connect_db() as conn:  # about to end, last used 5 minutes ago
            conn.execute("UPDATE app.hub_sessions SET expires_at = now() + interval '2 minutes', "
                         "last_seen_at = now() - interval '5 minutes' WHERE token_hash = %s",
                         (hub_auth._token_hash(token),))
        self.assertIsNotNone(hub_auth.get_session(token))
        self.assertGreater(float(self._ends_in_hours(token)), hub_auth.SESSION_HOURS - 0.1)

    def test_an_idle_sign_in_still_ends(self):
        token = hub_auth.create_session(self.user_id, "full", "127.0.0.1", "test")
        with connect_db() as conn:
            conn.execute("UPDATE app.hub_sessions SET expires_at = now() - interval '1 minute' "
                         "WHERE token_hash = %s", (hub_auth._token_hash(token),))
        self.assertIsNone(hub_auth.get_session(token))

    def test_the_reason_an_ended_sign_in_gives(self):
        self.assertIn("no sign-in cookie", hub_auth.session_problem(None))
        self.assertIn("does not know", hub_auth.session_problem("not-a-real-token"))
        idle = hub_auth.create_session(self.user_id, "full", "127.0.0.1", "test")
        with connect_db() as conn:
            conn.execute("UPDATE app.hub_sessions SET expires_at = now() - interval '1 minute' "
                         "WHERE token_hash = %s", (hub_auth._token_hash(idle),))
        self.assertIn("Not used for 12 hours", hub_auth.session_problem(idle))
        out = hub_auth.create_session(self.user_id, "full", "127.0.0.1", "test")
        hub_auth.revoke_session(out, "Signed out")
        self.assertEqual(hub_auth.session_problem(out), "Ended: Signed out.")
        half = hub_auth.create_session(self.user_id, "password", "127.0.0.1", "test")
        self.assertIn("2-step code not finished", hub_auth.session_problem(half))
        live = hub_auth.create_session(self.user_id, "full", "127.0.0.1", "test")
        self.assertEqual(hub_auth.session_problem(live), "")


if __name__ == "__main__":
    unittest.main()
