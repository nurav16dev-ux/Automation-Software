import os
import unittest

import hub_auth
from report_database import connect_db


@unittest.skipUnless(os.environ.get("PGDATABASE"), "needs a test database")
class AuditHistoryTests(unittest.TestCase):
    def setUp(self):
        hub_auth.ensure_schema()
        with connect_db() as conn:
            conn.execute("DELETE FROM app.hub_users WHERE username IN ('audit_a', 'audit_b')")
            conn.execute("DELETE FROM app.hub_activity WHERE username IN ('audit_a', 'audit_b')")
        hub_auth.create_user("audit_a", "Strongpass123!x")
        hub_auth.create_user("audit_b", "Strongpass123!x")
        with connect_db() as conn:
            ids = dict(conn.execute("SELECT username, id FROM app.hub_users "
                                    "WHERE username IN ('audit_a', 'audit_b')").fetchall())
        self.a = {"user_id": ids["audit_a"], "username": "audit_a", "role": "employee"}
        self.b = {"user_id": ids["audit_b"], "username": "audit_b", "role": "employee"}

    def test_history_survives_and_is_per_person(self):
        hub_auth.log_activity("Opened page: MROBO", session=self.a, method="PAGE", path="#mrobo", status=200)
        hub_auth.log_activity("Audit: Provider Statistics fetched", session=self.a, method="AUDIT", path="#audit",
                              status=200, details={"text": "MROBO · MROBO Statistics 15-12-2026.xlsx"})
        hub_auth.log_activity("POST /api/x", session=self.a, method="POST", path="/api/x", status=200)
        hub_auth.log_activity("Signed in", session=self.a, method="POST", path="/api/auth/login", status=200)
        hub_auth.log_activity("POST /api/providers/downloads/{provider}/{operation}", session=self.a, method="POST",
                              path="/api/providers/downloads/mrobo/stat", status=200,
                              details={"fields": {"business_date": "2026-12-15"},
                                       "params": {"provider": "mrobo", "operation": "stat"}})
        hub_auth.log_activity("Signed out", session=self.a, method="POST", path="/api/auth/logout", status=200)
        hub_auth.log_activity("Sign-in failed (password)", username="audit_a", method="POST",
                              path="/api/auth/login", status=401)
        hub_auth.log_activity("Opened page: APIs", session=self.b, method="PAGE", path="#apis", status=200)
        rows = hub_auth.my_audit_history(self.a["user_id"], username="audit_a")
        self.assertEqual([(r["event"], r["details"]) for r in rows],
                         [("Login failed", "Sign-in failed (password)"),
                          ("Logout", "Signed out"),
                          ("Login", "Signed in"),
                          ("Provider Statistics fetched", "MROBO · MROBO Statistics 15-12-2026.xlsx"),
                          ("Navigation", "Opened MROBO")])
        self.assertEqual([r["details"] for r in hub_auth.my_audit_history(self.b["user_id"])], ["Opened APIs"])


if __name__ == "__main__":
    unittest.main()
