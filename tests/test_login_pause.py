import asyncio
import json
import unittest
from unittest import mock

import hub_auth


def _call(path, client_ip, paused):
    """Run one request through HubSecurityMiddleware and return (status, body, session seen by the app)."""
    seen = {}

    async def app(scope, receive, send):
        seen["session"] = scope.get("state", {}).get("hub_session")
        await send({"type": "http.response.start", "status": 200, "headers": []})
        await send({"type": "http.response.body", "body": b"{}"})

    sent = []

    async def send(message):
        sent.append(message)

    async def receive():
        return {"type": "http.request", "body": b""}

    scope = {"type": "http", "path": path, "method": "GET", "headers": [], "query_string": b"",
             "client": (client_ip, 5000)}
    with mock.patch.object(hub_auth, "LOGIN_PAUSED", paused), \
            mock.patch.object(hub_auth, "log_activity"), \
            mock.patch.object(hub_auth, "get_session", return_value=None):
        asyncio.run(hub_auth.HubSecurityMiddleware(app)(scope, receive, send))
    body = b"".join(m.get("body", b"") for m in sent if m["type"] == "http.response.body")
    return sent[0]["status"], json.loads(body or b"{}"), seen.get("session")


class LoginPauseTests(unittest.TestCase):
    def test_switch_is_off_by_default(self):
        self.assertFalse(hub_auth.LOGIN_PAUSED)

    def test_normal_mode_still_asks_to_sign_in(self):
        status, body, _ = _call("/api/reports", "127.0.0.1", paused=False)
        self.assertEqual(status, 401)
        self.assertTrue(body.get("login"))

    def test_paused_lets_this_pc_in_as_admin(self):
        status, _, session = _call("/api/reports", "127.0.0.1", paused=True)
        self.assertEqual(status, 200)
        self.assertEqual(session["role"], "admin")
        self.assertEqual(session["stage"], "full")

    def test_paused_blocks_other_computers(self):
        for path in ("/api/reports", "/", "/index.html"):
            status, _, _ = _call(path, "192.168.1.25", paused=True)
            self.assertEqual(status, 403, path)


if __name__ == "__main__":
    unittest.main()
