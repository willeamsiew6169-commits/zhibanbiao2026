"""Offline unit tests; no database or real outbound traffic."""
import base64
import socket
import tempfile
import unittest
from pathlib import Path
from unittest.mock import MagicMock
from urllib.parse import quote

import gyt_passkey_test_entry as g


class GuardTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)
        self.cert = self.root / "synthetic.crt"
        self.cert.write_text("fixture only", encoding="utf-8")
        self.env = {
            "GYT_TEST_ONLY": "1", "RENDER": "true",
            "RENDER_GIT_BRANCH": g.TEST_BRANCH,
            "RENDER_EXTERNAL_HOSTNAME": "gyt-passkey-test-demo.onrender.com",
            "DATABASE_URL": "postgresql://postgres." + g.TEST_REF + ":" + quote("fake@password!", safe="") + "@" + g.TEST_DB_HOST + ":5432/postgres",
            "FLASK_SECRET_KEY": "f" * 48, "GYT_TEST_ACCESS_KEY": "a" * 24,
        }
    def tearDown(self):
        self.temp.cleanup()
    def config(self, env=None):
        return g.settings(self.env if env is None else env, self.root, self.cert)
    def test_default_off_and_origin(self):
        config = self.config()
        self.assertEqual(config["overrides"]["PASSKEY_ENABLED"], "false")
        self.assertEqual(config["overrides"]["PASSKEY_RP_ID"], self.env["RENDER_EXTERNAL_HOSTNAME"])
        self.assertEqual(config["overrides"]["PASSKEY_ORIGIN"], "https://" + self.env["RENDER_EXTERNAL_HOSTNAME"])
        self.assertEqual(set(config["overrides"]["PASSKEY_TEST_VOLUNTEERS"].split(",")), g.TEST_IDS)
    def test_reject_production(self):
        bad = dict(self.env, DATABASE_URL=self.env["DATABASE_URL"].replace(g.TEST_REF, g.PROD_REF))
        with self.assertRaises(g.GuardError):
            self.config(bad)
    def test_reject_uri_overrides(self):
        for url in (self.env["DATABASE_URL"] + "?host=bad.test", self.env["DATABASE_URL"].replace(":5432", ":6543"),
                    self.env["DATABASE_URL"].replace(g.TEST_DB_HOST, "bad.test")):
            with self.subTest(url=url), self.assertRaises(g.GuardError):
                self.config(dict(self.env, DATABASE_URL=url))
    def test_reject_branch_service(self):
        for vars in ({"RENDER_GIT_BRANCH":"sg-test"}, {"RENDER_EXTERNAL_HOSTNAME":"gyt-checkin-sg.onrender.com"},
                     {"GYT_TEST_ONLY":"0"}, {"RENDER":"false"}):
            with self.subTest(vars=vars), self.assertRaises(g.GuardError):
                self.config(dict(self.env, **vars))
    def test_reject_dotenv(self):
        (self.root / ".env").write_text("fixture")
        with self.assertRaises(g.GuardError):
            self.config()
    def test_reject_external_secrets(self):
        for name in g.EXTERNAL_KEYS:
            with self.subTest(name=name), self.assertRaises(g.GuardError):
                self.config(dict(self.env, **{name:"unsafe"}))
    def test_reject_pg_overrides(self):
        with self.assertRaises(g.GuardError):
            self.config(dict(self.env, PGHOSTADDR="192.0.2.1"))
    def test_reject_wrong_origin_or_allowlist(self):
        for vars in ({"PASSKEY_ORIGIN":"https://bad.test"}, {"PASSKEY_RP_ID":"bad.test"}, {"PASSKEY_TEST_VOLUNTEERS":""}):
            with self.subTest(vars=vars), self.assertRaises(g.GuardError):
                self.config(dict(self.env, **vars))
    def test_reject_weak_secrets(self):
        for vars in ({"FLASK_SECRET_KEY":"change-this-simple-secret"}, {"GYT_TEST_ACCESS_KEY":"1234"},
                     {"GYT_TEST_ACCESS_KEY":"f"*48}):
            with self.subTest(vars=vars), self.assertRaises(g.GuardError):
                self.config(dict(self.env, **vars))
    def fixture_connection(self, rows):
        conn = MagicMock()
        cursor = conn.cursor.return_value.__enter__.return_value
        cursor.fetchone.side_effect = [("postgres","postgres"), (5,)]
        cursor.fetchall.return_value = rows
        connect = MagicMock(return_value=conn)
        return conn, connect
    def test_fixture_read_only_tls(self):
        rows = [(x,g.TEST_REMARK) for x in g.TEST_IDS]
        conn, connect = self.fixture_connection(rows)
        g.assert_fixture(self.config(), connect=connect)
        self.assertEqual(connect.call_args.kwargs["sslmode"],"verify-full")
        conn.set_session.assert_called_once_with(readonly=True, autocommit=False)
        conn.rollback.assert_called_once()
        conn.close.assert_called_once()
    def test_wrong_database_fixture(self):
        conn, connect = self.fixture_connection([("CHE-701","real-or-unknown")])
        with self.assertRaises(g.GuardError): g.assert_fixture(self.config(), connect=connect)
        conn.close.assert_called_once()
    def test_worker_outbound_block(self):
        with self.assertRaises(PermissionError):
            g.block_external_worker_actions("socket.connect", (type("Sock", (), {"family": socket.AF_INET})(), ("192.0.2.1",443)))
        with self.assertRaises(PermissionError):
            g.block_external_worker_actions("subprocess.Popen", ())
    def request(self, path, method="GET", auth=None):
        called = []
        def upstream(env, start):
            called.append(env)
            start("200 OK", [("Cache-Control","public"), ("Content-Type","text/plain")])
            return [b"upstream"]
        headers = []
        def start(status, h, exc_info=None):
            headers.append((status, dict(h)))
        gate = g.TestGate(upstream, self.env["GYT_TEST_ACCESS_KEY"])
        env = {"REQUEST_METHOD":method, "PATH_INFO":path}
        if auth is not None: env["HTTP_AUTHORIZATION"] = auth
        data = b"".join(gate(env,start))
        return headers[0], data, called
    def auth(self):
        return "Basic " + base64.b64encode(("gyt-test:" + self.env["GYT_TEST_ACCESS_KEY"]).encode()).decode()
    def test_health_only_public(self):
        info, body, called = self.request("/healthz")
        self.assertEqual(info[0],"200 OK"); self.assertFalse(called)
        info, body, called = self.request("/")
        self.assertEqual(info[0],"401 Unauthorized"); self.assertFalse(called)
    def test_wrong_gate_password(self):
        info, _, called = self.request("/", auth="Basic Z3l0LXRlc3Q6d3Jvbmc=")
        self.assertEqual(info[0],"401 Unauthorized"); self.assertFalse(called)
    def test_allowed_routes(self):
        for path, method in (("/", "GET"),("/change_pin","POST"),("/signin","POST"),("/signout","POST"),
                             ("/passkey/settings","GET"),("/passkey/auth/finish","POST"),
                             ("/api/volunteer/CHE-701","POST"),("/static/js/passkey.js","GET")):
            with self.subTest(path=path):
                (status,headers),_,called = self.request(path, method, self.auth())
                self.assertEqual(status,"200 OK")
                self.assertEqual(headers["Cache-Control"],"no-store, private")
                self.assertNotIn("HTTP_AUTHORIZATION",called[0])
    def test_management_and_agents_blocked(self):
        for path,method in (("/admin_report","GET"),("/edit/save","POST"),("/schedule/","GET"),
                            ("/schedule/api/whatsapp-agent/claim","POST"),
                            ("/public_reports","GET"),("/static/private.xlsx","GET"),
                            ("/passkey/unknown","POST"),("/signin","GET")):
            with self.subTest(path=path):
                (status,_),_,called = self.request(path,method,self.auth())
                self.assertEqual(status,"404 Not Found"); self.assertFalse(called)


if __name__ == "__main__":
    unittest.main(verbosity=2)
