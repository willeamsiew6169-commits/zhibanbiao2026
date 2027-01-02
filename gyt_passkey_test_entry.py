"""Render-only, private GYT Passkey test WSGI entry point.

This module is NOT part of the production app entry point. No project .env is
loaded before the guard. Use gunicorn 'gyt_passkey_test_entry:create_application()'.
"""
from __future__ import annotations

import base64
import binascii
import hmac
import os
from pathlib import Path
import re
import socket
import sys
from urllib.parse import urlsplit, unquote, quote

TEST_REF = "ovevhphexlkwoebuxzxy"
TEST_DB_HOST = "aws-1-ap-southeast-1.pooler.supabase.com"
PROD_REF = "jgiaqtjwhepxewholuad"
TEST_BRANCH = "passkey-v1-test"
TEST_IDS = frozenset(("CHE-701", "CHE-702", "CHE-703"))
TEST_REMARK = "PASSKEY_TEST_ONLY"
CERT_PATH = Path(__file__).resolve().with_name("gyt_passkey_test_ca.crt")
EXTERNAL_KEYS = ("WHATSAPP_AGENT_TOKEN", "SUPABASE_URL", "SUPABASE_SERVICE_ROLE_KEY",
                 "SUPABASE_KEY", "SUPABASE_ANON_KEY", "SUPABASE_SERVICE_KEY",
                 "WA_2200_ALLOW_DB_WRITE")

class GuardError(RuntimeError):
    """Safe error messages never include supplied connection data or secrets."""

def database_target(uri):
    try:
        if not uri or any(ord(c) < 32 for c in uri):
            raise ValueError
        u = urlsplit(uri)
        user = unquote(u.username or "")
        password = unquote(u.password or "")
        host = u.hostname
        port = u.port
        if PROD_REF in (host or "") or PROD_REF in user:
            raise GuardError("Production database target rejected.")
        if (u.scheme != "postgresql" or host != TEST_DB_HOST or port != 5432
            or user != "postgres." + TEST_REF or u.path != "/postgres"
            or not password or password == "[YOUR-PASSWORD]" or u.query or u.fragment
            or any(ord(c) < 32 for c in password)
            or uri != f"postgresql://postgres.{TEST_REF}:{quote(password, safe='')}@{TEST_DB_HOST}:5432/postgres"):
            raise ValueError
    except GuardError:
        raise
    except (ValueError, TypeError):
        raise GuardError("DATABASE_URL must be the exact independent test Session pooler URI; no extra query parameters.") from None
    return password

def settings(env, root, cert_path=CERT_PATH):
    if (env.get("GYT_TEST_ONLY") != "1" or env.get("RENDER") != "true"
        or env.get("RENDER_GIT_BRANCH") != TEST_BRANCH):
        raise GuardError("Test-only Render branch and explicit GYT_TEST_ONLY=1 are required.")
    host = env.get("RENDER_EXTERNAL_HOSTNAME", "")
    if not re.fullmatch(r"gyt-passkey-test(?:-[a-z0-9-]+)?\.onrender\.com", host):
        raise GuardError("Unexpected Render hostname; production or other sites rejected.")
    # load_dotenv() in existing modules must never load a copied project file.
    candidates = [root / ".env", root / "schedule" / ".env"]
    candidates.extend(p / ".env" for p in root.parents)
    if any(p.exists() for p in candidates):
        raise GuardError("A dotenv file is present in the test project or its ancestors; refusing startup.")
    for name in EXTERNAL_KEYS:
        value = env.get(name, "").strip()
        if value and not (name == "WA_2200_ALLOW_DB_WRITE" and value == "0"):
            raise GuardError("External service or scheduled write configuration is not allowed on the test site: " + name)
    if any(k.upper().startswith("PG") for k in env):
        raise GuardError("Unexpected inherited PostgreSQL environment setting; refusing connection overrides.")
    uri = env.get("DATABASE_URL", "")
    db_password = database_target(uri)
    secret = env.get("FLASK_SECRET_KEY", "")
    access = env.get("GYT_TEST_ACCESS_KEY", "")
    if len(secret.encode()) < 32 or secret == "change-this-simple-secret":
        raise GuardError("An independent FLASK_SECRET_KEY of at least 32 bytes is required.")
    if not re.fullmatch(r"[!-~]{16,128}", access) or access in (secret, db_password):
        raise GuardError("An independent, printable ASCII GYT_TEST_ACCESS_KEY (16-128 chars) is required.")
    if secret == db_password:
        raise GuardError("The Flask secret and database password must be different.")
    if not cert_path.is_file():
        raise GuardError("Test database CA missing: install the public gyt_passkey_test_ca.crt file.")
    flag = env.get("PASSKEY_ENABLED", "false")
    if flag not in ("false", "true"):
        raise GuardError("PASSKEY_ENABLED must be true or false.")
    origin = "https://" + host
    if env.get("PASSKEY_RP_ID", host) != host or env.get("PASSKEY_ORIGIN", origin) != origin:
        raise GuardError("Passkey RP ID / Origin does not match the independent Render hostname.")
    supplied = env.get("PASSKEY_TEST_VOLUNTEERS", ",".join(sorted(TEST_IDS)))
    if set(supplied.split(",")) != TEST_IDS:
        raise GuardError("Test volunteer allowlist must contain exactly the three synthetic IDs.")
    return {
        "uri": uri, "access": access, "cert": cert_path,
        "overrides": {
            "PYTHON_DOTENV_DISABLED": "1",
            "WA_2200_ALLOW_DB_WRITE": "0",
            "PASSKEY_ENABLED": flag,
            "PASSKEY_RP_ID": host,
            "PASSKEY_ORIGIN": origin,
            "PASSKEY_TEST_VOLUNTEERS": ",".join(sorted(TEST_IDS)),
            "PGSSLROOTCERT": str(cert_path),
            "PGSSLMODE": "verify-full",
        },
    }

def assert_fixture(config, connect=None):
    """Perform a read-only, verified-TLS check before importing the application."""
    if connect is None:
        import psycopg2
        connect = psycopg2.connect
    conn = None
    try:
        conn = connect(config["uri"], sslmode="verify-full",
                       sslrootcert=str(config["cert"]), connect_timeout=12)
        conn.set_session(readonly=True, autocommit=False)
        with conn.cursor() as cur:
            cur.execute("SELECT current_database(), current_user")
            if tuple(cur.fetchone()) != ("postgres", "postgres"):
                raise GuardError("Database name or role mismatch.")
            cur.execute("SELECT id, remark FROM public.volunteers ORDER BY id")
            rows = cur.fetchall()
            if len(rows) != 3 or {str(r[0]) for r in rows} != TEST_IDS or any(r[1] != TEST_REMARK for r in rows):
                raise GuardError("Synthetic test fixture marker missing or unexpected volunteers exist.")
            cur.execute("SELECT count(*) FROM pg_catalog.pg_tables WHERE schemaname='public' AND tablename IN "
                        "('gyt_passkey_users','gyt_passkey_credentials','gyt_passkey_challenges','gyt_passkey_grants','gyt_passkey_limits')")
            if cur.fetchone()[0] != 5:
                raise GuardError("Passkey test database schema is incomplete.")
        conn.rollback()
    except GuardError:
        raise
    except Exception:
        raise GuardError("Test database TLS / read-only preflight failed; no app import or write attempted.") from None
    finally:
        if conn is not None:
            try:
                conn.close()
            except Exception:
                pass

# A second line of defence for this test worker only. PostgreSQL libpq uses
# its native transport; the checked test DATABASE_URL is supplied to db.py.
# Python audit hooks are NOT a general sandbox or interception of native code.
def block_external_worker_actions(event, args):
    if event == "socket.connect" and args and getattr(args[0], "family", None) in (socket.AF_INET, socket.AF_INET6):
        raise PermissionError("Python outbound connections disabled in isolated Passkey test worker.")
    if event in ("subprocess.Popen", "os.system", "os.posix_spawn"):
        raise PermissionError("External process launch disabled in isolated Passkey test worker.")

READ_PATHS = frozenset({
    "/", "/set_lang/zh", "/set_lang/en", "/change_pin",
    "/api/today-attendance-stats", "/api/today-attendance-list",
    "/passkey/settings", "/passkey/bootstrap",
    "/static/css/volunteer-actions.css", "/static/css/toolbox.css",
    "/static/js/volunteer-actions.js", "/static/js/passkey.js",
})
WRITE_PATHS = frozenset({
    "/signin", "/signout", "/quick-list-signout", "/change_pin",
    "/passkey/register/options", "/passkey/register/finish",
    "/passkey/auth/options", "/passkey/auth/finish", "/passkey/lookup",
    "/passkey/signin", "/passkey/credentials", "/passkey/revoke",
})
LOOKUP = re.compile(r"/api/volunteer/[A-Za-z0-9-]{1,40}\Z")

def allowed(path, method):
    return ((method in ("GET", "HEAD") and path in READ_PATHS)
            or (method == "POST" and (path in WRITE_PATHS or LOOKUP.fullmatch(path) is not None)))

def access_ok(header, key):
    if len(header) > 1024 or not header.startswith("Basic "):
        return False
    try:
        decoded = base64.b64decode(header[6:], validate=True)
    except (ValueError, binascii.Error):
        return False
    return hmac.compare_digest(decoded, b"gyt-test:" + key.encode("ascii"))

class TestGate:
    """Private, test-only paths; blocks management/WhatsApp/report routes before Flask."""
    def __init__(self, application, access_key):
        self.application = application
        self.key = access_key

    @staticmethod
    def respond(start_response, status, body, extra=()):
        start_response(status, [("Content-Type", "text/plain; charset=utf-8"),
                               ("Cache-Control", "no-store"),
                               ("X-Robots-Tag", "noindex, nofollow"),
                               ("Content-Length", str(len(body))), *extra])
        return [body]

    def __call__(self, environ, start_response):
        path = environ.get("PATH_INFO", "")
        method = environ.get("REQUEST_METHOD", "")
        if path == "/healthz" and method in ("GET", "HEAD"):
            return self.respond(start_response, "200 OK", b"ok" if method == "GET" else b"")
        if not allowed(path, method):
            return self.respond(start_response, "404 Not Found", b"Test route not enabled")
        if not access_ok(environ.get("HTTP_AUTHORIZATION", ""), self.key):
            return self.respond(start_response, "401 Unauthorized", b"Private GYT Passkey test",
                                (("WWW-Authenticate", 'Basic realm="GYT Passkey Test", charset="UTF-8"'),))
        # A test gate password is not a Flask administrator credential.
        clean = dict(environ)
        clean.pop("HTTP_AUTHORIZATION", None)
        def private_response(status, headers, exc_info=None):
            headers = [(k, v) for k, v in headers if k.lower() not in ("cache-control", "x-robots-tag")]
            headers.extend([("Cache-Control", "no-store, private"),
                            ("X-Robots-Tag", "noindex, nofollow")])
            return start_response(status, headers, exc_info)
        return self.application(clean, private_response)

def create_application():
    config = settings(os.environ, Path(__file__).resolve().parent)
    assert_fixture(config)
    os.environ.update(config["overrides"])
    sys.addaudithook(block_external_worker_actions)
    # Only import the existing full application after the test DB check.
    from app import app
    app.config.update(SESSION_COOKIE_SECURE=True, SESSION_COOKIE_HTTPONLY=True,
                      SESSION_COOKIE_SAMESITE="Lax")
    print("GYT isolated test gate ready; fixture validated; no production deployment.", flush=True)
    return TestGate(app, config["access"])
