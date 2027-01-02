"""Passkey-only HTTP boundary. No PIN bypass flag, no admin session, no biometrics."""
import base64
import hashlib
import hmac
import json
import os
import re
import secrets
import time
from functools import wraps
from urllib.parse import urlsplit
from flask import Blueprint, abort, jsonify, request, render_template_string, current_app

COOKIE = "__Host-gyt-passkey"
CHALLENGE_SECONDS = 120
GRANT_SECONDS = 120
TOKEN_RE = re.compile(r"^[A-Za-z0-9_-]{43}$")
MAX_BODY = 32768

class Denied(Exception):
    def __init__(self, status=401):
        self.status = status

def digest(value):
    return hashlib.sha256(value.encode("ascii")).digest()

def token():
    return secrets.token_urlsafe(32)

def valid_token(value):
    return isinstance(value, str) and bool(TOKEN_RE.fullmatch(value))

def b64(value):
    return base64.urlsafe_b64encode(bytes(value)).rstrip(b"=").decode("ascii")

def unb64(value):
    if not isinstance(value, str) or not re.fullmatch(r"[A-Za-z0-9_-]+", value):
        raise Denied()
    try:
        decoded = base64.urlsafe_b64decode(value + "=" * (-len(value) % 4))
    except (ValueError, TypeError):
        raise Denied() from None
    if b64(decoded) != value:
        raise Denied()
    return decoded

def config(app):
    if os.getenv("PASSKEY_ENABLED", "").lower() != "true":
        return None
    secret = os.getenv("FLASK_SECRET_KEY", "")
    rp = os.getenv("PASSKEY_RP_ID", "")
    origin = os.getenv("PASSKEY_ORIGIN", "")
    try:
        parsed = urlsplit(origin)
        if (len(secret.encode()) < 32 or secret == "change-this-simple-secret"
                or app.secret_key != secret or parsed.scheme != "https"
                or parsed.hostname != rp or not re.fullmatch(r"[a-z0-9.-]+", rp)
                or "." not in rp or parsed.netloc != rp or parsed.path
                or parsed.query or parsed.fragment or origin != "https://" + rp):
            return None
        import webauthn
    except (ImportError, ValueError):
        return None
    allowed = {x.strip() for x in os.getenv("PASSKEY_TEST_VOLUNTEERS", "").split(",") if x.strip()}
    return {"rp": rp, "origin": origin, "allowed": allowed, "secret": secret}

def enabled():
    return config(current_app) is not None

def active(v, cfg):
    # Deliberately stricter than legacy PIN: blank/unknown status is not enrollment.
    return bool(v and v.get("状态") == "在册" and
                (not cfg["allowed"] or str(v["编号"]) in cfg["allowed"]))

def browser_hash():
    value = request.cookies.get(COOKIE)
    if not valid_token(value):
        raise Denied(403)
    return digest(value)

def body(cfg):
    if request.headers.get("Origin") != cfg["origin"] or not request.is_json:
        raise Denied(403)
    # Flask 3 supports per-request max_content_length; bounded read also handles chunking.
    if request.content_length is None or not 0 < request.content_length <= MAX_BODY:
        raise Denied(413)
    data = request.get_json(silent=True)
    if not isinstance(data, dict):
        raise Denied(400)
    return data

def client_data(credential):
    if not isinstance(credential, dict) or not isinstance(credential.get("response"), dict):
        raise Denied(400)
    try:
        data = json.loads(unb64(credential["response"]["clientDataJSON"]))
        if not isinstance(data, dict) or data.get("crossOrigin", False) is not False or "topOrigin" in data:
            raise Denied()
    except (KeyError, ValueError, UnicodeError):
        raise Denied() from None
    return credential

class Store:
    """All persistence uses existing pool. DELETE RETURNING consumes challenges/grants atomically."""
    def __init__(self, query, conn):
        self.query, self.conn = query, conn

    def exact(self, vid):
        return self.query('''SELECT id AS "编号", name AS "姓名", status AS "状态",
            phone AS "电话号码", pin AS "PIN", branch AS "分会"
            FROM volunteers WHERE id=%s''', (vid,), fetchone=True)

    def resolve(self, raw):
        # Exact first; aliases only when unique; never silently choose another account.
        v = self.exact(raw)
        if v:
            return v
        ids = [raw]
        if "-" in raw:
            branch, n = raw.split("-", 1)
            ids += [n] + (["0"+n] if branch == "STW" and n.isdigit() else [])
        else:
            ids += ["CHE-"+raw]
            if raw.startswith("0") and raw[1:].isdigit():
                ids += ["STW-"+raw[1:]]
        rows = self.query('''SELECT id AS "编号", name AS "姓名", status AS "状态",
            phone AS "电话号码", pin AS "PIN", branch AS "分会"
            FROM volunteers WHERE id=ANY(%s) LIMIT 2''', (ids,), fetchall=True) or []
        if not rows:
            rows = self.query('''SELECT id AS "编号", name AS "姓名", status AS "状态",
                phone AS "电话号码", pin AS "PIN", branch AS "分会"
                FROM volunteers WHERE member_id=ANY(%s) LIMIT 2''',
                ([x for x in ids if x.startswith(("CHE-", "STW-"))],), fetchall=True) or []
        return rows[0] if len(rows) == 1 else None

    def limit(self, cfg, kind, key, maximum, seconds):
        # fixed window shared by all Gunicorn workers, no sensitive identifiers in rate table
        window = int(time.time()) // seconds
        hashed = hmac.digest(cfg["secret"].encode(), f"{kind}:{key}:{window}".encode(), "sha256")
        row = self.query("""INSERT INTO public.gyt_passkey_limits(bucket_key,hits,expires_at)
            VALUES (%s,1,to_timestamp(%s)) ON CONFLICT(bucket_key) DO UPDATE
            SET hits=gyt_passkey_limits.hits+1 RETURNING hits""",
            (hashed, (window+2)*seconds), fetchone=True)
        if row["hits"] > maximum:
            raise Denied(429)

    def prune(self):
        # Maintenance invoked only after rate checks, no existing-table changes.
        with self.conn() as conn, conn.cursor() as cur:
            for table in ("challenges", "grants", "limits"):
                cur.execute(f"DELETE FROM public.gyt_passkey_{table} WHERE expires_at <= now()")

    def handle(self, vid):
        return bytes(self.query("""INSERT INTO public.gyt_passkey_users(volunteer_id,user_handle)
            VALUES (%s,%s) ON CONFLICT(volunteer_id) DO UPDATE SET volunteer_id=EXCLUDED.volunteer_id
            RETURNING user_handle""", (vid, secrets.token_bytes(32)), fetchone=True)["user_handle"])

    def credentials(self, vid):
        return self.query("""SELECT credential_id,credential_ref,created_at,last_used_at
            FROM public.gyt_passkey_credentials WHERE volunteer_id=%s AND revoked_at IS NULL
            ORDER BY created_at DESC""", (vid,), fetchall=True) or []

    def challenge(self, browser, purpose, vid=None):
        t, challenge = token(), secrets.token_bytes(32)
        self.query("""INSERT INTO public.gyt_passkey_challenges
            (token_hash,browser_hash,purpose,volunteer_id,challenge,expires_at)
            VALUES (%s,%s,%s,%s,%s,now()+%s*interval '1 second')""",
            (digest(t), browser, purpose, vid, challenge, CHALLENGE_SECONDS))
        return t, challenge

    def consume_challenge(self, t, browser, purpose):
        if not valid_token(t):
            raise Denied()
        row = self.query("""DELETE FROM public.gyt_passkey_challenges
            WHERE token_hash=%s AND browser_hash=%s AND purpose=%s AND expires_at>now()
            RETURNING volunteer_id,challenge""", (digest(t), browser, purpose), fetchone=True)
        if not row:
            raise Denied()
        return row

    def register(self, vid, verified):
        # Per-account row lock enforces credential limit even across concurrent registrations.
        with self.conn() as conn, conn.cursor() as cur:
            cur.execute("SELECT 1 FROM public.gyt_passkey_users WHERE volunteer_id=%s FOR UPDATE", (vid,))
            cur.execute("""SELECT count(*) AS n FROM public.gyt_passkey_credentials
                WHERE volunteer_id=%s AND revoked_at IS NULL""", (vid,))
            if cur.fetchone()["n"] >= 10:
                raise Denied(409)
            cur.execute("""INSERT INTO public.gyt_passkey_credentials
                (credential_id,credential_ref,volunteer_id,public_key,sign_count,device_type,backed_up)
                VALUES (%s,%s,%s,%s,%s,%s,%s) ON CONFLICT(credential_id) DO NOTHING""",
                (verified.credential_id, token(), vid, verified.credential_public_key,
                 verified.sign_count, verified.credential_device_type.value, verified.credential_backed_up))
            if cur.rowcount != 1:
                raise Denied(409)

    def authenticate(self, cfg, browser, credential, challenge, verify):
        cid = unb64(credential.get("id"))
        uh = unb64(credential["response"].get("userHandle"))
        with self.conn() as conn, conn.cursor() as cur:
            cur.execute("""SELECT c.*,u.user_handle FROM public.gyt_passkey_credentials c
                JOIN public.gyt_passkey_users u USING(volunteer_id)
                WHERE credential_id=%s AND revoked_at IS NULL FOR UPDATE OF c""", (cid,))
            row = cur.fetchone()
            if not row or not hmac.compare_digest(uh, bytes(row["user_handle"])):
                raise Denied()
            # Synced/backup-eligible keys may have zero/non-monotonic counters.
            # Keep observed maximum, only enforce monotonic count on single-device keys.
            result = verify(credential, challenge, row, cfg)
            vid = row["volunteer_id"]
            # Same connection: recheck exact volunteer state before minting a grant.
            cur.execute('SELECT id AS "编号", status AS "状态" FROM volunteers WHERE id=%s', (vid,))
            if not active(cur.fetchone(), cfg):
                raise Denied()
            cur.execute("""UPDATE public.gyt_passkey_credentials
                SET sign_count=GREATEST(sign_count,%s),backed_up=%s,last_used_at=now()
                WHERE credential_id=%s""", (result.new_sign_count, result.credential_backed_up, cid))
            grant = token()
            cur.execute("""INSERT INTO public.gyt_passkey_grants
                (token_hash,browser_hash,credential_id,purpose,expires_at)
                VALUES (%s,%s,%s,'signin',now()+%s*interval '1 second')""",
                (digest(grant), browser, cid, GRANT_SECONDS))
        return grant

    def grant(self, t, browser, consume):
        if not valid_token(t):
            raise Denied()
        with self.conn() as conn, conn.cursor() as cur:
            if consume:
                cur.execute("""DELETE FROM public.gyt_passkey_grants
                    WHERE token_hash=%s AND browser_hash=%s AND purpose='signin' AND expires_at>now()
                    RETURNING credential_id""", (digest(t), browser))
            else:
                cur.execute("""SELECT credential_id FROM public.gyt_passkey_grants
                    WHERE token_hash=%s AND browser_hash=%s AND purpose='signin' AND expires_at>now()""",
                    (digest(t), browser))
            grant = cur.fetchone()
            if not grant:
                raise Denied()
            cur.execute("""SELECT volunteer_id FROM public.gyt_passkey_credentials
                WHERE credential_id=%s AND revoked_at IS NULL""", (grant["credential_id"],))
            row = cur.fetchone()
            if not row:
                raise Denied()
        return self.exact(row["volunteer_id"])

    def revoke(self, vid, ref):
        row = self.query("""UPDATE public.gyt_passkey_credentials
            SET revoked_at=now() WHERE volunteer_id=%s AND credential_ref=%s
              AND revoked_at IS NULL RETURNING credential_ref""", (vid, ref), fetchone=True)
        if not row:
            raise Denied(404)

def verify_registration(cfg, credential, challenge):
    from webauthn import verify_registration_response
    return verify_registration_response(
        credential=client_data(credential), expected_challenge=bytes(challenge),
        expected_origin=cfg["origin"], expected_rp_id=cfg["rp"],
        require_user_verification=True, require_user_presence=True)

def verify_assertion(credential, challenge, row, cfg):
    from webauthn import verify_authentication_response
    result = verify_authentication_response(
        credential=client_data(credential), expected_challenge=bytes(challenge),
        expected_origin=cfg["origin"], expected_rp_id=cfg["rp"],
        credential_public_key=bytes(row["public_key"]),
        credential_current_sign_count=0 if row["device_type"] == "multi_device" else row["sign_count"],
        require_user_verification=True)
    if (result.credential_device_type.value != row["device_type"] or
            result.credential_id != bytes(row["credential_id"])):
        raise Denied()
    return result

def install(app, store, verify_pin, lookup, signin, get_lang):
    bp = Blueprint("passkey", __name__, url_prefix="/passkey")

    @bp.after_request
    def no_cache(response):
        response.headers["Cache-Control"] = "no-store, private"
        response.headers["X-Content-Type-Options"] = "nosniff"
        response.headers["Referrer-Policy"] = "no-referrer"
        response.headers["X-Frame-Options"] = "DENY"
        return response

    def route_post(path):
        def decorator(fn):
            @bp.post(path)
            @wraps(fn)
            def endpoint():
                cfg = config(app)
                if not cfg:
                    abort(404)
                try:
                    data, browser = body(cfg), browser_hash()
                    store.limit(cfg, "global", "all", 300, 60)
                    store.limit(cfg, "ip", request.remote_addr or "unknown", 100, 60)
                    store.limit(cfg, "browser", browser.hex(), 20, 60)
                    return fn(cfg, data, browser)
                except Denied as error:
                    return jsonify(ok=False), error.status
                except Exception:
                    # Do not log request, PIN, credentials, IDs or library exception text.
                    return jsonify(ok=False), 400
            return endpoint
        return decorator

    def pin_account(cfg, data):
        raw, pin = data.get("volunteer_id"), data.get("pin")
        if not isinstance(raw, str) or not isinstance(pin, str):
            raise Denied()
        raw, pin = raw.strip().upper(), pin.strip()
        if not re.fullmatch(r"[A-Z0-9-]{1,40}", raw) or not re.fullmatch(r"[0-9]{1,32}", pin):
            raise Denied()
        v = store.resolve(raw)
        key = str(v["编号"]) if v else raw
        store.limit(cfg, "pin", key, 8, 900)
        if (not active(v, cfg) or not verify_pin(v, pin) or
                (not v.get("PIN") and not re.sub(r"\D", "", str(v.get("电话号码") or "")))):
            raise Denied()
        return v

    @bp.get("/settings")
    def settings():
        if not config(app):
            abort(404)
        return render_template_string(SETTINGS_PAGE, zh=get_lang()=="zh")

    @bp.get("/bootstrap")
    def bootstrap():
        if not config(app):
            abort(404)
        response = jsonify(ok=True)
        if not valid_token(request.cookies.get(COOKIE)):
            response.set_cookie(COOKIE, token(), secure=True, httponly=True,
                                samesite="Strict", path="/", max_age=86400*30)
        return response

    @route_post("/register/options")
    def reg_options(cfg, data, browser):
        from webauthn import generate_registration_options, options_to_json
        from webauthn.helpers.structs import (AuthenticatorSelectionCriteria, AuthenticatorAttachment,
            ResidentKeyRequirement, UserVerificationRequirement, PublicKeyCredentialDescriptor)
        v = pin_account(cfg, data)
        vid = str(v["编号"])
        store.prune()
        handle = store.handle(vid)
        credentials = store.credentials(vid)
        if len(credentials) >= 10:
            raise Denied(409)
        t, challenge = store.challenge(browser, "register", vid)
        options = generate_registration_options(rp_id=cfg["rp"], rp_name="Cheras Guan Yin Tang",
            user_name=vid, user_display_name=str(v["姓名"]), user_id=handle, challenge=challenge,
            timeout=60000, authenticator_selection=AuthenticatorSelectionCriteria(
                authenticator_attachment=AuthenticatorAttachment.PLATFORM,
                resident_key=ResidentKeyRequirement.REQUIRED,
                require_resident_key=True, user_verification=UserVerificationRequirement.REQUIRED),
            exclude_credentials=[PublicKeyCredentialDescriptor(id=bytes(c["credential_id"])) for c in credentials])
        return jsonify(ok=True, transaction=t, options=json.loads(options_to_json(options)))

    @route_post("/register/finish")
    def reg_finish(cfg, data, browser):
        row = store.consume_challenge(data.get("transaction"), browser, "register")
        if "volunteer_id" in data:
            raise Denied()
        v = store.exact(row["volunteer_id"])
        if not active(v, cfg):
            raise Denied()
        verified = verify_registration(cfg, data.get("credential"), row["challenge"])
        store.register(str(v["编号"]), verified)
        return jsonify(ok=True)

    @route_post("/auth/options")
    def auth_options(cfg, data, browser):
        from webauthn import generate_authentication_options, options_to_json
        from webauthn.helpers.structs import UserVerificationRequirement
        store.prune()
        t, challenge = store.challenge(browser, "authenticate")
        options = generate_authentication_options(rp_id=cfg["rp"], challenge=challenge,
            timeout=60000, user_verification=UserVerificationRequirement.REQUIRED)
        return jsonify(ok=True, transaction=t, options=json.loads(options_to_json(options)))

    @route_post("/auth/finish")
    def auth_finish(cfg, data, browser):
        row = store.consume_challenge(data.get("transaction"), browser, "authenticate")
        if "volunteer_id" in data:
            raise Denied()
        credential = client_data(data.get("credential"))
        grant = store.authenticate(cfg, browser, credential, row["challenge"], verify_assertion)
        return jsonify(ok=True, grant=grant, expires_in=GRANT_SECONDS)

    @route_post("/lookup")
    def lookup_route(cfg, data, browser):
        v = store.grant(data.get("grant"), browser, False)
        if not active(v, cfg) or "volunteer_id" in data:
            raise Denied()
        return lookup(v)

    @route_post("/signin")
    def signin_route(cfg, data, browser):
        if "volunteer_id" in data or "pin" in data:
            raise Denied()
        v = store.grant(data.get("grant"), browser, True)
        if not active(v, cfg):
            raise Denied()
        # Only role/card/assignment are user choices; identity is exclusively server-derived.
        role, card, assignment = (data.get(k, "") for k in ("role","card_no","assignment_id"))
        if not all(isinstance(x, (str,int)) for x in (role,card,assignment)):
            raise Denied(400)
        return signin(v, str(role).strip(), str(card).strip(), str(assignment).strip())

    @route_post("/credentials")
    def credentials_route(cfg, data, browser):
        v = pin_account(cfg, data)
        rows = store.credentials(str(v["编号"]))
        return jsonify(ok=True, credentials=[{
            "ref": x["credential_ref"],
            "created": x["created_at"].isoformat(),
            "last_used": x["last_used_at"].isoformat() if x["last_used_at"] else None
        } for x in rows])

    @route_post("/revoke")
    def revoke_route(cfg, data, browser):
        v = pin_account(cfg, data)
        ref = data.get("ref")
        if not valid_token(ref):
            raise Denied()
        store.revoke(str(v["编号"]), ref)
        return jsonify(ok=True)

    app.register_blueprint(bp)

SETTINGS_PAGE = """<!doctype html>
<html lang="{{ 'zh' if zh else 'en' }}"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{{ '指纹设置' if zh else 'Passkey settings' }}</title>
<style>
body{margin:0;background:#f4f8f5;color:#213b29;font:16px system-ui,sans-serif}
main{max-width:460px;margin:24px auto;padding:22px;background:white;border-radius:16px;box-shadow:0 3px 20px #0001}
a{color:#166534}label{display:block;margin:14px 0 5px;font-weight:600}input,button{box-sizing:border-box;width:100%;font:inherit;padding:12px;border-radius:8px}
input{border:1px solid #b8c8bd}button{border:0;background:#21794a;color:#fff;font-weight:600;margin-top:12px;cursor:pointer}button.secondary{background:#475569}button.revoke{background:#9a3412}
button:disabled{opacity:.6}p{line-height:1.55}#pk-status{min-height:1.5em;font-weight:600}li{margin:12px 0;padding:12px;border:1px solid #ddd;border-radius:8px}ul{padding:0;list-style:none}
</style><script defer src="{{ url_for('static',filename='js/passkey.js') }}"></script></head>
<body><main id="pk-settings" data-zh="{{ '1' if zh else '0' }}"><a href="/">← {{ '返回签到' if zh else 'Back to check-in' }}</a>
<h1>{{ '指纹设置' if zh else 'Passkey settings' }}</h1>
<p>{{ '仅限本人手机。指纹、人脸或手机锁屏密码由手机系统验证；本系统不会收集这些资料。设置成功后仍需选择岗位完成签到。' if zh else 'Use your own phone only. Your device verifies your fingerprint, face or screen lock. We do not collect these details. You must still select a role to check in.' }}</p>
<p id="pk-status" role="status" aria-live="polite"></p>
<section id="pk-controls" hidden>
<label for="pk-id">{{ '义工编号（例如 CHE-108）' if zh else 'Volunteer ID (e.g. CHE-108)' }}</label>
<input id="pk-id" maxlength="40" autocomplete="off">
<label for="pk-pin">PIN</label><input id="pk-pin" type="password" inputmode="numeric" maxlength="32" autocomplete="off">
<button id="pk-enroll" type="button">{{ '启用／新增通行密钥' if zh else 'Enable / add passkey' }}</button>
<button id="pk-list" class="secondary" type="button">{{ '管理／撤销通行密钥' if zh else 'Manage / revoke passkeys' }}</button>
<ul id="pk-credentials"></ul>
<hr><button id="pk-recover" class="secondary" type="button">{{ '找回快速签到入口（已有通行密钥）' if zh else 'Restore quick check-in (existing passkey)' }}</button>
</section></main></body></html>"""
