"""Offline focused tests. Run from folder: python test_book_notice.py
No production imports, database, WhatsApp or network access.
Extracts real routes and template from the supplied files; mocks dependencies.
"""
import ast
import unittest
from pathlib import Path
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo
from unittest.mock import Mock
from flask import Flask, request, flash, redirect, jsonify, make_response, render_template_string, get_flashed_messages, url_for

ROOT = Path(__file__).resolve().parent
TZ = ZoneInfo("Asia/Kuala_Lumpur")
APP_SOURCE = (ROOT / "app.py").read_text(encoding="utf-8")
SERVICE_SOURCE = (ROOT / "attendance_service.py").read_text(encoding="utf-8")
APP_AST = ast.parse(APP_SOURCE)
SERVICE_AST = ast.parse(SERVICE_SOURCE)
def load_nodes(tree, names, env):
    nodes = [n for n in tree.body if
             (isinstance(n, ast.FunctionDef) and n.name in names) or
             (isinstance(n, ast.Assign) and any(isinstance(t, ast.Name) and t.id in names for t in n.targets))]
    exec(compile(ast.Module(body=nodes, type_ignores=[]), "<extracted production code>", "exec"), env)

class NoticeTests(unittest.TestCase):
    def setUp(self):
        self.app = Flask(__name__)
        self.app.secret_key = "test-only"
        self.app.testing = True
        self.now = datetime(2026, 12, 15, 13, tzinfo=TZ)
        class Clock(datetime):
            @classmethod
            def now(cls, tz=None):
                return self.now.astimezone(tz) if tz else self.now.replace(tzinfo=None)
        self.signup = Mock(return_value={"ok": 1})
        self.service_env = dict(db_query=self.signup, now_date_str=lambda: self.now.date().isoformat())
        load_nodes(SERVICE_AST, {"has_active_signup_for_role", "get_assignment_id_candidates"}, self.service_env)
        def successful_signin(*args, receipt, **kwargs):
            receipt.update(volunteer_id="CHE-123", name="Test", role=args[2], place="Test place", time="13:00")
            return True, "OK"
        self.signin = Mock(side_effect=successful_signin)
        def fake_url_for(endpoint, **kwargs):
            if endpoint in ("index", "do_sign_in"):
                return url_for(endpoint, **kwargs)
            return "/stub/" + endpoint
        self.env = dict(app=self.app, datetime=Clock, ZoneInfo=ZoneInfo,
            request=request, flash=flash, redirect=redirect, jsonify=jsonify,
            make_response=make_response, render_template_string=render_template_string,
            get_flashed_messages=get_flashed_messages, url_for=fake_url_for,
            sign_in=self.signin, auto_signout_unfinished_today=Mock(),
            has_active_signup_for_role=self.service_env["has_active_signup_for_role"],
            get_today_stats=lambda: {"total":1,"open":1,"finished":0},
            get_lang=lambda:"zh", get_text=lambda:__import__('collections').defaultdict(str,html_lang='zh'),
            get_special_day_info=lambda d:{}, db_query=Mock(return_value=None),
            ROLES=["值班","卫生"], role_label=lambda r:r,
            now_date_str=lambda:self.now.date().isoformat())
        self.app.jinja_env.globals["url_for"] = fake_url_for
        # index has local imports of datetime; patch only its notice-time helper via
        # the extracted Clock, leaving other display data irrelevant to this test.
        load_nodes(APP_AST, {"_BOOK_NOTICE_END","_BOOK_NOTICE_CATEGORY","_book_notice_remaining_ms",
            "_can_show_book_notice","PAGE","index","do_sign_in"}, self.env)
        self.client = self.app.test_client()
    def submit(self, role="值班", ajax=False, card="1"):
        r=self.client.post("/signin",data={"volunteer_id":"123","pin":"1234","role":role,"card_no":card},
            headers={"X-Volunteer-Submit":"1"} if ajax else {})
        if ajax:
            self.assertEqual(r.json,{"next":"/"})
        else:
            self.assertEqual(r.status_code,302)
        return self.client.get("/")
    def assert_notice(self,r,shown):
        html=r.get_data(as_text=True)
        for text in ('id="bookApplicationNotice"','请勿转发或宣传此申请','此申请只限有报名值班的义工'):
            self.assertEqual(text in html,shown)
        if shown:
            self.assertIn("no-store",r.headers.get("Cache-Control",""))
        return html
    def test_public_home(self):
        self.assert_notice(self.client.get("/"),False)
        self.signup.assert_not_called()
    def test_success_redirect(self):
        h=self.assert_notice(self.submit(),True)
        self.assertIn('id="signinSuccessNotice"',h)
        sql,params=self.signup.call_args.args
        self.assertIn("signup_date = %s",sql)
        self.assertIn("role = %s",sql)
        self.assertIn("<> 'cancelled'",sql)
        self.assertEqual(params,(["CHE-123","123"],"2026-12-15","值班"))
        self.assert_notice(self.client.get("/"),False)
    def test_success_ajax(self):
        self.assert_notice(self.submit(ajax=True),True)
    def test_no_active_signup_including_cancelled(self):
        self.signup.return_value=None
        h=self.assert_notice(self.submit(),False)
        self.assertIn('id="signinSuccessNotice"',h)
    def test_other_role(self):
        self.assert_notice(self.submit("卫生"),False)
        self.signup.assert_not_called()
    def test_failed_pin(self):
        self.signin.side_effect=None
        self.signin.return_value=(False,"PIN 不正确。")
        h=self.assert_notice(self.submit(),False)
        self.assertNotIn('id="signinSuccessNotice"',h)
        self.signup.assert_not_called()
    def test_missing_card(self):
        self.assert_notice(self.submit(card=""),False)
        self.signin.assert_not_called()
    def test_query_exception_preserves_success(self):
        self.signup.side_effect=RuntimeError("mock DB error")
        h=self.assert_notice(self.submit(),False)
        self.assertIn('id="signinSuccessNotice"',h)
    def test_last_minute(self):
        self.now=datetime(2026,12,27,23,59,59,tzinfo=TZ)
        self.assert_notice(self.submit(),True)
    def test_midnight_and_after(self):
        self.now=datetime(2026,12,28,0,0,tzinfo=TZ)
        self.assert_notice(self.submit(),False)
        self.signup.assert_not_called()
    def test_redirect_crosses_deadline(self):
        self.now=datetime(2026,12,27,23,59,59,tzinfo=TZ)
        self.client.post("/signin",data={"volunteer_id":"123","pin":"1234","role":"值班","card_no":"1"})
        self.now+=timedelta(seconds=1)
        h=self.assert_notice(self.client.get("/"),False)
        self.assertIn('id="signinSuccessNotice"',h)
    def test_separate_client(self):
        self.assert_notice(self.submit(),True)
        self.assert_notice(self.app.test_client().get("/"),False)
    def test_receipt_identity_in_both_service_success_paths(self):
        fn=next(n for n in SERVICE_AST.body if isinstance(n,ast.FunctionDef) and n.name=="sign_in")
        updates=[n for n in ast.walk(fn) if isinstance(n,ast.Call) and isinstance(n.func,ast.Attribute)
                 and isinstance(n.func.value,ast.Name) and n.func.value.id=="receipt" and n.func.attr=="update"]
        self.assertEqual(len(updates),2)
        for n in updates:
            v=next(k.value for k in n.keywords if k.arg=="volunteer_id")
            self.assertEqual(ast.unparse(v),"volunteer['编号']")
if __name__=="__main__":
    unittest.main(verbosity=2)
