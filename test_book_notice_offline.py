"""Pure Python/Jinja2 focused tests (no Flask runtime, DB or network)."""
import ast
from pathlib import Path
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo
from types import SimpleNamespace
from unittest.mock import Mock
from jinja2 import Environment
import unittest

ROOT=Path(__file__).resolve().parent
TZ=ZoneInfo('Asia/Kuala_Lumpur')
A=ast.parse((ROOT/'app.py').read_text(encoding='utf-8'))
S=ast.parse((ROOT/'attendance_service.py').read_text(encoding='utf-8'))
def extract(tree,names,env):
    nodes=[n for n in tree.body if (isinstance(n,ast.FunctionDef) and n.name in names) or (isinstance(n,ast.Assign) and any(isinstance(t,ast.Name) and t.id in names for t in n.targets))]
    exec(compile(ast.Module(body=nodes,type_ignores=[]),'<actual source>','exec'),env)
class OfflineTests(unittest.TestCase):
    def setUp(self):
        self.now=datetime(2026,12,15,13,tzinfo=TZ)
        class Clock(datetime):
            @classmethod
            def now(cls,tz=None): return self.now
        self.messages=[]
        self.query=Mock(return_value={'ok':1})
        self.request=SimpleNamespace(headers={},form={},args={})
        service=dict(db_query=self.query,now_date_str=lambda:self.now.date().isoformat())
        extract(S,{'has_active_signup_for_role','get_assignment_id_candidates'},service)
        def sign_in(*args,receipt,**kwargs):
            receipt.update(volunteer_id='CHE-123',name='Test',role=args[2],place='Test',time='13:00')
            return True,'OK'
        self.signin=Mock(side_effect=sign_in)
        self.app=SimpleNamespace(route=lambda *a,**k:lambda f:f,logger=Mock())
        self.env=dict(app=self.app,datetime=Clock,ZoneInfo=ZoneInfo,request=self.request,sign_in=self.signin,
            auto_signout_unfinished_today=Mock(),has_active_signup_for_role=service['has_active_signup_for_role'],
            url_for=lambda *a,**k:'/',redirect=lambda x:('redirect',x),jsonify=lambda **k:k,
            flash=lambda msg,cat:self.messages.append((cat,msg)),get_lang=lambda:'zh')
        extract(A,{'_BOOK_NOTICE_END','_BOOK_NOTICE_CATEGORY','_book_notice_remaining_ms','_can_show_book_notice','PAGE','do_sign_in'},self.env)
        self.jinja=Environment(autoescape=True)
        self.template=self.jinja.from_string(self.env['PAGE'])
    def post(self,role='值班',card='123',ajax=False):
        self.request.form=dict(volunteer_id='123',pin='1234',role=role,card_no=card)
        self.request.headers={'X-Volunteer-Submit':'1'} if ajax else {}
        return self.env['do_sign_in']()
    def render(self):
        msgs=self.messages[:];self.messages.clear()
        return self.template.render(t=__import__('collections').defaultdict(str,html_lang='zh'),request=self.request,url_for=lambda *a,**k:'/',
            get_flashed_messages=lambda **k:msgs,role_text_labels={},today_count=1,not_out=1,done_out=0,
            today_text='2026-12-15',today_date='2026-12-15',lunar_text='',buddhist_day='',calendar_is_open=False,
            book_notice_remaining_ms=self.env['_book_notice_remaining_ms']())
    def check(self,shown):
        html=self.render()
        for x in ('id="bookApplicationNotice"','请勿转发或宣传此申请','此申请只限有报名值班的义工'):
            self.assertEqual(x in html,shown)
        return html
    def test_public(self): self.check(False);self.query.assert_not_called()
    def test_success(self):
        self.assertEqual(self.post(),('redirect','/'))
        self.assertIn('id="signinSuccessNotice"',self.check(True))
        sql,params=self.query.call_args.args
        self.assertIn("<> 'cancelled'",sql);self.assertIn('signup_date = %s',sql);self.assertIn('role = %s',sql)
        self.assertEqual(params,(['CHE-123','123'],'2026-12-15','值班'))
        self.check(False)
    def test_ajax(self): self.assertEqual(self.post(ajax=True),{'next':'/'});self.check(True)
    def test_unbooked_or_cancelled(self):
        self.query.return_value=None;self.post();self.assertIn('id="signinSuccessNotice"',self.check(False))
    def test_other_role(self): self.post('卫生');self.check(False);self.query.assert_not_called()
    def test_failed(self):
        self.signin.side_effect=None;self.signin.return_value=(False,'PIN 不正确。');self.post();self.check(False);self.query.assert_not_called()
    def test_missing_card(self): self.post(card='');self.check(False);self.signin.assert_not_called()
    def test_db_error(self):
        self.query.side_effect=RuntimeError('test');self.post();self.assertIn('id="signinSuccessNotice"',self.check(False))
    def test_before_deadline(self): self.now=datetime(2026,12,27,23,59,59,tzinfo=TZ);self.post();self.check(True)
    def test_deadline(self): self.now=datetime(2026,12,28,tzinfo=TZ);self.post();self.check(False);self.query.assert_not_called()
    def test_cross_deadline(self):
        self.now=datetime(2026,12,27,23,59,59,tzinfo=TZ);self.post();self.now+=timedelta(seconds=1);self.check(False)
    def test_actual_receipt(self):
        f=next(n for n in S.body if isinstance(n,ast.FunctionDef) and n.name=='sign_in')
        updates=[n for n in ast.walk(f) if isinstance(n,ast.Call) and isinstance(n.func,ast.Attribute) and isinstance(n.func.value,ast.Name) and n.func.value.id=='receipt' and n.func.attr=='update']
        self.assertEqual(len(updates),2)
        for n in updates:self.assertEqual(ast.unparse(next(k.value for k in n.keywords if k.arg=='volunteer_id')),"volunteer['编号']")
if __name__=='__main__':unittest.main(verbosity=2)
