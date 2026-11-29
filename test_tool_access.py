import unittest
from unittest.mock import patch
from flask import Flask, Blueprint
from volunteer_tool_access import install, KEY

class AccessTests(unittest.TestCase):
    def setUp(self):
        app=Flask(__name__); app.secret_key='offline-test-only'; app.testing=True
        app.add_url_rule('/', 'index', lambda:'home')
        app.add_url_rule('/download_reading','download_reading',lambda:'export')
        for name in ('reading','calendar','xfz'):
            bp=Blueprint(name,__name__)
            bp.add_url_rule('/'+name,'home',lambda:'private')
            bp.add_url_rule('/'+name+'/write','write',lambda:'write',methods=['POST'])
            app.register_blueprint(bp)
        install(app); self.client=app.test_client()
    def grant(self,tool,expires=9999999999):
        with self.client.session_transaction() as s:s[KEY]={'tool':tool,'id':'CHE-123','expires':expires}
    def test_direct_pages(self):
        for tool in ('reading','calendar','xfz'):
            r=self.client.get('/'+tool); self.assertEqual(r.status_code,302); self.assertTrue(r.location.endswith('/'+tool))
    def test_direct_writes_and_export(self):
        for tool in ('reading','calendar','xfz'):self.assertEqual(self.client.post('/'+tool+'/write').status_code,403)
        self.assertEqual(self.client.get('/download_reading').status_code,403)
    def test_scope(self):
        self.grant('calendar');self.assertEqual(self.client.get('/calendar').status_code,200);self.assertEqual(self.client.get('/xfz').status_code,302)
    def test_expiry(self):
        self.grant('calendar',0);self.assertEqual(self.client.get('/calendar').status_code,302)
    def test_home_clears(self):
        self.grant('calendar');self.client.get('/');self.assertEqual(self.client.get('/calendar').status_code,302)
    def test_no_cache(self):
        self.grant('reading');self.assertIn('no-store',self.client.get('/reading').headers['Cache-Control'])
if __name__=='__main__':unittest.main()
