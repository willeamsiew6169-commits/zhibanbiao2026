import ast
from pathlib import Path
import re
import unittest
from flask import Flask, request, jsonify
from unittest.mock import Mock
ROOT=Path(__file__).resolve().parent
class Tests(unittest.TestCase):
    def test_lookup(self):
        tree=ast.parse((ROOT/'reading_web.py').read_text())
        fn=next(n for n in tree.body if isinstance(n,ast.FunctionDef) and n.name=='reading_lookup_number');fn.decorator_list=[]
        lookup=Mock(side_effect=lambda n: ('测试姓名','member') if n=='CHE-208' else None)
        query=Mock(return_value={'exists':1})
        ns=dict(request=request,jsonify=jsonify,re=re,get_reading_person_by_number=lookup,db_query=query,now_date_str=lambda:'2026-11-29')
        exec(compile(ast.Module(body=[fn],type_ignores=[]),'lookup','exec'),ns)
        app=Flask(__name__);app.add_url_rule('/lookup',view_func=ns[fn.name],methods=['POST'])
        with app.test_client() as c:
            r=c.post('/lookup',data={'number':'CHE-208'});self.assertEqual(r.json,dict(ok=True,name='测试姓名',recorded=True));self.assertEqual(r.headers['Cache-Control'],'no-store')
            query.return_value=None;self.assertFalse(c.post('/lookup',data={'number':'CHE-208'}).json['recorded'])
            self.assertEqual(c.post('/lookup',data={'number':'STW-208'}).status_code,404)
            self.assertEqual(c.post('/lookup',data={'number':'CHE-abc'}).status_code,400)
            self.assertEqual(lookup.call_count,3);self.assertEqual(query.call_count,2)
    def test_templates(self):
        for name in ('app.py','admin_web.py','reading_web.py'): ast.parse((ROOT/name).read_text())
        a=(ROOT/'app.py').read_text(); self.assertIn('#volunteer_id {background:#EAF7EF',a);self.assertIn('#pin {background:#EDF4FF',a);self.assertIn('#card_no {background:#FFF8E5',a)
        a=(ROOT/'admin_web.py').read_text();self.assertIn('id="backfillSearch"',a);self.assertIn('name="id" required onchange=',a)
if __name__=='__main__': unittest.main(verbosity=2)
