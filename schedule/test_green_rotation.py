import unittest
from unittest.mock import patch
from copy import deepcopy
from schedule.builders import duty_v2 as d
H,C=d.PLACES

def p(i,s,e,place=None):
    return dict(volunteer_id=i,start_time=s,end_time=e,assigned_place=place)

class GreenRotation(unittest.TestCase):
    def plan(self, people, existing=(), mode=False):
        old=deepcopy(existing)
        with patch.object(d,'is_meal_festival_day',return_value=False):
            rows=d.plan_for_date(people,existing=existing,patch_mode=mode,target_date='2027-01-01')
        self.assertEqual(existing,old)
        return [(x['volunteer_id'],d._start(x),d._end(x),k[1:]) for k,x in rows]
    def test_separate_signups(self):
        rows=self.plan([p('A','8:00','10:00'),p('B','8:00','10:00'),p('A','10:00','13:00'),p('D','10:00','13:00')])
        self.assertEqual(len({r[3] for r in rows if r[0]=='A'}),2)
    def test_patch(self):
        rows=self.plan([p('A','10:00','13:00')],[p('A','8:00','10:00',C),p('B','10:00','13:00',C)],True)
        self.assertEqual(rows,[('A',600,780,H)])
    def test_three_shifts(self):
        rows=self.plan([p('A','8:00','18:00'),p('B','8:00','18:00')])
        for i in ('A','B'):
            places=[r[3] for r in rows if r[0]==i]
            self.assertEqual(len(places),3)
            self.assertNotEqual(places[0],places[1]); self.assertNotEqual(places[1],places[2])
    def test_fixed(self):
        rows=self.plan([p('STW-152','8:00','13:00')])
        self.assertTrue(all(r[3]==C for r in rows))
    def test_coverage_exception(self):
        rows=self.plan([p('A','10:00','13:00')],[p('A','8:00','10:00',C),p('B','10:00','13:00',H)],True)
        self.assertEqual(rows,[('A',600,780,C)])
