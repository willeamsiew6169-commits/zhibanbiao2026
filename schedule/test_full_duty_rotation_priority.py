import unittest
from unittest.mock import patch
from copy import deepcopy
from schedule.builders import duty_v2 as d
H,C=d.PLACES

def p(i,s,e,place=None):
    return dict(volunteer_id=i,start_time=s,end_time=e,assigned_place=place)

class FullDutyRotationPriority(unittest.TestCase):
    def run_plan(self, old, mode=True, people=None, **kw):
        before=deepcopy(old)
        with patch.object(d,'is_meal_festival_day',return_value=False):
            r=d.plan_for_date(people or [p('CHE-126','10:00','18:00')],existing=old,patch_mode=mode,target_date='2026-12-30',**kw)
        self.assertEqual(old,before)
        return [(d._start(x),d._end(x),k[1:]) for k,x in r if x['volunteer_id']=='CHE-126']
    def test_equal_coverage_rotation(self):
        old=[p('B','10:00','14:00',H),p('D','14:00','18:00',H),p('E','14:00','18:00',C)]
        for mode in (True,False):
            self.assertEqual(self.run_plan(old,mode),[(600,840,C),(840,1080,H)])
    def test_current_roster_without_zhang(self):
        old=[p('CHE-90','10:00','12:00',H),p('CHE-19','10:00','12:00',C),p('STW-146','12:00','14:00',H),p('CHE-177','13:00','14:00',H),p('CHE-177','14:00','15:00',C),p('CHE-184','15:00','18:00',C)]
        self.assertEqual(self.run_plan(old),[(600,840,C),(840,1080,H)])
    def test_coverage_exception(self):
        old=[p('B','10:00','18:00',H)]
        self.assertEqual(self.run_plan(old),[(600,840,C),(840,1080,C)])
    def test_preserved_same_place(self):
        old=[p('B','10:00','18:00',H)]
        self.assertEqual(self.run_plan(old,people=[p('CHE-126','10:00','18:00')],preserved=[(600,840,C),(840,1080,C)]),[(600,840,C),(840,1080,C)])
    def test_lunch_score_cannot_override_full_rotation(self):
        old=[p(str(i),s,e,place) for i,(s,e,place) in enumerate([
            ('11:00','12:00',H),('13:00','14:00',C),('11:00','15:00',H),
            ('13:00','17:00',H),('11:00','13:00',H),('11:00','15:00',C),
            ('11:00','12:00',H),('10:00','12:00',H),('10:00','14:00',C)])]
        self.assertEqual(self.run_plan(old),[(600,840,H),(840,1080,C)])
