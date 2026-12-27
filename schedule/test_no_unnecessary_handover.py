import unittest
from unittest.mock import patch
from copy import deepcopy
from schedule.builders import duty_v2 as d
H,C=d.PLACES

def p(i,s,e,place=None):
    return dict(volunteer_id=i,start_time=s,end_time=e,assigned_place=place)

class NoUnnecessaryHandover(unittest.TestCase):
    def run_plan(self, people, existing=(), mode=False, history=None):
        before=deepcopy(existing)
        with patch.object(d,'is_meal_festival_day',return_value=False):
            result=d.plan_for_date(people,existing=existing,history=history,target_date='2026-12-28',patch_mode=mode)
        self.assertEqual(existing,before)
        return result
    def test_same_shift_history(self):
        people=[p('CHE-19','10:00','12:00'),p('CHE-90','10:00','12:00'),p('CHE-170','12:00','14:00'),p('CHE-229','12:00','15:00')]
        history={x['volunteer_id']:{'counts':{H:0,C:10}} for x in people}
        for mode in (False,True):
            result=self.run_plan(people,mode=mode,history=history)
            morning=[(k[1:],x) for k,x in result if x['volunteer_id'] in ('CHE-19','CHE-90')]
            self.assertEqual(len(morning),2)
            self.assertEqual({k for k,x in morning},{H,C})
            self.assertTrue(all((d._start(x),d._end(x))==(600,720) for k,x in morning))
    def test_equal_staffing_score(self):
        a,b=p('A','10:00','12:00'),p('B','10:00','12:00')
        stable=[(a,[(600,720,H)]),(b,[(600,720,C)])]
        swap=[(a,[(600,630,H),(630,720,C)]),(b,[(600,630,C),(630,720,H)])]
        # Different historical preferences cannot outweigh equal staffing continuity.
        history={'A':{'counts':{H:10,C:0}},'B':{'counts':{H:0,C:10}}}
        self.assertLess(d._score(stable,[],history,flexible=True),d._score(swap,[],history,flexible=True))
    def test_patch_preserves_needed_move(self):
        old=[p('B','14:00','16:00',C),p('D','16:00','16:30',H)]
        result=self.run_plan([p('A','14:00','16:30')],old,True)
        self.assertEqual([(d._start(x),d._end(x),k[1:]) for k,x in result],[(840,960,H),(960,990,C)])
