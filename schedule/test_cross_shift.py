import unittest
from unittest.mock import patch
from schedule.builders import duty_v2 as d
H,C=d.PLACES
def p(i,s,e,place=None): return dict(volunteer_id=i,start_time=s,end_time=e,assigned_place=place)
class CrossShift(unittest.TestCase):
 def run_plan(self,people,existing=(),mode=False,day='2026-12-17',**kw):
  with patch.object(d,'is_meal_festival_day',return_value=False):
   return d.plan_for_date(people,existing=existing,patch_mode=mode,target_date=day,**kw)
 def spans(self,r,i='A'): return [(d._start(x),d._end(x),k[1:]) for k,x in r if x['volunteer_id']==i]
 def test_cross(self):
  for s,e in [('10:00','16:00'),('11:00','17:00'),('12:00','16:00'),('13:00','18:00')]:
   for day in ['2026-12-17','2026-12-19']:
    r=self.run_plan([p('A',s,e),p('B',s,e)],day=day)
    a,b=self.spans(r); self.assertEqual(a[1],840); self.assertEqual(b[0],840); self.assertNotEqual(a[2],b[2])
 def test_patch(self):
  old=[p('B','10:00','14:00',H),p('C','14:00','16:00',C)]
  self.assertEqual(self.spans(self.run_plan([p('A','10:00','16:00')],old,True)),[(600,840,C),(840,960,H)])
 def test_coverage_exception(self):
  old=[p('B','10:00','16:00',C)]
  self.assertEqual(self.spans(self.run_plan([p('A','10:00','16:00')],old,True)),[(600,840,H),(840,960,H)])
 def test_single_hall(self):
  self.assertEqual(self.spans(self.run_plan([p('A','10:00','16:00')])),[(600,840,H),(840,960,H)])
 def test_options_positive(self):
  for s in ['10:00','10:15','10:30','13:30','14:00']:
   for e in ['14:30','16:00','18:00']:
    for opt in d._options(p('A',s,e),flexible=True):
     self.assertTrue(all(b>a for a,b,_ in opt))
 def test_preserved(self):
  r=self.run_plan([p('A','10:00','16:00')],mode=True,preserved=[(600,840,C)])
  self.assertEqual(self.spans(r)[0],(600,840,C))
