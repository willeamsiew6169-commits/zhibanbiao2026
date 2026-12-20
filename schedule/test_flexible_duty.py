import unittest
from unittest.mock import patch
from schedule.builders import duty_v2 as d
H,C=d.PLACES
def row(i,a,b,p=''): return dict(volunteer_id=i,start_time=a,end_time=b,assigned_place=p)
class FlexibleTests(unittest.TestCase):
    def plan(self, people, existing=(), day='2026-12-13', mode=True, meal=False):
        with patch.object(d,'is_meal_festival_day',return_value=meal):
            return d.plan_for_date(people,existing=existing,target_date=day,patch_mode=mode)
    def spans(self,r,i='A'): return [(d._start(p),d._end(p),k[1:]) for k,p in r if p['volunteer_id']==i]
    def test_short_coverage(self):
        for day in ['2026-12-14','2026-12-13']:
            r=self.plan([row('A','14:00','16:30')],[row('B','14:00','16:00',C),row('D','16:00','16:30',H)],day)
            self.assertEqual(self.spans(r),[(840,960,H),(960,990,C)])
    def test_balanced_two_hours(self):
        r=self.plan([row('A','14:00','16:00')],[row('B','14:00','16:00',H),row('C','14:00','16:00',C),row('D','14:00','15:00',C),row('E','15:00','16:00',H)])
        self.assertEqual(self.spans(r),[(840,900,H),(900,960,C)])
    def test_short_single(self):
        for end in ['14:30','15:00','15:30']:
            self.assertEqual(len(self.spans(self.plan([row('A','14:00',end)]))),1)
    def test_busy_no_half_hour_for_ratio(self):
        e=[row('B','14:00','16:30',H),row('C','14:00','16:30',C),row('D','14:00','16:00',C),row('E','16:00','16:30',H)]
        r=self.spans(self.plan([row('A','14:00','16:30')],e))
        self.assertTrue(len(r)==1 or min(b-a for a,b,p in r)>=60)
    def test_full_mode(self):
        r=self.plan([row('A','14:00','16:00'),row('B','14:00','16:00')],mode=False)
        self.assertEqual({k[1:] for k,p in r},{H,C})
    def test_fixed(self):
        self.assertEqual(self.spans(self.plan([row('STW-152','14:00','16:30')]),'STW-152'),[(840,990,C)])
if __name__=='__main__': unittest.main()
