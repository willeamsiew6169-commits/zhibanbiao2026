import unittest, copy
from unittest.mock import patch
from schedule.builders import duty_v2 as d
H,C=d.PLACES
def row(i,a,b,p=''):
    return dict(volunteer_id=i,start_time=a,end_time=b,assigned_place=p)
class Test(unittest.TestCase):
    def run_plan(self, new, existing, **kw):
        old=copy.deepcopy(existing)
        with patch.object(d,'is_meal_festival_day',return_value=kw.pop('meal',False)):
            result=d.plan_for_date([new],existing=existing,target_date='2026-12-13',patch_mode=True,**kw)
        self.assertEqual(existing,old)
        return [k[1:] for k,_ in result]
    def test_actual(self):
        e=[row('CHE-243','2pm','6pm',C),row('STW-152','2pm','3:30pm',H),row('CHE-139','2:30pm','4:30pm',C),row('825','3pm','6pm',H),row('CHE-11','2:30pm','3pm',C)]
        self.assertEqual(self.run_plan(row('CHE-103','3pm','6pm'),e),[H,C])
    def test_ratios(self):
        for n in range(1,10):
            with self.subTest(n=n):
                h=(n+1)//2 if n==1 else n//2
                c=n-h
                e=[row(str(i),'4pm','6pm',H if i<h else C) for i in range(n)]
                target=(n+2)//2
                self.assertEqual(self.run_plan(row('new','4pm','6pm'),e),[C if c<target else H])
    def test_single(self): self.assertEqual(self.run_plan(row('new','3pm','6pm'),[]),[H])
    def test_fixed(self): self.assertEqual(self.run_plan(row('STW-152','3pm','6pm'),[row('a','3pm','6pm',C)]),[C])
    def test_coverage(self): self.assertEqual(self.run_plan(row('new','3pm','6pm'),[row('a','3pm','6pm',C)]),[H])
    def test_preserved(self): self.assertEqual(self.run_plan(row('new','3pm','6pm'),[],preserved=[(900,960,C)]),[C,H])
    def test_meal_afternoon(self): self.assertEqual(self.run_plan(row('new','4pm','6pm'),[row('a','4pm','6pm',H),row('b','4pm','6pm',C)],meal=True),[C])
if __name__=='__main__': unittest.main()
