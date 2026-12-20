import unittest
from unittest.mock import patch
from copy import deepcopy
from schedule.builders import duty_v2 as d
H,C=d.PLACES

def p(i,s,e,place=None):
    return dict(volunteer_id=i,start_time=s,end_time=e,assigned_place=place)

class DynamicDuty(unittest.TestCase):
    def plan(self,people,old,mode=True,day='2026-12-20'):
        before=deepcopy(old)
        with patch.object(d,'is_meal_festival_day',return_value=False):
            result=d.plan_for_date(people,existing=old,target_date=day,patch_mode=mode)
        self.assertEqual(old,before)
        return [(d._start(x),d._end(x),k[1:]) for k,x in result]
    def test_equal_average_different_gaps(self):
        old=[p('H1','14:00','18:00',H),p('H2','16:00','18:00',H),p('C1','14:00','17:00',C),p('C2','14:00','16:00',C),p('C3','14:00','15:00',C)]
        for mode in (True,False):
            self.assertEqual(self.plan([p('N','14:00','18:00')],old,mode),[(840,960,H),(960,1080,C)])
    def test_four_people_half_hour(self):
        old=[p('H1','14:00','18:00',H),p('C1','14:00','18:00',C),p('C2','14:00','15:00',C)]
        for mode in (True,False):
            self.assertEqual(self.plan([p('N','14:00','14:30')],old,mode),[(840,870,H)])
    def test_morning_crowd_does_not_block_sparse_afternoon(self):
        old=[p('M'+str(i),'10:00','12:00',H if i%2 else C) for i in range(8)]
        old += [p('H1','14:00','16:00',H),p('C1','14:00','16:30',C),p('H2','16:00','16:30',H)]
        # Sparse weekday: short move improves actual ratio without empty posts.
        old[-1]=p('C2','14:00','16:00',C)
        old.append(p('H2','16:00','16:30',H))
        self.assertEqual(self.plan([p('N','14:00','16:30')],old,day='2026-12-21'),[(840,960,H),(960,990,C)])
