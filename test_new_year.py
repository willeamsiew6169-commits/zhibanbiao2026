import unittest
from datetime import date
from types import SimpleNamespace
from unittest.mock import patch
import lunar_rules as rules
from schedule.services import flower_fruit_generator as gen

class NewYearTests(unittest.TestCase):
    def test_years(self):
        for y in (2027, 2028, 2029, 2030):
            d = date(y,1,1)
            info = rules.get_special_day_info(d)
            self.assertTrue(info['is_special'])
            self.assertTrue(info['setup_shifu'])
            self.assertEqual(info['start_time'],'06:00')
            self.assertIn('元旦',info['special_names'])
            self.assertTrue(rules.get_next_day_remove_info(date(y,1,2))['need_remove_today_after_12'])
            self.assertEqual(gen.auto_special_days(y-1,12)[31],('👉','佛台+供台','元旦前夕'))
    def test_2027_no_meal(self):
        self.assertFalse(rules.is_meal_festival_day(date(2027,1,1)))
    def test_collision(self):
        with patch.object(rules,'solar_to_lunar',return_value=SimpleNamespace(month=11,day=15)):
            self.assertEqual(rules.get_special_day_info(date(2027,1,1))['special_names'],['元旦','农历十五'])
    def test_amituo_collision(self):
        with patch.object(gen,'get_lunar',return_value=SimpleNamespace(month=11,day=17)):
            self.assertIn(31,gen.auto_special_days(2026,12))
    def test_manual_december(self):
        points=[date(2026,11,30)]+[date(2026,12,d) for d in (8,15,22,27,31)]+[date(2027,1,1)]
        self.assertTrue(all((b-a).days<=gen.MAX_GAP for a,b in zip(points,points[1:])))

if __name__=='__main__': unittest.main()
