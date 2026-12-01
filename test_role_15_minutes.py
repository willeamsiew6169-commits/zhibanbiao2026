"""Offline isolated tests of the actual role transition function; no database imports."""
import ast
import datetime
from pathlib import Path
import unittest
from unittest.mock import Mock


def parse(value):
    for fmt in ('%I:%M%p', '%H:%M', '%H:%M:%S'):
        try:
            t = datetime.datetime.strptime(str(value).lower(), fmt)
            return t.hour * 60 + t.minute
        except ValueError:
            pass
    return None


class RoleTransitionTests(unittest.TestCase):
    def run_case(self, rows, new='值班', now='10:15', cutoff=None):
        tree = ast.parse(Path(__file__).with_name('attendance_service.py').read_text(encoding='utf-8-sig'))
        fn = next(n for n in tree.body if isinstance(n, ast.FunctionDef) and n.name == '_close_previous_roles')
        close = Mock()
        cur = Mock()
        cur.fetchall.return_value = rows
        ns = dict(malaysia_now=lambda: datetime.datetime.strptime(now, '%H:%M'),
                  now_date_str=lambda: '2026-11-30', time_to_minutes=parse,
                  _role_cutoff_minutes=Mock(return_value=cutoff), _close_attendance_row=close)
        exec(compile(ast.Module(body=[fn], type_ignores=[]), '<transition>', 'exec'), ns)
        ns[fn.name](cur, 'TEST', new)
        self.assertEqual(cur.execute.call_args.args[1], ('2026-11-30', 'TEST'))
        return [c.args[1:] for c in close.call_args_list]

    def test_boundaries(self):
        for start, expected in [('10:01am', 0), ('10:00am', 0), ('9:59am', 1), ('10:15am', 0)]:
            with self.subTest(start=start):
                self.assertEqual(len(self.run_case([dict(role='供花', start_time=start)])), expected)

    def test_reverse(self):
        self.assertFalse(self.run_case([dict(role='值班', start_time='10:00am')], new='供花'))

    def test_reverse_late(self):
        self.assertEqual(len(self.run_case([dict(role='值班', start_time='09:59')], new='供花')), 1)

    def test_supply_exception_both_directions(self):
        for old, new in [('值班', '供台'), ('供台', '值班')]:
            self.assertFalse(self.run_case([dict(role=old, start_time='07:00')], new=new))

    def test_three_roles_individual_intervals(self):
        old = dict(role='供花', start_time='09:59')
        recent = dict(role='供果', start_time='10:05')
        self.assertEqual([c[0] for c in self.run_case([old, recent])], [old])

    def test_three_roles_all_recent(self):
        self.assertFalse(self.run_case([dict(role='供花', start_time='10:00'), dict(role='供果', start_time='10:10')]))

    def test_invalid_or_future_time_old_behavior(self):
        for start in (None, 'invalid', '10:16'):
            self.assertEqual(len(self.run_case([dict(role='供花', start_time=start)])), 1)

    def test_old_cutoff_preserved(self):
        self.assertEqual(self.run_case([dict(role='供花', start_time='07:00')], cutoff=600)[0][1], 600)

    def test_same_role_not_given_exception(self):
        self.assertEqual(len(self.run_case([dict(role='值班', start_time='10:10')])), 1)


if __name__ == '__main__':
    unittest.main()
