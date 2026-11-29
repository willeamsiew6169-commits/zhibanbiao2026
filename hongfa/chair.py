"""Identity-bound, read-only views of the existing Guanyin Hall data."""
from collections import Counter
import re
from datetime import date, datetime, timedelta

from flask import abort, current_app, make_response, request

from .today import TZ


CHAIR_VOLUNTEER_ID = 'CHE-69'
CHAIR_DISPLAY_NAME = 'Alex师兄'


def is_chair(who):
    key = current_app.secret_key
    return bool(key and key not in ('change-this-simple-secret', b'change-this-simple-secret')
                and who and who['id'] == CHAIR_VOLUNTEER_ID)


def duty_identity(row):
    role = row.get('role') or ''
    role = {'整理佛台': '佛台', '设师父供台': '供台', '收师父供台': '供台',
            '膳食组': '膳食'}.get(role, role)
    vid = str(row.get('volunteer_id') or '').strip().upper()
    return (vid, str(row.get('name') or '').strip(), role)


def has_checked_in(assignment, attendance):
    vid, name, role = duty_identity(assignment)
    return any(role == other_role and
               ((vid == other_id) if vid and other_id else bool(name and name == other_name))
               for other_id, other_name, other_role in attendance)


def monthly_blocks(message, today):
    """Reorder the existing monthly report without changing its contents."""
    blocks = []
    intro = []
    for line in (message or '').splitlines():
        match = re.match(r'^\s*(\d{1,2})/(\d{1,2})/(\d{4})(?=\s|$)', line)
        day = None
        if match:
            try:
                d, m, y = map(int, match.groups())
                day = date(y, m, d)
            except ValueError:
                pass
        if day is not None:
            blocks.append((day, [line]))
        elif blocks:
            blocks[-1][1].append(line)
        else:
            intro.append(line)
    return '\n'.join(intro).strip(), [
        (day, '\n'.join(lines).strip(), day == today)
        for day, lines in sorted(blocks, key=lambda block: block[0], reverse=True)
    ]


def register_chair(bp, actor, render):
    def require_chair():
        if not is_chair(actor()):
            abort(403)

    def private_page(body, **kwargs):
        response = make_response(render(body, **kwargs))
        response.headers['Cache-Control'] = 'private, no-store'
        return response

    @bp.get('/chair/attendance')
    def chair_attendance():
        require_chair()
        from attendance_service import load_today_attendance_list
        from schedule.services.assignment_service import load_assigned_places_for_date
        day = datetime.now(TZ).date().isoformat()
        assignments = load_assigned_places_for_date(day)
        signed = load_today_attendance_list()
        attendance_keys = {duty_identity(row) for row in signed}
        missing = [row for row in assignments if not has_checked_in(row, attendance_keys)]
        serving = [row for row in signed if not row.get('end_time')]
        return private_page(ATTENDANCE_VIEW, day=day, assignments=assignments, signed=signed,
                            missing=missing, serving=serving)

    @bp.get('/chair/signups')
    def chair_signups():
        require_chair()
        from schedule.services.schedule_signup_queries import load_admin_signup_details
        from schedule.services.schedule_view_queries import build_month_prebook_message
        today = datetime.now(TZ).date()
        tomorrow = today + timedelta(days=1)
        month_value = request.args.get('month', today.strftime('%Y-%m'))
        try:
            month = date.fromisoformat(month_value + '-01')
        except ValueError:
            abort(400)
        if not 1900 <= month.year <= 9998:
            abort(400)
        days = []
        for day in (today, tomorrow):
            rows = [r for r in load_admin_signup_details(day.isoformat())
                    if r.get('id') is not None and r.get('status') != 'cancelled']
            days.append((day, rows, sorted(Counter(r['role'] or '未注明岗位' for r in rows).items())))
        intro, monthly = monthly_blocks(build_month_prebook_message(month.year, month.month), today)
        return private_page(SIGNUPS_VIEW, days=days, month=month_value,
                            intro=intro, monthly=monthly)


CHAIR_CARD = '''
{% if chair_access %}<section class="card"><h2>分会主席专区</h2>
<a class="btn" href="{{url_for('hongfa.chair_attendance')}}">观音堂实时签到</a>
<a class="btn" href="{{url_for('hongfa.chair_signups')}}">观音堂报名情况</a>
</section>{% endif %}
'''

ATTENDANCE_VIEW = '''
<div class="card"><h2>观音堂实时签到</h2><p>{{day}} · 每 30 秒刷新</p>
<a class="btn" href="{{url_for('hongfa.chair_attendance')}}">刷新</a></div>
<script>setInterval(() => { if (!document.hidden) location.reload() }, 30000)</script>
{% for title, rows in [('今日值班安排',assignments),('今日已签到',signed),('当前服务',serving),('尚未签到',missing)] %}
<div class="card"><h2>{{title}}（{{rows|length}} 条岗位记录）</h2>
{% for r in rows %}<div class="hf-event">{{r.name}} · {{r.role}}
{% if r.assigned_place %} · {{r.assigned_place}}{% endif %}
{% if r.start_time %} · {{r.start_time}}{% if r.end_time %}–{{r.end_time}}{% endif %}{% endif %}</div>
{% else %}<p>暂无记录。</p>{% endfor %}</div>{% endfor %}
'''

SIGNUPS_VIEW = '''
{% for day, rows, counts in days %}
<div class="card"><h2>{{'今日各岗位报名' if loop.first else '明日报名情况'}}</h2><p>{{day}}</p>
{% for role, count in counts %}<p>{{role}} · {{count}} 人</p>{% else %}<p>暂无报名。</p>{% endfor %}
{% if rows %}<details><summary>查看名单</summary>
{% for r in rows %}<p>{{r.name}} · {{r.role}}{% if r.start_time %} · {{r.start_time}}–{{r.end_time or ''}}{% endif %}</p>{% endfor %}
</details>{% endif %}</div>{% endfor %}
<div class="card"><h2>多日报名情况（最新日期在上）</h2>
<form method="get"><label for="chair-month">月份</label><input id="chair-month" name="month" type="month" value="{{month}}" required><button>查看</button></form>
{% if intro %}<div style="white-space:pre-wrap">{{intro}}</div>{% endif %}
{% for day, text, is_today in monthly %}
<div class="hf-agenda" {% if is_today %}style="background:#e1f3e7;border-color:#16854e"{% endif %}>
{% if is_today %}<strong style="color:#17633b">今日</strong>{% endif %}
<div style="white-space:pre-wrap">{{text}}</div></div>
{% else %}{% if not intro %}<p>暂无报名。</p>{% endif %}{% endfor %}</div>
'''
