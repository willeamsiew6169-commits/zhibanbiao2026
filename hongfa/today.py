"""Shared eligibility and the management homepage's daily summary."""
import os
from urllib.parse import urlsplit
from zoneinfo import ZoneInfo

from flask import url_for

from db import db_query


TZ = ZoneInfo('Asia/Kuala_Lumpur')


def registration_notice():
    # Never derive a shareable URL from the local request host.
    base = (os.getenv('HONGFA_PUBLIC_BASE_URL') or os.getenv('RENDER_EXTERNAL_URL') or 'https://gyt-checkin-sg.onrender.com').strip().rstrip('/')
    try:
        parsed = urlsplit(base)
        host = parsed.hostname or ''
        valid = (parsed.scheme == 'https' and host and '.' in host
                 and not parsed.username and not parsed.password
                 and parsed.port in (None, 443) and not parsed.path
                 and not parsed.query and not parsed.fragment
                 and not host.endswith(('.local', '.localhost'))
                 and not host.replace('.', '').isdigit())
    except ValueError:
        valid = False
    if not valid:
        return ''
    link = base + url_for('hongfa.registrations')
    return '\n'.join([
        '🙏 感恩师兄们发心弘法！', '', '🌸 弘法活动开放报名', '',
        '请发心参加弘法的师兄提前报名，以方便负责人做好安排。', '',
        '📱 弘法报名链接：', link, '', '报名步骤：',
        '① 输入义工编号及 PIN', '② 选择弘法日期及组别', '③ 确认报名', '',
        '感恩师兄们的发心付出！🙏'])


def checkin_status(event, today):
    if event['event_date'] != today:
        return '活动当天才开放签到。'
    if event['closed_at'] or event['status'] == 'completed':
        return '弘法活动已结束。'
    if event['status'] == 'off' or (event['status'] == 'published' and not event['location_id']):
        return '今日休息。'
    if event['status'] != 'published':
        return {'draft': '安排尚未发布。', 'rejected': '安排已退回，尚未发布。',
                'cancelled': '弘法活动已取消。'}.get(event['status'], '安排尚未发布。')
    return ''


def load_today(who, today):
    return db_query('''SELECT e.*, t.name AS team_name, l.name AS location_name,
        (SELECT COUNT(*) FROM hongfa_registrations r
            WHERE r.event_id=e.id AND r.status='active') AS registrations,
        (SELECT COUNT(*) FROM hongfa_attendance a WHERE a.event_id=e.id) AS attendees,
        own.check_in_at, own.check_out_at
        FROM hongfa_events e JOIN hongfa_teams t ON t.id=e.team_id
        LEFT JOIN hongfa_locations l ON l.id=e.location_id
        LEFT JOIN hongfa_attendance own ON own.event_id=e.id AND own.person_key=%s
        WHERE e.event_date=%s AND (%s OR e.team_id=ANY(%s)) ORDER BY t.id''',
        ('v:'+who['id'].upper(), today, who['secretary'], who['team_ids']),
        fetchall=True) or []


def load_event_attendance(event_id):
    return db_query('''SELECT volunteer_id,guest_name,guest_phone,check_in_at,check_out_at,checkout_method,
        ROUND(EXTRACT(EPOCH FROM (COALESCE(check_out_at,now())-check_in_at))/3600.0,2) AS hours,
        (SELECT operator_id FROM hongfa_checkin_audit h WHERE h.attendance_id=hongfa_attendance.id) AS checkin_operator
        FROM hongfa_attendance WHERE event_id=%s ORDER BY check_in_at''', (event_id,), fetchall=True) or []


TODAY_CARD = '''
<section class="card"><h2>今日弘法</h2>
{% for e in today_events %}
<div class="hf-event">
  <b>{{e.team_name}}</b> · {{e.location_name or '休息 / Off'}}
  {% if e.starts_at and e.ends_at %}<div>{{(e.starts_at|string)[:5]}}–{{(e.ends_at|string)[:5]}}</div>{% endif %}
  <div>{{e.status_message or '已发布 · 签到开放'}}</div>
  <div>报名 {{e.registrations}} 人 · 已签到 {{e.attendees}} 人</div>
  {% if not e.status_message and e.team_id in who.team_ids %}
  <form method="post" action="{{url_for('hongfa.event_code',event_id=e.id)}}"><input type="hidden" name="csrf_token" value="{{csrf}}"><button class="btn">今日签到二维码</button></form>
  {% else %}<button disabled style="background:#e3e9e5;color:#40564a;cursor:default">今日签到二维码</button>
  <small>{{e.status_message or '仅本组授权人员可展示。'}}</small>{% endif %}
  <a class="btn" style="background:#246b9b" href="{{url_for('hongfa.registration_roster',event_id=e.id)}}">报名及出席名单</a>
  {% if not e.status_message and e.team_id in who.team_ids %}
  <form method="post" action="{{url_for('hongfa.close_event',event_id=e.id)}}"
    onsubmit="return confirm('确定结束弘法？未签退人员将以当前实际时间签退。')">
    <input type="hidden" name="csrf_token" value="{{csrf}}"><button style="background:#ad3434">结束弘法</button>
  </form>{% endif %}
</div>
{% else %}<p>今日暂无安排。</p>
<button disabled style="background:#e3e9e5;color:#40564a;cursor:default">今日签到二维码</button>
<small>暂未开放。</small>{% endfor %}
{% for message in get_flashed_messages(category_filter=['hongfa_today']) %}<p role="status">{{message}}</p>{% endfor %}
</section>
'''
