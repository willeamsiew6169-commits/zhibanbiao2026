"""Advance reservations, independent of onsite attendance."""
from datetime import datetime
import re
import secrets
import hashlib

from flask import abort, flash, redirect, request, session, url_for
from psycopg2.extras import RealDictCursor

from attendance_service import find_volunteer, verify_pin_for_volunteer
from db import db_query, get_conn
from .today import TZ, load_event_attendance


def volunteer_name(volunteer, fallback):
    return next((str(volunteer[k]).strip() for k in ('中文姓名', '姓名', '名字', 'name')
                 if volunteer.get(k)), fallback)


def authenticated_volunteer():
    branch = request.form.get('branch')
    digits = request.form.get('number', '').strip()
    if branch not in ('CHE', 'STW') or not (1 <= len(digits) <= 6 and digits.isascii() and digits.isdigit()):
        return None
    number = int(digits)
    if not number:
        return None
    vid = str(number) if branch == 'CHE' and 800 <= number <= 899 else f'{branch}-{number}'
    volunteer = find_volunteer(vid)
    if (volunteer and str(volunteer.get('编号', '')).strip().upper() == vid
            and volunteer.get('状态') in ('在册', '', None) and str(volunteer.get('PIN') or '').strip()
            and verify_pin_for_volunteer(volunteer, request.form.get('pin', ''))):
        return {'id': vid, 'name': volunteer_name(volunteer, vid)}
    return None


def guest_identity(name, phone, secret):
    name = str(name or '').strip()
    raw = str(phone or '').strip()
    if not re.fullmatch(r'[+0-9 ()-]{9,30}', raw):
        return None
    digits = ''.join(c for c in raw if c.isascii() and c.isdigit())
    if digits.startswith('0060'):
        digits = '0' + digits[4:]
    elif digits.startswith('60'):
        digits = '0' + digits[2:]
    if not 9 <= len(digits) <= 15 or not 2 <= len(name) <= 100:
        return None
    return {'id': 'g:' + digits, 'name': name, 'guest': True, 'secret': secret}


def guest_hash(person):
    return hashlib.sha256(person['secret'].encode()).hexdigest() if person.get('guest') else None


EVENT_FIELDS = '''
    SELECT e.*, t.name AS team_name, l.name AS location_name, l.maps_url,
        (SELECT COUNT(*) FROM hongfa_registrations r
            WHERE r.event_id=e.id AND r.status='active') AS registrations
    FROM hongfa_events e JOIN hongfa_teams t ON t.id=e.team_id
    LEFT JOIN hongfa_locations l ON l.id=e.location_id
'''
BOOKABLE = "e.event_date>=%s AND e.status='published' AND e.closed_at IS NULL AND e.location_id IS NOT NULL AND t.active"


def reserve(event_id, person):
    with get_conn() as conn, conn.cursor(cursor_factory=RealDictCursor) as cur:
        cur.execute(EVENT_FIELDS + ' WHERE e.id=%s AND ' + BOOKABLE + ' FOR UPDATE OF e',
                    (event_id, datetime.now(TZ).date()))
        event = cur.fetchone()
        if not event or event['event_date'] < datetime.now(TZ).date():
            return '此安排目前无法提前报名，请查看最新活动。'
        cur.execute('''INSERT INTO hongfa_registrations
            (event_id,event_date,team_id,volunteer_id,volunteer_name,team_name,location_name,starts_at,ends_at,guest_owner_hash)
            VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
            ON CONFLICT (volunteer_id,event_date) WHERE status='active' DO NOTHING
            RETURNING id''',
            (event_id, event['event_date'], event['team_id'], person['id'], person['name'], event['team_name'],
             event['location_name'], event['starts_at'], event['ends_at'], guest_hash(person)))
        return '报名成功。' if cur.fetchone() else '您当天已有弘法报名。请先取消该报名，再选择其他活动。'


def register_registrations(bp, actor, render, csrf_token, valid_csrf):
    @bp.route('/register', methods=['GET', 'POST'])
    def registrations():
        person = session.get('hongfa_registration_person')
        if request.method == 'POST':
            if not valid_csrf():
                abort(400)
            action = request.form.get('action')
            if action == 'login':
                person = authenticated_volunteer()
                if person:
                    session['hongfa_registration_person'] = person
                else:
                    session.pop('hongfa_registration_person', None)
                    flash('编号或 PIN 不正确。', 'hongfa_registration')
            elif action == 'guest_login':
                secret = session.get('hongfa_guest_browser_secret') or secrets.token_urlsafe(32)
                person = guest_identity(request.form.get('guest_name'), request.form.get('phone'), secret)
                if person:
                    session['hongfa_guest_browser_secret'] = secret
                    session['hongfa_registration_person'] = person
                else:
                    flash('请输入有效姓名及手机号码。', 'hongfa_registration')
            elif not person:
                abort(403)
            elif action == 'logout':
                session.pop('hongfa_registration_person', None)
            elif action == 'reserve':
                event_id = request.form.get('event_id', type=int)
                if not event_id:
                    abort(400)
                flash(reserve(event_id, person), 'hongfa_registration')
            elif action == 'cancel':
                cancelled = db_query('''UPDATE hongfa_registrations r SET status='cancelled',ended_at=now()
                    FROM hongfa_events e WHERE e.id=r.event_id AND e.closed_at IS NULL
                    AND r.id=%s AND r.volunteer_id=%s AND r.guest_owner_hash IS NOT DISTINCT FROM %s AND r.status='active' AND r.event_date>=%s RETURNING r.id''',
                    (request.form.get('registration_id', type=int), person['id'], guest_hash(person), datetime.now(TZ).date()),
                    fetchone=True)
                flash('已取消报名。' if cancelled else '此报名无法取消。', 'hongfa_registration')
            else:
                abort(400)
            return redirect(url_for('hongfa.registrations'))

        rows, mine = [], []
        today = datetime.now(TZ).date()
        rows = db_query(EVENT_FIELDS + ' WHERE ' + BOOKABLE + ' ORDER BY e.event_date,e.starts_at,t.name',
                        (today,), fetchall=True) or []
        mine = db_query('''SELECT r.*, e.closed_at FROM hongfa_registrations r
            JOIN hongfa_events e ON e.id=r.event_id WHERE r.volunteer_id=%s AND r.guest_owner_hash IS NOT DISTINCT FROM %s
            ORDER BY r.event_date DESC, r.id DESC''', (person['id'], guest_hash(person)), fetchall=True) or [] if person else []
        team_ids = sorted({row['team_id'] for row in rows})
        leaders = db_query('''SELECT team_id,volunteer_id FROM hongfa_roles
            WHERE team_id=ANY(%s) AND role='leader' AND active=true ORDER BY volunteer_id''',
            (team_ids,), fetchall=True) or []
        names = {}
        for leader in leaders:
            vid = leader['volunteer_id']
            if vid not in names:
                names[vid] = volunteer_name(find_volunteer(vid) or {}, vid)
        by_team = {}
        for leader in leaders:
            by_team.setdefault(leader['team_id'], []).append(names[leader['volunteer_id']])
        for row in rows:
            row['leaders'] = '、'.join(by_team.get(row['team_id'], ())) or '待定'
        return render(PUBLIC_PAGE, person=person, rows=rows, mine=mine, today=today, labels=LABELS,
                      booked={r['event_date'] for r in mine if r['status']=='active'}, csrf=csrf_token())

    def require_actor():
        who = actor()
        if not who:
            abort(403)
        return who

    @bp.get('/registrations')
    def registration_overview():
        who = require_actor()
        events = db_query(EVENT_FIELDS + ''' WHERE
            ((%s OR e.team_id=ANY(%s)) AND e.event_date >= %s)
            OR EXISTS (SELECT 1 FROM hongfa_registrations r WHERE r.event_id=e.id AND (%s OR r.team_id=ANY(%s)))
            ORDER BY e.event_date DESC, t.name''',
            (who['secretary'], who['team_ids'], datetime.now(TZ).date(),
             who['secretary'], who['team_ids']), fetchall=True) or []
        return render('''<div class="card"><h2>弘法报名名单</h2>
            {% for e in events %}<p><a href="{{url_for('hongfa.registration_roster',event_id=e.id)}}">
            {{e.event_date}} · {{e.team_name}} · {{e.location_name or '休息'}} · 报名 {{e.registrations}} 人</a></p>
            {% else %}<p>暂无安排。</p>{% endfor %}</div>''', events=events)

    @bp.get('/registrations/<int:event_id>')
    def registration_roster(event_id):
        who = require_actor()
        event = db_query('''SELECT e.team_id, EXISTS (SELECT 1 FROM hongfa_registrations r
            WHERE r.event_id=e.id AND r.team_id=ANY(%s)) AS has_group_history
            FROM hongfa_events e WHERE e.id=%s''', (who['team_ids'], event_id), fetchone=True)
        if not event:
            abort(404)
        can_read_attendance = who['secretary'] or event['team_id'] in who['team_ids']
        if not can_read_attendance and not event['has_group_history']:
            abort(403)
        rows = db_query('''SELECT * FROM hongfa_registrations WHERE event_id=%s
            AND (%s OR team_id=ANY(%s)) ORDER BY created_at,id''',
            (event_id, who['secretary'], who['team_ids']), fetchall=True) or []
        attendance=load_event_attendance(event_id) if can_read_attendance else None
        for a in attendance or []:
            vid=a.get('volunteer_id')
            a['display_name']=volunteer_name(find_volunteer(vid) or {},vid) if vid else a['guest_name']
        return render('''<div class="card"><h2>报名及出席名单</h2>
            <h3>报名记录</h3>
            {% for r in rows %}<div class="hf-event">{{r.volunteer_name}} · {{"助缘佛友" if r.volunteer_id.startswith("g:") else r.volunteer_id}} ·
            {{r.event_date}} · {{r.team_name}} · {{r.location_name}} ·
            {{labels[r.status]}}</div>{% else %}<p>暂无报名。</p>{% endfor %}</div>
            {% if attendance is not none %}<div class="card"><h2>实际出席（{{attendance|length}} 人）</h2>
            {% for a in attendance %}<div class="hf-event">{{a.display_name}}{% if not a.volunteer_id %}（助缘佛友）{% endif %} ·
            {{'已签退 · ' ~ a.hours ~ ' 小时' if a.check_out_at else '已签到'}}</div>
            {% else %}<p>暂无签到。</p>{% endfor %}
            <a class="btn" href="{{url_for('hongfa.event_attendance',event_id=event_id)}}">查看出席明细</a></div>{% endif %}''',
            rows=rows, attendance=attendance,
            event_id=event_id, labels=LABELS)


LABELS = {'active': '已报名', 'cancelled': '本人已取消', 'changed': '安排有变，报名已失效'}
PUBLIC_PAGE = '''
<div class="card"><h2>弘法提前报名</h2>
{% for message in get_flashed_messages(category_filter=['hongfa_registration']) %}<p role="status">{{message}}</p>{% endfor %}
{% if not person %}
<form method="post">
  <input type="hidden" name="csrf_token" value="{{csrf}}">
  <label for="hf-register-number">义工编号</label>
  <div class="hf-id-row">
    <input type="hidden" name="branch" id="hf-register-branch" value="CHE">
    <button type="button" class="hf-branch-toggle che" aria-label="切换 CHE 或 STW"
      onclick="const f=document.getElementById('hf-register-branch');f.value=f.value==='CHE'?'STW':'CHE';this.textContent=f.value;this.className='hf-branch-toggle '+f.value.toLowerCase()">CHE</button>
    <input id="hf-register-number" name="number" inputmode="numeric" pattern="[0-9]+" maxlength="6" required>
  </div>
  <label for="hf-register-pin">PIN</label>
  <input id="hf-register-pin" name="pin" type="password" autocomplete="current-password" required>
  <button name="action" value="login">义工登录</button>
</form><hr><h3>助缘佛友报名（无需编号）</h3>
<form method="post"><input type="hidden" name="csrf_token" value="{{csrf}}">
<label>姓名<input name="guest_name" maxlength="100" required></label>
<label>手机号码<input name="phone" type="tel" maxlength="30" required></label>
<p>请使用本人手机号码。取消报名须使用原报名浏览器，请勿清除网站资料。</p>
<button name="action" value="guest_login">助缘佛友报名</button></form>
{% else %}
<p>{{person.name}} · {{"助缘佛友" if person.guest else person.id}}</p>
<p>无需提前报名也可到现场扫码签到。</p>
<form method="post"><input type="hidden" name="csrf_token" value="{{csrf}}"><button name="action" value="logout">退出报名账号</button></form>
</div><div class="card"><h2>我的报名</h2>
{% for r in mine %}
<div class="hf-event">{{r.event_date}} · {{r.team_name}} · {{r.location_name}} · {{labels[r.status]}}
  {% if r.status=='active' and r.event_date>=today and not r.closed_at %}
  <form method="post" onsubmit="return confirm('确认取消这次报名？')">
    <input type="hidden" name="csrf_token" value="{{csrf}}">
    <input type="hidden" name="registration_id" value="{{r.id}}">
    <button name="action" value="cancel">取消报名</button>
  </form>{% endif %}
</div>{% else %}<p>暂无报名。</p>{% endfor %}
{% endif %}</div><div class="card"><h2>可报名弘法安排</h2>
{% for e in rows %}
<div class="hf-event">
  <b>{{e.event_date}} · {{e.team_name}}</b>
  <div>负责人 {{e.leaders}}</div>
  <div>{{e.location_name}} {% if e.maps_url and e.maps_url.lower().startswith('https://') %}<a href="{{e.maps_url}}" target="_blank" rel="noopener noreferrer">查看地图</a>{% endif %}</div>
  <div>{{(e.starts_at|string)[:5]}}–{{(e.ends_at|string)[:5]}} · 已报名 {{e.registrations}} 人</div>
  {% if not person %}<p>请先在上方选择报名身份。</p>{% elif e.event_date not in booked %}
  <form method="post">
    <input type="hidden" name="csrf_token" value="{{csrf}}">
    <input type="hidden" name="event_id" value="{{e.id}}">
    <button name="action" value="reserve">报名</button>
  </form>{% else %}<p>您当天已有报名</p>{% endif %}
</div>{% else %}<p>暂无开放报名的活动。</p>{% endfor %}
</div>
'''
