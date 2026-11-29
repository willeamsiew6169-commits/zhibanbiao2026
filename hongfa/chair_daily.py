from datetime import date, datetime, timedelta
from flask import request, abort, make_response
from .today import TZ

COLORS = {'早班值班':'#e1f3e7','上午值班':'#ffecd7','下午值班':'#fff4c7','卫生':'#e0f3f3','整理佛台':'#eee5fa','设师父供台':'#fce5e9','收师父供台':'#f4e2ef','膳食派餐义工':'#f5e7d8','佛学班老师':'#e2edff','包供果':'#e5f2db','供花':'#f8e4f3','待安排值班':'#eeeeee'}

def cards_for(assignments, signups, attendance):
    actual_roles = {"供花": "供花", "供果": "包供果", "佛学班": "佛学班老师"}
    signed = {(str(r.get("volunteer_id") or "").strip(), r.get("role")): r for r in attendance}
    role_alias = {"整理佛台":"佛台", "设师父供台":"供台", "收师父供台":"供台", "膳食派餐义工":"膳食", "待安排值班":"值班", "早班值班":"值班", "上午值班":"值班", "下午值班":"值班"}
    cards = {}
    def add(role, row, place='', note=''):
        name = str(row.get('name') or '').strip()
        if not name: return
        start, end = row.get('start_time'), row.get('end_time')
        if role not in actual_roles.values():
            # Supply and duty segments are not interchangeable; avoid claiming a
            # specific shift was attended merely from a same-role check-in.
            if role not in ('设师父供台','收师父供台','早班值班','上午值班','下午值班','待安排值班'):
                hit = signed.get((str(row.get('volunteer_id') or '').strip(), role_alias.get(role,role)))
                if hit and row.get('volunteer_id'):
                    note = ('已签退' if hit.get('end_time') else '已签到') + ' · ' + str(hit.get('start_time') or '')
                elif row.get('volunteer_id'):
                    note = (note + ' · ' if note else '') + '未签到'
        entry = (name, str(place or ''), f'{start}～{end}' if start and end else '', note)
        if entry not in cards.setdefault(role, []): cards[role].append(entry)
    for r in assignments:
        role = r.get('role')
        if role == '值班':
            shift = str(r.get('shift_label') or '')
            label = next((v for k,v in [('绿','早班值班'),('橙','上午值班'),('黄','下午值班')] if shift.startswith(k)), '待安排值班')
            add(label,r,r.get('assigned_place'))
        elif role == '卫生': add(role,r,r.get('assigned_place'))

    for r in signups:
        if r.get('status') == 'cancelled': continue
        role = r.get('role')
        if role in ('膳食','膳食组','派餐义工') and r.get('id') is not None: add('膳食派餐义工',r)
        elif role in ('整理佛台','设师父供台','收师父供台'): add(role,r)
        elif role in ('值班','卫生') and not r.get('assignment_places') and not any(a.get('signup_id') == r.get('id') for a in assignments): add('待安排值班' if role=='值班' else role,r,note='已报名，待安排')
    for r in attendance:
        role = actual_roles.get(r.get('role'))
        if role:
            note = '签到：' + str(r.get('start_time') or '—')
            note += ' · 已签退' if r.get('end_time') else ' · 服务中'
            add(role, dict(r, start_time=None, end_time=None), note=note)
    return [(k,COLORS[k],cards[k],len({e[0] for e in cards[k]})) for k in COLORS if cards.get(k)]

def render_daily(render):
    from db import get_conn
    from psycopg2.extras import RealDictCursor
    from schedule.services.assignment_service import load_assigned_places_for_date
    from schedule.services.schedule_signup_queries import load_admin_signup_details
    from schedule.schedule_web import get_fixed_buddha_for_date
    from lunar_rules import get_special_day_info
    today = datetime.now(TZ).date()
    try: day = date.fromisoformat(request.args.get('date',today.isoformat()))
    except ValueError: abort(400)
    if not 1901 <= day.year <= 9998: abort(400)
    ds=day.isoformat()
    with get_conn() as conn:
        assignments=load_assigned_places_for_date(ds,conn=conn)
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute('SELECT is_published FROM schedule_day_flags WHERE flag_date=%s',(ds,))
            published=bool((cur.fetchone() or {}).get('is_published'))
            cur.execute("""SELECT volunteer_id, name, role, start_time, end_time
                           FROM attendance WHERE date=%s AND signin=1
                           ORDER BY id""", (ds,))
            attendance=cur.fetchall()
    info=get_special_day_info(day)
    signups=load_admin_signup_details(ds,fixed_buddha=get_fixed_buddha_for_date(ds),is_published=published,big_day=info.get('template_type') in ('lunar_1_15','buddhist_festival'))
    response=make_response(render(VIEW,day=day,today=today,tomorrow=today+timedelta(days=1),prev=day-timedelta(days=1),nxt=day+timedelta(days=1),cards=cards_for(assignments,signups,attendance),published=published))
    response.headers['Cache-Control']='private, no-store'
    return response

VIEW = """<div class="card"><h2>分会主席专区</h2><div class="hf-menu"><a class="hf-tile hf-blue" href="{{url_for('hongfa.chair_attendance')}}">👥 观音堂实时签到</a><a class="hf-tile hf-purple" href="{{url_for('hongfa.chair_signups')}}">📋 观音堂报名情况</a></div></div>
<div class="card"><h2>每日岗位总览</h2><div class="hf-menu"><a class="btn" href="?date={{today}}">今日</a><a class="btn" href="?date={{tomorrow}}">明日</a></div><form method="get"><input aria-label="选择日期" type="date" name="date" value="{{day}}" required><button>查看日期</button></form><p><a href="?date={{prev}}">◀ 前一天</a>　<b>{{day.strftime('%d/%m/%Y')}}</b>　<a href="?date={{nxt}}">后一天 ▶</a></p><small>{{'已发布排班' if published else '尚未发布：名单可能调整'}} · 仅供查看</small></div>
<style>.chair-grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:12px;align-items:start}.chair-grid .card{margin:0;overflow-wrap:anywhere}.chair-grid p{margin:8px 0}.chair-grid h3{margin:0 0 10px}@media(max-width:600px){.chair-grid{grid-template-columns:1fr}}</style><div class="chair-grid">{% for title,color,rows,count in cards %}<section class="card" style="background:{{color}}"><h3>{{title}}（{{count}}人）</h3>{% for name,place,time,note in rows|sort(attribute='1') %}<p><b>{{name}}</b>{% if place %} · {{place}}{% endif %}{% if time %}<br>{{time}}{% endif %}{% if note %}<br><small>{{note}}</small>{% endif %}</p>{% endfor %}</section>{% else %}<div class="card">当天暂无岗位安排、报名或实际出席记录。</div>{% endfor %}</div><a class="hf-back" href="/hongfa/dashboard">🏠 返回管理首页</a>"""
