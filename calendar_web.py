"""年度日历领取与库存；不改动原有签到和报表数据。"""
from datetime import datetime
import uuid
from flask import Blueprint, request, redirect, render_template_string, jsonify, session
from psycopg2.extras import RealDictCursor
from db import get_conn, db_query
from utils import MY_TZ
from attendance_service import find_volunteer, verify_pin_for_volunteer

calendar_bp = Blueprint('calendar', __name__)


def _year(cur):
    cur.execute('SELECT year,initial_stock,is_open FROM calendar_campaigns WHERE is_open=true ORDER BY year DESC LIMIT 1')
    return cur.fetchone()


def _stock(cur, year, initial):
    cur.execute('SELECT COALESCE(SUM(quantity),0) AS delta FROM calendar_movements WHERE year=%s', (year,))
    return int(initial) + int(cur.fetchone()['delta'])


def _identity(number):
    volunteer = find_volunteer(str(number or '').strip())
    if not volunteer or volunteer.get('状态') not in ('在册', '', None):
        return None
    return volunteer


def _admin():
    return session.get('calendar_admin') is True


def _reply(ok, msg, **extra):
    return jsonify(ok=ok, message=msg, **extra), (200 if ok else 400)


@calendar_bp.route('/calendar')
def home():
    with get_conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            campaign = _year(cur)
            stock = _stock(cur, campaign['year'], campaign['initial_stock']) if campaign else 0
    return render_template_string(PAGE, campaign=campaign, stock=stock, admin=_admin())


@calendar_bp.route('/calendar/lookup', methods=['POST'])
def lookup():
    number = request.form.get('number', '')
    pin = request.form.get('pin', '')
    v = _identity(number)
    if not v or not verify_pin_for_volunteer(v, pin):
        return _reply(False, '编号或 PIN 不正确。')
    with get_conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            c = _year(cur)
            if not c:
                return _reply(False, '目前没有开放日历领取。')
            cur.execute('SELECT status FROM calendar_personal WHERE year=%s AND volunteer_id=%s', (c['year'], v['编号']))
            r = cur.fetchone()
            return _reply(True, '查询成功', name=v['姓名'], status=r['status'] if r else '', year=c['year'], stock=_stock(cur, c['year'], c['initial_stock']))


@calendar_bp.route('/calendar/personal', methods=['POST'])
def personal():
    v = _identity(request.form.get('number'))
    if not v or not verify_pin_for_volunteer(v, request.form.get('pin', '')):
        return _reply(False, '编号或 PIN 不正确。')
    status = request.form.get('status')
    if status != 'claimed':
        return _reply(False, '状态无效。')
    with get_conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute('SELECT * FROM calendar_campaigns WHERE is_open=true ORDER BY year DESC LIMIT 1 FOR UPDATE')
            c = cur.fetchone()
            if not c:
                return _reply(False, '领取已关闭。')
            cur.execute('SELECT status FROM calendar_personal WHERE year=%s AND volunteer_id=%s', (c['year'], v['编号']))
            if cur.fetchone():
                return _reply(False, '今年已经登记过，无需重复登记。', stock=_stock(cur, c['year'], c['initial_stock']))
            if _stock(cur, c['year'], c['initial_stock']) < 1:
                return _reply(False, '日历库存不足。', stock=0)
            cur.execute('INSERT INTO calendar_personal(year,volunteer_id,volunteer_name,status) VALUES (%s,%s,%s,%s)', (c['year'], v['编号'], v['姓名'], status))
            cur.execute("INSERT INTO calendar_movements(year,kind,quantity,volunteer_id,volunteer_name) VALUES (%s,'personal',-1,%s,%s)", (c['year'], v['编号'], v['姓名']))
            remaining = _stock(cur, c['year'], c['initial_stock'])
    return _reply(True, '已登记领取1本。', name=v['姓名'], stock=remaining, year=c['year'])


@calendar_bp.route('/calendar/friend', methods=['POST'])
def friend():
    v = _identity(request.form.get('number'))
    if not v or not verify_pin_for_volunteer(v, request.form.get('pin', '')):
        return _reply(False, '编号或 PIN 不正确。')
    qty = request.form.get('quantity', type=int)
    year = request.form.get('year', type=int)
    try:
        token = str(uuid.UUID(request.form.get('token', '')))
    except (ValueError, AttributeError):
        return _reply(False, '登记编号无效。')
    if qty is None or qty < 1 or year is None:
        return _reply(False, '数量或年度无效。')
    note = '义工代佛友领取:' + token
    with get_conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute('SELECT * FROM calendar_campaigns WHERE year=%s FOR UPDATE', (year,))
            c = cur.fetchone()
            if not c:
                return _reply(False, '年度不存在。')
            cur.execute("SELECT quantity FROM calendar_movements WHERE year=%s AND kind='friend' AND volunteer_id=%s AND note=%s", (year, v['编号'], note))
            previous = cur.fetchone()
            if previous:
                if previous['quantity'] != -qty:
                    return _reply(False, '登记编号已使用，数量不一致。')
                return _reply(True, '已登记。', name=v['姓名'], quantity=qty, stock=_stock(cur, year, c['initial_stock']))
            if not c['is_open']:
                return _reply(False, '领取已关闭。')
            remaining = _stock(cur, year, c['initial_stock'])
            if remaining < qty:
                return _reply(False, '日历库存不足。', stock=remaining)
            cur.execute("INSERT INTO calendar_movements(year,kind,quantity,volunteer_id,volunteer_name,note) VALUES (%s,'friend',%s,%s,%s,%s)", (year,-qty,v['编号'],v['姓名'],note))
            remaining = _stock(cur, year, c['initial_stock'])
    return _reply(True, '已登记佛友领取。', name=v['姓名'], quantity=qty, stock=remaining)


@calendar_bp.route('/calendar/admin/quick-toggle', methods=['POST'])
def quick_toggle():
    """仅管理员工具使用：按年度切换日历领取开放状态。"""
    from admin_web import ADMIN_PIN
    from flask import url_for, flash
    pin = (request.form.get('admin_pin') or '').strip()
    if pin != ADMIN_PIN:
        return '无权限', 403
    year = request.form.get('year', type=int)
    if year is None:
        return '年度无效', 400
    with get_conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute('SELECT year,is_open FROM calendar_campaigns WHERE year=%s FOR UPDATE', (year,))
            campaign = cur.fetchone()
            if not campaign:
                return '年度不存在', 404
            if not campaign['is_open']:
                cur.execute('UPDATE calendar_campaigns SET is_open=false')
            cur.execute('UPDATE calendar_campaigns SET is_open=%s WHERE year=%s',
                        (not campaign['is_open'], year))
    flash('日历领取开关已更新。', 'ok')
    return redirect(url_for('admin.admin_report', pin=pin))


@calendar_bp.route('/calendar/admin-login', methods=['POST'])
def admin_login():
    from admin_web import ADMIN_PIN
    if request.form.get('admin_pin', '') != ADMIN_PIN:
        return redirect('/calendar?error=pin')
    session['calendar_admin'] = True
    return redirect('/calendar/admin')


@calendar_bp.route('/calendar/admin')
def admin_page():
    if not _admin():
        return redirect('/calendar')
    with get_conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute('SELECT * FROM calendar_campaigns ORDER BY year DESC')
            years = cur.fetchall()
            selected = request.args.get('year', type=int) or (years[0]['year'] if years else None)
            c = next((r for r in years if r['year'] == selected), None)
            stock = _stock(cur, selected, c['initial_stock']) if c else 0
            records = []
            moves = []
            if c:
                cur.execute('SELECT volunteer_id,volunteer_name,status,updated_at FROM calendar_personal WHERE year=%s ORDER BY volunteer_name', (selected,))
                records = cur.fetchall()
                cur.execute('SELECT kind,quantity,volunteer_name,note,created_at FROM calendar_movements WHERE year=%s ORDER BY id DESC LIMIT 100', (selected,))
                moves = cur.fetchall()
    volunteers = db_query("SELECT id,name FROM volunteers WHERE status='在册' ORDER BY name", fetchall=True) or []
    claimed = {r['volunteer_id'] for r in records if r['status'] == 'claimed'}
    pending = [v for v in volunteers if v['id'] not in claimed]
    return render_template_string(ADMIN, years=years, campaign=c, selected=selected, stock=stock,
                                  records=records, moves=moves, pending=pending, tz=MY_TZ)


@calendar_bp.route('/calendar/admin/action', methods=['POST'])
def action():
    if not _admin():
        return '无权限', 403
    op = request.form.get('op', '')
    year = request.form.get('year', type=int)
    qty = request.form.get('quantity', type=int)
    note = request.form.get('note', '').strip()[:200]
    with get_conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            if op == 'new':
                if not year or year < 2026 or year > 2200 or qty is None or qty < 0:
                    return '年度或库存数量不正确', 400
                cur.execute('SELECT 1 FROM calendar_campaigns WHERE year=%s', (year,))
                if cur.fetchone():
                    return '该年度已存在', 400
                cur.execute('UPDATE calendar_campaigns SET is_open=false')
                cur.execute('INSERT INTO calendar_campaigns(year,initial_stock,is_open) VALUES (%s,%s,true)', (year,qty))
            else:
                cur.execute('SELECT * FROM calendar_campaigns WHERE year=%s FOR UPDATE', (year,))
                c = cur.fetchone()
                if not c:
                    return '年度不存在', 404
                if op == 'toggle':
                    if not c['is_open']:
                        cur.execute('UPDATE calendar_campaigns SET is_open=false')
                    cur.execute('UPDATE calendar_campaigns SET is_open=%s WHERE year=%s', (not c['is_open'],year))
                elif op in ('restock','friend','outreach','return'):
                    if not c['is_open']:
                        return '该年度已关闭', 400
                    if qty is None or qty <= 0:
                        return '数量必须大于0', 400
                    vid = request.form.get('number','').strip()
                    v = _identity(vid) if op in ('outreach','return') else None
                    if op in ('outreach','return') and not v:
                        return '弘法领出或归还必须输入有效义工编号', 400
                    if op == 'return':
                        cur.execute("SELECT COALESCE(-SUM(quantity),0) AS issued FROM calendar_movements WHERE year=%s AND volunteer_id=%s AND kind IN ('outreach','return')", (year,v['编号']))
                        if qty > int(cur.fetchone()['issued']):
                            return '归还数量超过该义工尚未归还的领出数量', 400
                    delta = qty if op in ('restock','return') else -qty
                    if delta < 0 and _stock(cur,year,c['initial_stock']) < qty:
                        return '库存不足', 400
                    cur.execute('INSERT INTO calendar_movements(year,kind,quantity,volunteer_id,volunteer_name,note) VALUES (%s,%s,%s,%s,%s,%s)', (year,op,delta,v['编号'] if v else None,v['姓名'] if v else None,note))
                elif op == 'reset':
                    vid = request.form.get('number','').strip()
                    cur.execute('SELECT status FROM calendar_personal WHERE year=%s AND volunteer_id=%s', (year,vid))
                    r = cur.fetchone()
                    if not r:
                        return '找不到登记', 404
                    if r['status'] == 'claimed':
                        cur.execute("INSERT INTO calendar_movements(year,kind,quantity,volunteer_id,note) VALUES (%s,'correction',1,%s,'负责人撤销个人领取')", (year,vid))
                    cur.execute('DELETE FROM calendar_personal WHERE year=%s AND volunteer_id=%s', (year,vid))
                else:
                    return '操作无效', 400
    return redirect('/calendar/admin?year='+str(year))


PAGE = r'''<!doctype html><html lang="zh"><meta name="viewport" content="width=device-width,initial-scale=1"><meta charset="utf-8"><title>日历领取</title>
<style>body{font-family:Arial,"Microsoft YaHei",sans-serif;background:#fff7f9;color:#253b2e;margin:0;padding:14px}.card{max-width:650px;margin:16px auto;background:white;border-radius:18px;padding:22px;box-shadow:0 3px 14px #0001}h1{font-size:25px}input,button{font-size:19px;padding:13px;border-radius:10px;border:1px solid #ccd6cd;box-sizing:border-box}input{width:100%;margin:7px 0 13px}button{background:#269651;color:white;border:0;font-weight:bold;cursor:pointer}button:disabled{opacity:.55;cursor:default}.row{display:flex;gap:10px;align-items:center}.muted{color:#68766b}a{color:#176a41}.top{display:flex;justify-content:space-between;align-items:center;gap:8px}.small{font-size:14px;padding:8px 12px;background:#7952b3}#number{background:#eaf7ef;min-width:0;flex:1}#pin{background:#edf4ff}#branch{flex:0 0 72px}#choices button{width:100%;min-height:54px}#message{white-space:pre-line;line-height:1.6;font-weight:bold} [hidden]{display:none!important}dialog{border:2px solid #269651;border-radius:18px;padding:24px;width:min(360px,85vw);box-sizing:border-box;text-align:center}dialog::backdrop{background:#0007}dialog button{width:100%}#receipt{white-space:pre-line;line-height:1.8}.stock-box{text-align:center;background:#f1eafa;border-radius:14px;padding:14px;color:#56358a;font-size:22px;font-weight:bold}.stock-box b{font-size:44px}.stock-box.low{background:#fff1dc;color:#985000}.stock-box.empty{background:#ffe7e7;color:#a51d25}#friendOpen,#friendConfirm{background:#245eb5;margin-top:10px}#friendPanel{margin-top:12px;padding:12px;background:#edf4ff;border-radius:12px}#friendPanel .row button{width:52px;flex:none}#qty{width:100%;text-align:center;font-size:26px;margin:0}#friendCancel{background:#657080;margin-top:8px}</style>
<div class="card"><div class="top"><a href="/">← 返回签到首页</a><button class="small" type="button" onclick="document.getElementById('adminBox').hidden=!document.getElementById('adminBox').hidden">🔐 负责人</button></div>
<div id="adminBox" {% if not request.args.get('error') %}hidden{% endif %}><form method="post" action="/calendar/admin-login"><input type="password" name="admin_pin" placeholder="管理员 PIN" required><button>进入管理</button></form>{% if request.args.get('error') %}<p role="alert">管理员 PIN 不正确</p>{% endif %}</div>
<h1>📅 {{ campaign.year if campaign else '' }}年日历领取</h1>
{% if campaign %}<div id="stockBox" class="stock-box {{'empty' if stock<=0 else 'low' if stock<10 else ''}}">📦 目前剩余<br><b id="stock">{{stock}}</b> 本</div><p class="muted">请先从柜台领取日历，再完成登记。登记不影响签到。</p>
<label for="number">分会 / 编号</label><div class="row"><button id="branch" type="button">CHE</button><input id="number" inputmode="numeric" autocomplete="off" placeholder="只输入数字，例如208"></div>
<label for="pin">义工 PIN</label><input id="pin" type="password" inputmode="numeric" autocomplete="off" placeholder="输入义工 PIN"><p id="message" role="status" aria-live="polite"></p><div id="choices" hidden><button id="claim" type="button">✅ 本人领取1本</button><button id="friendOpen" type="button">帮佛友登记领取</button><div id="friendPanel" hidden><h2>佛友领取日历</h2><label for="qty">领取数量</label><div class="row"><button id="minus" type="button">−</button><input id="qty" type="number" min="1" step="1" value="1"><button id="plus" type="button">＋</button></div><button id="friendConfirm" type="button">确认领取</button><button id="friendCancel" type="button">取消</button></div></div><button id="retry" type="button" hidden>重新核实领取状态</button>
<dialog id="success"><h2>✅ 日历领取成功</h2><p id="receipt"></p><button id="done" type="button">完成</button></dialog>
<script>
const el=id=>document.getElementById(id);let branch='CHE',timer,seq=0,verified='',busy=false,year=0,pendingFriend=null;
const key=()=>JSON.stringify([branch,el('number').value.trim(),el('pin').value]);
function data(){const f=new FormData();f.set('number',branch+'-'+el('number').value.trim());f.set('pin',el('pin').value);return f}
function stock(x){if(Number.isInteger(x.stock)){el('stock').textContent=x.stock;el('stockBox').classList.toggle('low',x.stock>0&&x.stock<10);el('stockBox').classList.toggle('empty',x.stock<=0);el('qty').max=x.stock;}}
async function post(url,f){const controller=new AbortController();const t=setTimeout(()=>controller.abort(),20000);try{const r=await fetch(url,{method:'POST',body:f,cache:'no-store',signal:controller.signal});return await r.json();}finally{clearTimeout(t)}}
function changed(){clearTimeout(timer);seq++;verified='';el('choices').hidden=true;el('friendPanel').hidden=true;el('qty').value=1;el('retry').hidden=true;el('message').textContent='';if(!busy&&/^\d+$/.test(el('number').value.trim())&&el('pin').value.trim().length>=4)timer=setTimeout(lookup,450);}
async function lookup(){if(busy)return;clearTimeout(timer);const n=++seq,k=key();verified='';el('choices').hidden=true;el('retry').hidden=true;el('message').textContent='正在验证…';try{const x=await post('/calendar/lookup',data());if(n!==seq||k!==key())return;stock(x);el('message').textContent=x.ok?'👤 '+x.name+'　'+(x.status?'✅ 已领取':x.stock<1?'日历库存不足':'尚未领取'):x.message;if(x.ok&&x.stock>0){year=x.year;verified=k;el('claim').hidden=!!x.status;el('choices').hidden=false;}}catch(e){if(n===seq){el('message').textContent='查询失败，请重新核实。';el('retry').hidden=false;}}}
el('branch').onclick=()=>{branch=branch==='CHE'?'STW':'CHE';el('branch').textContent=branch;el('branch').style.background=branch==='CHE'?'#269651':'#d9534f';changed()};el('number').oninput=changed;el('pin').oninput=changed;el('retry').onclick=lookup;
function lock(v){busy=v;for(const id of ['number','pin','branch','claim','retry','friendOpen','friendConfirm','friendCancel','qty','minus','plus'])el(id).disabled=v;}
el('claim').onclick=async()=>{if(busy||verified!==key())return;const f=data();f.set('status','claimed');lock(true);verified='';el('choices').hidden=true;el('message').textContent='正在登记，请稍候…';try{const x=await post('/calendar/personal',f);stock(x);if(x.ok){el('message').textContent='✅ 领取成功，无需重复登记。';el('receipt').textContent='姓名：'+x.name+'\n领取数量：1本\n当前剩余：'+x.stock+'本';el('success').showModal();}else{el('message').textContent=x.message;el('retry').hidden=false;lock(false);}}catch(e){el('message').textContent='登记结果未确认，请先核实领取状态，不要重复登记。';el('retry').hidden=false;lock(false);}};
el('friendOpen').onclick=()=>{if(!busy&&verified===key()){el('qty').value=1;el('friendPanel').hidden=false;}};
el('friendCancel').onclick=()=>{el('friendPanel').hidden=true;};
el('minus').onclick=()=>{el('qty').value=Math.max(1,Number(el('qty').value)-1);};
el('plus').onclick=()=>{el('qty').value=Math.min(Number(el('stock').textContent),Number(el('qty').value)+1);};
function token(){const a=new Uint8Array(16);crypto.getRandomValues(a);a[6]=(a[6]&15)|64;a[8]=(a[8]&63)|128;const h=Array.from(a,b=>b.toString(16).padStart(2,'0')).join('');return h.slice(0,8)+'-'+h.slice(8,12)+'-'+h.slice(12,16)+'-'+h.slice(16,20)+'-'+h.slice(20);}
async function sendFriend(){if(!pendingFriend)return;lock(true);el('retry').hidden=true;el('message').textContent='正在登记，请稍候…';try{const x=await post('/calendar/friend',pendingFriend);stock(x);pendingFriend=null;el('retry').textContent='重新核实领取状态';el('retry').onclick=lookup;if(x.ok){el('choices').hidden=true;el('message').textContent='✅ 佛友领取登记成功';el('receipt').textContent='经手义工：'+x.name+'\n佛友领取：'+x.quantity+'本\n当前剩余：'+x.stock+'本';el('success').showModal();}else{lock(false);el('choices').hidden=true;el('message').textContent=x.message;el('retry').hidden=false;}}catch(e){el('message').textContent='登记结果未确认，请核实本次登记，不要重新发放。';el('retry').textContent='核实本次佛友登记';el('retry').onclick=sendFriend;el('retry').disabled=false;el('retry').hidden=false;}}
el('friendConfirm').onclick=()=>{if(busy||verified!==key())return;const qty=Number(el('qty').value);if(!Number.isInteger(qty)||qty<1||qty>Number(el('stock').textContent)){el('message').textContent='请输入有效领取数量。';return;}pendingFriend=data();pendingFriend.set('quantity',qty);pendingFriend.set('year',year);pendingFriend.set('token',token());sendFriend();};
el('success').addEventListener('cancel',e=>e.preventDefault());el('done').onclick=()=>{el('success').close();el('number').value='';el('pin').value='';lock(false);changed();};
</script>{% else %}<p>目前未开放日历领取。</p>{% endif %}</div></html>'''

ADMIN = '''<!doctype html><html lang="zh"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>日历管理</title><style>body{font-family:Arial,"Microsoft YaHei",sans-serif;background:#f4f7f3;margin:0;padding:16px;color:#25372a}main{max-width:1000px;margin:auto}.card{background:white;border-radius:14px;padding:18px;margin:14px 0}input,button,select{font-size:17px;padding:10px;border:1px solid #ccd5cb;border-radius:9px;margin:4px}button{background:#258c4a;color:white;border:0;cursor:pointer}.names{display:grid;grid-template-columns:repeat(auto-fill,minmax(145px,1fr));gap:8px}.person{padding:10px;background:#edf6ef;border-radius:9px}.small{font-size:13px;color:#667}h2{font-size:21px}form{margin:9px 0}table{border-collapse:collapse;width:100%}td,th{border-bottom:1px solid #ddd;padding:8px;text-align:left}</style><main><a href="/calendar">← 返回日历领取</a><h1>📅 日历管理</h1>
<div class="card"><h2>开启新年度</h2><form method="post" action="/calendar/admin/action"><input type="hidden" name="op" value="new"><input type="number" name="year" min="2026" max="2200" placeholder="年度，如2027" required><input type="number" name="quantity" min="0" placeholder="初始库存" required><button onclick="return confirm('确定开启新年度？当前年度会关闭。')">开启年度</button></form></div>
{% if campaign %}<div class="card"><form method="get"><select name="year" onchange="this.form.submit()">{% for y in years %}<option value="{{y.year}}" {% if y.year==selected %}selected{% endif %}>{{y.year}}年</option>{% endfor %}</select></form><h2>{{selected}}年　{{'🟢 开放' if campaign.is_open else '🔴 已关闭'}}</h2><h2>📦 剩余 {{stock}} 本</h2><p>初始 {{campaign.initial_stock}} 本 · 已领取 {{records|selectattr('status','equalto','claimed')|list|length}} 人 · 未领取 {{pending|length}} 人</p><form method="post" action="/calendar/admin/action"><input type="hidden" name="op" value="toggle"><input type="hidden" name="year" value="{{selected}}"><button>{{'🔒 关闭领取' if campaign.is_open else '🟢 重新开放'}}</button></form></div>
<div class="card"><h2>📦 库存与发放</h2><form method="post" action="/calendar/admin/action"><input type="hidden" name="year" value="{{selected}}"><select name="op"><option value="restock">补充库存</option><option value="friend">佛友领取（无需姓名）</option><option value="outreach">弘法领出</option><option value="return">弘法归还</option></select><input name="number" placeholder="弘法义工完整编号 CHE-208"><input name="quantity" type="number" min="1" placeholder="本数" required><input name="note" placeholder="备注（可选）"><button>确认登记</button></form><p class="small">弘法领出与归还须填写义工编号；归还不能超过该义工未归还数量。</p></div>
<div class="card"><h2>🟢 已领取</h2><div class="names">{% for r in records if r.status=='claimed' %}<div class="person">{{r.volunteer_name}}<div class="small">{{r.volunteer_id}}</div><form method="post" action="/calendar/admin/action" onsubmit="return confirm('确定撤销登记并退回1本库存？')"><input type="hidden" name="op" value="reset"><input type="hidden" name="year" value="{{selected}}"><input type="hidden" name="number" value="{{r.volunteer_id}}"><button>撤销</button></form></div>{% endfor %}</div></div>
<div class="card"><h2>🟠 未领取（{{pending|length}}）</h2><div class="names">{% for v in pending %}<div class="person">{{v.name}}<div class="small">{{v.id}}</div></div>{% endfor %}</div></div>
<div class="card"><h2>📋 最近库存记录</h2><table><tr><th>时间</th><th>类别</th><th>数量变化</th><th>义工</th></tr>{% for m in moves %}<tr><td>{{m.created_at.astimezone(tz).strftime('%m/%d %H:%M') if tz else m.created_at}}</td><td>{{m.kind}}</td><td>{{m.quantity}}</td><td>{{m.volunteer_name or ''}}</td></tr>{% endfor %}</table></div>
{% endif %}</main></html>'''
