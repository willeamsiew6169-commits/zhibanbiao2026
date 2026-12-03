"""Scoped volunteer authentication for the three homepage tools."""
import hashlib
import time
from flask import request, session, redirect, render_template_string, jsonify, abort, current_app
from attendance_service import find_volunteer, verify_pin_for_volunteer

TARGETS = {'reading':'/reading', 'calendar':'/calendar', 'xfz':'/xfz'}
KEY = 'volunteer_tool_access'

def main_calendar_admin():
    """Short-lived grant issued only after successful main administrator PIN validation."""
    key = current_app.secret_key
    return bool(key and key != 'change-this-simple-secret' and
                session.get('main_calendar_admin_until', 0) > time.time())


def grant_main_calendar_admin():
    if current_app.secret_key and current_app.secret_key != 'change-this-simple-secret':
        session['main_calendar_admin_until'] = time.time() + 900


def identity(tool):
    grant = session.get(KEY) or {}
    if grant.get('tool') != tool or grant.get('expires', 0) <= time.time():
        return None
    return grant.get('id')

def install(app):
    @app.route('/tool-login/<tool>', methods=['GET','POST'])
    def tool_login(tool):
        if tool not in TARGETS: abort(404)
        session.pop(KEY, None)
        session.pop('calendar_admin', None)
        zh = request.cookies.get('lang','zh') != 'en'
        error = ''
        if request.method == 'POST':
            branch = request.form.get('branch','')
            number = request.form.get('number','').strip()
            pin = request.form.get('pin','').strip()
            try:
                from schedule.routes.volunteer_routes import _login_gate, _login_locked
                valid = branch in ('CHE','STW') and number.isascii() and number.isdigit() and 1 <= len(number) <= 4
                raw = (str(int(number)) if branch=='CHE' and int(number)>=800 else branch+'-'+str(int(number))) if valid else 'invalid'
                account = hashlib.sha256(raw.encode()).hexdigest()
                ip = hashlib.sha256((request.remote_addr or 'unknown').encode()).hexdigest()
                if app.secret_key == 'change-this-simple-secret' or not app.secret_key:
                    raise RuntimeError('Configure FLASK_SECRET_KEY before tool login')
                if _login_locked(account,ip):
                    error = '登录暂时受限，请稍后再试。' if zh else 'Too many attempts. Try again later.'
                else:
                    v = find_volunteer(raw) if valid and pin else None
                    credential = v and (str(v.get('PIN') or '').strip() or ''.join(c for c in str(v.get('电话号码') or '') if c.isdigit()))
                    if v and v.get('状态')=='在册' and credential and verify_pin_for_volunteer(v,pin):
                        if not _login_gate(account,ip,success=True):
                            session[KEY]={'tool':tool,'id':str(v['编号']),'expires':time.time()+900}
                            return redirect(TARGETS[tool],303)
                    else:
                        _login_gate(account,ip)
                    error = '编号或 PIN 不正确。' if zh else 'Incorrect ID or PIN.'
            except Exception:
                app.logger.exception('Tool authentication unavailable')
                error = '验证暂时无法使用，请联系负责人。' if zh else 'Verification unavailable. Contact the person in charge.'
        title = {'reading':('白话佛法共修','Group study'),'calendar':('日历领取','Calendar collection'),'xfz':('经文组合记录','XFZ records')}[tool][0 if zh else 1]
        return render_template_string(LOGIN,zh=zh,title=title,error=error)

    @app.before_request
    def protect_tools():
        if request.endpoint == 'index':
            session.pop(KEY,None)
            session.pop('calendar_admin',None)
            session.pop('main_calendar_admin_until',None)
        tool = request.blueprint if request.blueprint in TARGETS else ('reading' if request.endpoint=='download_reading' else None)
        if not tool: return None
        # Existing check-in calendar reminder independently verifies ID and PIN;
        # existing administrator quick toggle independently verifies admin PIN.
        if request.endpoint in ('calendar.lookup','calendar.personal') and not identity('calendar'):
            if request.form.get('number') and request.form.get('pin'): return None
        if request.endpoint == 'calendar.quick_toggle': return None
        if request.endpoint in ('calendar.admin_page', 'calendar.action') and main_calendar_admin():
            return None
        if request.endpoint == 'calendar.admin_page' and not identity('calendar'):
            return redirect('/admin_report')
        if identity(tool): return None
        if request.method=='GET' and request.path.rstrip('/')==TARGETS[tool]:
            return redirect('/tool-login/'+tool)
        return jsonify(ok=False,message='请重新验证身份 / Please sign in again'),403

    @app.after_request
    def prevent_tool_cache(response):
        if request.blueprint in TARGETS or request.endpoint in ('tool_login','download_reading'):
            response.headers['Cache-Control']='no-store, private'
            response.headers['Referrer-Policy']='same-origin'
        return response

LOGIN='''<!doctype html><html lang="{{'zh' if zh else 'en'}}"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>{{title}}</title><style>body{font-family:Arial,sans-serif;background:#fff5f7;padding:16px}.box{max-width:460px;margin:5vh auto;background:white;padding:24px;border-radius:18px}input,button{font-size:21px;padding:14px;border-radius:10px;box-sizing:border-box;border:1px solid #aaa}input{width:100%;min-width:0;margin:8px 0 16px}button{background:#198754;color:white;border:0;font-weight:bold}.row{display:flex;gap:8px;align-items:center}.submit{width:100%}label{font-size:19px}</style><main class="box"><a href="/">{{'返回首页' if zh else 'Return home'}}</a><h1>🔐 {{title}}</h1><p>{{'请输入本人编号及 PIN' if zh else 'Enter your own ID and PIN'}}</p>{% if error %}<p role="alert" style="color:#b42318">{{error}}</p>{% endif %}<form method="post"><label for="number">{{'义工编号' if zh else 'Volunteer ID'}}</label><div class="row"><button type="button" onclick="let b=document.getElementById('branch');b.value=b.value==='CHE'?'STW':'CHE';this.textContent=b.value;this.style.background=b.value==='CHE'?'#198754':'#c0392b'">CHE</button><input type="hidden" id="branch" name="branch" value="CHE"><input id="number" name="number" inputmode="numeric" pattern="[0-9]{1,4}" autocomplete="off" style="background:#eaf7ef" required></div><label for="pin">PIN</label><input id="pin" name="pin" type="password" inputmode="numeric" autocomplete="off" style="background:#edf4ff" required><button class="submit">{{'验证并进入' if zh else 'Verify and enter'}}</button></form></main></html>'''
