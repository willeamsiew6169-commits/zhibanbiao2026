# app.py
# 蕉赖共修会义工签到系统 v3
# 功能：
# 1) 编号查找、PIN验证、签到、签退
# 2) 今日记录修改/删除、自动备份、秒按缓存
# 3) 中文 / English 双语网页（Excel 内部仍保存中文）
# 4) 输入管理员 PIN 
# 5) 修改 PIN

from __future__ import annotations

import os
import time
import io
import sys
import psycopg2
import pandas as pd

from pathlib import Path
from typing import Optional
from zoneinfo import ZoneInfo
from admin_web import admin_bp, ADMIN_PIN
from reports_web import reports_bp
from member_web import member_bp
from people_web import people_bp
from pypinyin import lazy_pinyin
from manifest import manifest_bp
from db import db_query, get_conn
from library_web import library_bp
from reading_web import reading_bp
from calendar_web import calendar_bp
from xfz_web import xfz_bp
from donation_web import donation_bp
from hongfa.routes import hongfa_bp
from finance_v7 import finance_v7_bp
from finance_web import finance_bp
import finance_export

from psycopg2.extras import RealDictCursor
from finance_import import finance_import_bp
from lunar_rules import get_special_day_info, get_scripture_limits
from dharma_class_web import dharma_class_bp
from schedule.schedule_web import schedule_bp
from datetime import datetime, date, timedelta
from finance_engine import finance_engine_api_bp
from finance_month_end import finance_month_end_bp
from finance_audit import finance_audit_bp
from flask import (
    Flask, request, redirect, url_for,
    render_template_string, flash, jsonify, 
    make_response, send_file, send_from_directory, get_flashed_messages,
)

from attendance_service import (
    load_today_attendance_list,
    ROLE_TEXT,
    ROLES,
    role_label,
    sign_in,
    _sign_in_verified,
    sign_out,
    find_volunteer,
    verify_pin_for_volunteer,
    load_attendance_rows,
    get_today_open_records,
    get_today_records,
    only_digits,
    get_assignment_id_candidates,
    get_today_assignments,
    ENABLE_SIGNIN_TIME_LIMIT,
    SIGNIN_EARLY_MINUTES,
    REQUIRE_ASSIGNMENT_FOR_SIGNIN,
    ENABLE_AUTO_SIGNOUT,
    AUTO_SIGNOUT_TIME,
    AUTO_SIGNOUT_DISPLAY,
    auto_signout_unfinished_today,
    get_eligible_signin_roles,
)

from utils import (
    MY_TZ,
    now_date_str,
    now_time_str,
    parse_time,
    parse_time_to_datetime,
    calc_hours,
    get_text,
    get_lang,
    normalize_member_id,
    TEXT,
)

# =========================
# 1) 基本设定
# =========================
BASE_DIR = Path(__file__).resolve().parent
VOLUNTEERS_FILE = BASE_DIR / "volunteers.xlsx"
ATTENDANCE_FILE = BASE_DIR / "attendance.xlsx"
BACKUP_DIR = BASE_DIR / "backups"
VOLUNTEERS_SHEET = "volunteers"
ATTENDANCE_SHEET = "records"


# 你的月报/年报脚本名称
REPORT_SCRIPT = BASE_DIR / "zhibanbiao2026.py"

# 保持你旧 attendance.xlsx 格式，避免月报错位
ATTENDANCE_HEADERS = [
    "日期", "姓名", "报名", "签到", "岗位",
    "开始时间", "结束时间", "时数", "备注"
]


app = Flask(__name__)
app.secret_key = os.environ.get("FLASK_SECRET_KEY") or "change-this-simple-secret"
app.permanent_session_lifetime = timedelta(hours=2)
app.register_blueprint(finance_engine_api_bp)
app.register_blueprint(finance_month_end_bp)
app.register_blueprint(finance_import_bp)
app.register_blueprint(finance_audit_bp)
app.register_blueprint(dharma_class_bp)
app.register_blueprint(finance_v7_bp)
app.register_blueprint(schedule_bp)
app.register_blueprint(manifest_bp)
app.register_blueprint(finance_bp)
app.register_blueprint(reading_bp)
app.register_blueprint(calendar_bp)
app.register_blueprint(library_bp)
app.register_blueprint(member_bp)
app.register_blueprint(people_bp)
app.register_blueprint(admin_bp)
app.register_blueprint(reports_bp)
app.register_blueprint(xfz_bp)
app.register_blueprint(donation_bp)
app.register_blueprint(hongfa_bp)

from volunteer_tool_access import install as install_tool_access
install_tool_access(app)

# Passkey module has no dependency on WebAuthn at import time; default off.
from passkey_auth import Store as PasskeyStore, enabled as passkey_enabled, install as install_passkey


def get_today_stats():
    """在数据库内汇总，避免将当天所有签到记录传回 Python。"""
    row = db_query("""
        SELECT COUNT(*) AS total,
               COUNT(*) FILTER (WHERE end_time IS NULL OR end_time = '') AS open
        FROM attendance
        WHERE date = %s
    """, (now_date_str(),), fetchone=True) or {}
    total = int(row.get("total") or 0)
    open_count = int(row.get("open") or 0)
    return {"total": total, "open": open_count, "finished": total - open_count}


# =========================
# 2) 语言工具
# =========================
@app.route("/set_lang/<lang>")
def set_lang(lang):
    if lang not in TEXT:
        lang = "zh"
    resp = make_response(redirect(request.referrer or url_for("index")))
    resp.set_cookie("lang", lang, max_age=60 * 60 * 24 * 365)
    return resp


def load_volunteers() -> list[dict]:
    rows = db_query("""
        select
            id as "编号",
            name as "姓名",
            phone as "电话号码",
            status as "状态",
            pin as "PIN"
        from volunteers
        where status = '在册'
        order by id
    """, fetchall=True)

    return rows or []

def to_member_id(volunteer):
    vol_id = str(volunteer.get("编号") or "").strip()
    return vol_id

def get_member_paid_until(member_id):
    row = db_query("""
        select max(end_month) as paid_until
        from member_payments
        where member_id = %s
    """, (member_id,), fetchone=True)

    return row.get("paid_until") if row else ""


def format_date_value(d) -> str:
    if isinstance(d, datetime):
        return d.strftime("%Y-%m-%d")
    if isinstance(d, date):
        return d.strftime("%Y-%m-%d")
    return str(d or "").strip()

def check_in_assignment(assignment):

    db_query("""
        insert into volunteer_attendance_logs (
            assignment_id,
            volunteer_id,
            name,
            attendance_date,
            actual_role,
            actual_place,
            walk_in,
            remarks
        )
        values (%s, %s, %s, %s, %s, %s, false, %s)
    """, (
        assignment["id"],
        assignment["volunteer_id"],
        assignment["name"],
        assignment["assignment_date"],
        assignment["role"],
        assignment["assigned_place"],
        "按排班签到"
    ))


def load_today_assignments_for_volunteer(volunteer, raw_id):
    ids = get_assignment_id_candidates(volunteer, raw_id)

    if not ids:
        return []

    return db_query("""
        select
            id,
            volunteer_id,
            name,
            assignment_date,
            role,
            shift_label,
            assigned_place,
            start_time,
            end_time
        from volunteer_schedule_assignments
        where volunteer_id = any(%s)
        and assignment_date = %s
        and coalesce(status, 'assigned') <> 'cancelled'
        order by start_time, role, assigned_place
    """, (ids, now_date_str()), fetchall=True) or []


def format_assignment_for_attendance(a):
    role = a.get("role")
    place = a.get("assigned_place") or ""
    shift = a.get("shift_label") or ""
    start = a.get("start_time") or ""
    end = a.get("end_time") or ""

    if role == "值班":
        time_text = f"{start} ~ {end}" if start and end else ""
        return f"{time_text} {shift} {place}".strip()

    return place or role




def update_record(row_number: int, role: str, card_no: str, start_time: str, end_time: str, remark: str) -> tuple[bool, str]:
    if role not in ROLES:
        return False, "请选择正确岗位。"

    row = db_query("""
        select *
        from attendance
        where id = %s
    """, (row_number,), fetchone=True)

    if not row:
        return False, "找不到这笔记录。"

    if row.get("date") != now_date_str():
        return False, "为了安全，页面只允许修改今天的记录。"

    card_no = str(card_no or "").strip()
    start_time = str(start_time or "").strip()
    end_time = str(end_time or "").strip()
    remark = str(remark or "").strip()

    if start_time and end_time:
        try:
            hours = calc_hours(start_time, end_time)
        except Exception:
            hours = None
    else:
        hours = None

    db_query("""
        update attendance
        set role = %s,
            card_no = %s,
            start_time = %s,
            end_time = %s,
            hours = %s,
            remark = %s
        where id = %s
    """, (
        role,
        card_no,
        start_time,
        end_time,
        hours,
        remark,
        row_number
    ))

    return True, "记录已修改。"


def delete_record(row_number: int, pin: str) -> tuple[bool, str]:
    pin = (pin or "").strip()

    row = db_query("""
        select *
        from attendance
        where id = %s
    """, (row_number,), fetchone=True)

    if not row:
        return False, "找不到这笔记录。"

    if row.get("date") != now_date_str():
        return False, "为了安全，页面只允许删除今天的记录。"

    name = row.get("name") or ""

    # 此页面明确要求管理员 PIN；与 admin_web.py 使用同一验证来源。
    if pin != ADMIN_PIN:
        return False, "管理员 PIN 不正确，不能删除。"

    db_query("""
        delete from attendance
        where id = %s
    """, (row_number,))

    return True, f"已删除 {name} 的这笔记录。"


# 临时内部经书申请公告：任何岗位成功签到后显示，不要求报名。
_BOOK_NOTICE_END = datetime(2026, 12, 28, tzinfo=ZoneInfo("Asia/Kuala_Lumpur"))
_BOOK_NOTICE_CATEGORY = "signin_ok_book_notice"


def _book_notice_remaining_ms(now=None):
    now = now if now is not None else datetime.now(ZoneInfo("Asia/Kuala_Lumpur"))
    return max(0, int((_BOOK_NOTICE_END - now).total_seconds() * 1000))


def _can_show_book_notice():
    # 仅在签到成功分支调用；不额外检查岗位、报名或排班。
    return _book_notice_remaining_ms() > 0


# =========================
# 6) 页面
# =========================
PAGE = """
<!doctype html>
<html lang="{{ t.html_lang }}">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
  <link rel="stylesheet" href="/static/css/volunteer-actions.css">
  <script defer src="/static/js/volunteer-actions.js"></script>
  {% if passkey_available %}
  <script defer src="{{ url_for('static', filename='js/passkey.js') }}"></script>
  {% endif %}
  <title>{{ t.system_title }}</title>

  <link rel="stylesheet" href="{{ url_for('static', filename='css/toolbox.css') }}">

  <style>
    /* 仅签到首页：淡莲花粉，不影响其他页面及按钮 */
    body.sign-home-page { background: #fff5f7; }
    .sign-home-page .sign-page > .card:not(.hero-card) {
      background: #fff9fa;
      border: 1px solid #f9e7eb;
    }
    .sign-home-page .sign-page .form-input { background: #fff; }
    .sign-home-page .sign-page #volunteer_id {background:#EAF7EF;border-color:#8abf9c;}
    .sign-home-page .sign-page #pin {background:#EDF4FF;border-color:#91afd9;}
    .sign-home-page .sign-page #card_no {background:#FFF8E5;border-color:#d9bd78;}
    .attendance-list-highlight {background:#e8f8ee!important;border:2px solid #28a46a!important;}
    .attendance-list-highlight summary {color:#126b39;font-size:22px!important;padding:9px 5px;}
    .admin-corner {position:absolute;top:16px;right:20px;z-index:5;}
    .admin-corner .admin-small-btn {font-size:13px!important;padding:7px 13px!important;width:auto!important;min-height:0!important;background:rgba(255,255,255,.18)!important;color:#fff!important;border:1px solid rgba(255,255,255,.4)!important;border-radius:20px!important;box-shadow:none!important;}
    .admin-corner #adminBox {position:absolute;right:0;top:100%;width:260px;max-width:calc(100vw - 40px);padding:16px;background:#fff;border-radius:14px;box-shadow:0 8px 26px rgba(30,20,80,.22);color:#333;box-sizing:border-box;}
    .sign-page {position:relative;}
    @media(max-width:700px){.admin-corner{top:10px;right:12px}.admin-corner .admin-small-btn{font-size:12px!important;padding:6px 10px!important;}}


    /* 今日工作安排：独立卡片，仅影响个人排班展示。 */
    #personBox .today-duty-heading{font-size:24px;font-weight:800;margin:16px 0 10px;color:#145b37}
    #personBox .today-duty-list{display:grid;gap:10px;margin:0 0 12px}
    #personBox .today-duty-card{background:#f4fff7;border:1px solid #a6d6b3;border-left:6px solid #278653;border-radius:12px;padding:14px 16px;color:#24352b;line-height:1.4}
    #personBox .today-duty-card.orange{background:#fff0df;border-color:#e9b77e;border-left-color:#e58b28}
    #personBox .today-duty-card.yellow{background:#fff8d6;border-color:#e4ce77;border-left-color:#d4ad24}
    #personBox .today-duty-top{display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:8px}
    #personBox .today-duty-name{font-size:23px;font-weight:800;overflow-wrap:anywhere}
    #personBox .today-duty-time{font-size:25px;font-weight:800;margin-top:7px;color:#26332b;overflow-wrap:anywhere}
    #personBox .today-duty-status{font-size:15px;font-weight:700;background:#e5e7eb;color:#374151;border-radius:20px;padding:4px 10px}
    #personBox .today-duty-status.active{background:#d1fae5;color:#065f46}
    #personBox .today-duty-status.auto{background:#ffedd5;color:#92400e}
    @media(max-width:700px){ #personBox .today-duty-card{padding:12px}#personBox .today-duty-name{font-size:21px}#personBox .today-duty-time{font-size:22px}}

    /* 签到岗位：手机整行大按钮，查询成功后直接显示。 */
    .signin-role-list{display:grid;gap:14px;margin:12px 0 18px}
    .signin-role-button{display:block;width:100%;min-height:86px;padding:16px 20px;
      border:3px solid #198754;border-radius:18px;background:#e7f8ef;color:#145b37;
      font-size:23px;font-weight:900;line-height:1.5;text-align:left;cursor:pointer;
      box-shadow:0 4px 12px rgba(0,0,0,.10)}
    .signin-role-button:active{transform:scale(.99)}
    .signin-role-button:focus-visible{outline:4px solid #ffb703;outline-offset:3px}
    .signin-role-button .role-time{display:block;font-size:17px;font-weight:700;color:#345}
    .signin-role-button .role-action{display:block;margin-top:12px;padding:10px 12px;border-radius:12px;background:#116b39;color:#fff;font-size:19px;font-weight:900;text-align:center}
    @media(max-width:700px){.signin-role-button{min-height:104px;font-size:26px;padding:19px 17px}}
    .signin-action-hint{margin:0 0 12px;color:#245b3a;font-size:17px;font-weight:700;line-height:1.5}
    .center { text-align:center; }
    .small-note { font-size:16px; color:#666; margin-top:10px; text-align:center; }
    .two-card-grid {
      display:grid;
      grid-template-columns:1fr 1fr;
      gap:18px;
    }
    .branch-row {
        display: grid;
        grid-template-columns: 72px 1fr;
        gap: 10px;
        align-items: end;
    }
    .branch-btn {
      width:100px;
      flex-shrink:0;
    }
    .footer {
      text-align:center;
      color:#777;
      font-size:16px;
      margin:20px 0;
    }
    .sign-page .btn-row {
    display: flex;
    gap: 16px;
    width: 100%;
    }

    .sign-page .btn-row .btn-tool {
    flex: 1;
    width: 100%;
    justify-content: center;
    }

    .sign-page .single-btn-row .btn-tool {
    max-width: none;
    width: 100%;
    }

    .sign-page .small-action-btn {
    max-width: 260px;
    margin: 0 auto;
    }
    .login-row {
        display: grid;
        grid-template-columns: 1fr 1fr;
        gap: 18px;
        align-items: end;
    }

    .form-two-col {
        display: grid;
        grid-template-columns: 1fr 1fr;
        gap: 12px;
        align-items: end;
    }

    .branch-input-row {
        display: flex;
        align-items: stretch;
        gap: 8px;
    }

    .branch-btn {
        width: 72px;
        height: 72px;
        padding: 0;
        font-size: 20px;
    }

    .branch-row .form-input,
    .login-row > .form-group > .form-input {
        height: 72px;
        box-sizing: border-box;
    }

    .branch-input-row .form-input,
    .form-two-col .form-input {
        height: 44px;
        box-sizing: border-box;
    }

    @media (max-width: 700px) {
        .form-two-col {
            grid-template-columns: 1fr;
        }
    }

    @media (max-width: 700px) {
    .login-row {
        grid-template-columns: 1fr;
    }
    }
    @media (max-width:700px) {
      .two-card-grid {
        grid-template-columns:1fr;
      }
    }

    .hero-card{
      background: linear-gradient(135deg, #6d5dfc, #8f6ff7, #ffffff);
      color:white;
      border:none;
      overflow:hidden;
      position:relative;
  }

  .hero-card::after{
      content:"🪷";
      position:absolute;
      right:28px;
      top:22px;
      font-size:92px;
      opacity:.12;
  }

  .hero-icon{
      font-size:46px;
      margin-bottom:8px;
  }

  .hero-title{
      font-size:34px;
      font-weight:900;
      margin:6px 0;
      color:white;
  }

  .hero-subtitle{
      font-size:17px;
      line-height:1.6;
      opacity:.95;
  }

  .hero-links{
      margin-top:16px;
      font-size:15px;
  }

  .hero-links a{
      color:white;
      font-weight:700;
      text-decoration:none;
  }

  .hero-date{
      margin-top:18px;
      background:rgba(255,255,255,.20);
      border-radius:16px;
      padding:12px;
      font-size:17px;
      font-weight:700;
  }

  .stat-box-1{
      background:#eefdf4;
  }

  .stat-box-2{
      background:#fff8e8;
  }

  .stat-box-3{
      background:#eef4ff;
  }

  .summary-box{
      border:none;
  }

  .stats-header{
      display:flex;
      justify-content:space-between;
      align-items:flex-start;
      gap:24px;
      margin-bottom:20px;
  }

  .today-info{
      text-align:right;
      font-size:15px;
      color:#666;
      line-height:1.7;
  }

  .festival-text{
      color:#8c3eff;
      font-weight:700;
  }

  @media(max-width:700px){

      .stats-header{
          flex-direction:column;
          gap:10px;
      }

      .today-info{
          text-align:left;
      }

  }

    /* 验证 PIN 后的岗位选择弹窗；仅前端展示，不改变后台签到规则。 */
    .signin-modal-mask{position:fixed;inset:0;background:rgba(15,23,42,.64);z-index:10000;display:none;align-items:center;justify-content:center;padding:16px;box-sizing:border-box}
    .signin-modal-card{width:min(100%,520px);max-height:90vh;overflow-y:auto;background:white;border-radius:22px;padding:24px;box-sizing:border-box;box-shadow:0 20px 60px rgba(0,0,0,.3);color:#172033}
    .signin-modal-card h2{font-size:27px;margin:0 0 18px;text-align:center}
    .signin-card-label{display:block;font-size:24px;font-weight:900;margin:12px 0 8px;color:#a71919;line-height:1.4}
    #signinModalCardNumber, .sign-home-page .sign-page #card_no{background:#fff4c2;border:3px solid #b7791f;min-height:60px;font-size:26px;box-sizing:border-box;width:100%;scroll-margin:20px}
    #signinModalCardNumber:focus, #card_no:focus{outline:3px solid #b7791f;outline-offset:2px}
    #signinModalCardWarning, #cardNoWarning{font-size:23px!important;font-weight:900!important;color:#a71919!important;background:#fff0df;border:2px solid #a71919;border-radius:12px;padding:12px}
    .signin-card-needed .role-action{background:#9a4b00!important;color:white!important}
    .signin-card-needed{border-color:#b7791f!important}
    .signin-missed-note{background:#fff4df;border:1px solid #e8bd72;border-radius:12px;padding:10px;color:#804500;font-size:16px;line-height:1.5}
    .signin-modal-hint{margin:0 0 12px;color:#245b3a;font-size:18px;font-weight:700;line-height:1.5;text-align:center}
    .signin-modal-choice{display:block;width:100%;border:2px solid #16834a;background:#e5f8ed;color:#115d35;border-radius:16px;text-align:left;padding:17px;margin:12px 0;font-size:21px;font-weight:800;cursor:pointer}
    .signin-modal-choice .shift-details{display:block;font-size:17px;font-weight:600;margin-top:5px}
    .signin-modal-choice .role-action{display:block;margin-top:12px;padding:10px 12px;border-radius:12px;background:#116b39;color:#fff;font-size:19px;font-weight:900;text-align:center}
    .signin-modal-cancel{display:block;width:100%;min-height:48px;background:#fff;color:#495057;border:1px solid #8b949e;border-radius:14px;padding:11px 13px;font-size:18px;font-weight:600;cursor:pointer;margin-top:12px}
    .signin-record-card{background:#e8f9ee;border:2px solid #16844a;border-radius:14px;padding:15px;margin:0 0 12px;color:#145b37;text-align:left;font-size:19px;line-height:1.65;overflow-wrap:anywhere}
    .signin-record-card strong{display:block;font-size:23px;margin-bottom:5px}
    .signin-record-row{padding:8px 0;border-top:1px solid #b9dfc7}
    .signin-record-row b{font-size:20px}
    .signin-modal-card .signin-modal-cancel.confirmed{background:#16834a;color:white;border-color:#16834a;font-size:21px}
    .signin-modal-cancel:hover{background:#f3f5f6}
    .signin-modal-cancel:focus-visible{outline:3px solid #68737d;outline-offset:2px}
    .vol-dialog-actions .signin-modal-cancel{background:#fff;color:#495057;border:1px solid #8b949e;font-weight:600}
    .signin-modal-card .form-input{width:100%;box-sizing:border-box;font-size:21px;min-height:54px}
    @media(max-width:700px){.signin-modal-card{padding:20px}.signin-modal-card h2{font-size:24px}}
  </style>
<style>#signOutDialog,#signOutBtn,#signoutRoleGroup,#listSignoutMask{display:none!important}</style>
</head>

<body class="sign-home-page">

<div class="page sign-page">

    <div class="admin-corner">




      <div class="btn-row single-btn-row">
        <button
            type="button"
            class="btn-tool admin-small-btn"
            onclick="toggleAdminBox()">
            🔐 {{ "管理员" if t.html_lang.startswith("zh") else "Admin" }}
        </button>
      </div>

      <div id="adminBox" style="display:none; margin-top:16px;">

        <form method="post" action="{{ url_for('admin.admin_report') }}">

          <div class="form-group">
            <label class="form-label" for="admin_pin">{{ t.admin_pin }}</label>
            <input
              class="form-input"
              id="admin_pin"
              name="admin_pin"
              type="password"
              inputmode="numeric"
              pattern="[0-9]*"
              autocomplete="new-password"
              autocorrect="off"
              autocapitalize="off"
              spellcheck="false"
              value=""
              placeholder="{{ t.pin_placeholder }}"
              readonly
              onfocus="this.removeAttribute('readonly');"
              required
            >
          </div>

          <div class="btn-row">
            <button class="btn-tool btn-purple" type="submit">
              {{ t.admin_login }}
            </button>
          </div>

        </form>

      </div>


    </div>


  <div class="card center hero-card">
      <div class="hero-icon">🌸</div>

      <div class="hero-title">
          {{ t.system_title }}
      </div>

      <div class="hero-subtitle">
          {{ t.header_subtitle_1 }}
          {{ t.header_subtitle_2 }}
      </div>

      <div class="hero-date">
          🙏 {{ t.welcome_home }}
      </div>

      <div class="hero-links">
          {{ t.language }}：
          <a href="{{ url_for('set_lang', lang='zh') }}">{{ t.chinese }}</a>
          |
          <a href="{{ url_for('set_lang', lang='en') }}">{{ t.english }}</a>
          |
          <a href="{{ url_for('change_pin_page') }}">{{ t.change_pin }}</a>
          {% if passkey_available %}
          <span id="pk-settings-link" hidden> | <a href="{{ url_for('passkey.settings') }}">{{ '指纹设置' if t.html_lang.startswith('zh') else 'Passkey settings' }}</a></span>
          {% endif %}
      </div>
  </div>

  <div class="card">
    <div class="stats-header">

      <h2 class="section-title">
          📊 {{ t.today_stats }}
      </h2>

      <div class="today-info">

          <div>
              📅 {{ today_text }}
          </div>

          <div>
              🌙 {{ lunar_text }}
          </div>

          {% if buddhist_day %}
          <div class="festival-text">
              🪷 {{ buddhist_day }}
          </div>
          {% endif %}

          <div>
          🕘 <span id="clock"></span>
          </div>

      </div>

  </div>

    {% if scripture_limits %}
    <section id="todayScriptureNotice" style="background:#fff8df;border:1px solid #d9b85a;border-radius:12px;padding:14px;margin:0 0 18px;text-align:left;color:#342b17;font-size:18px;line-height:1.65;overflow-wrap:anywhere;">
      <h3 style="margin:0 0 10px;font-size:21px;color:#805600;">🙏 今日念经须知</h3>
      {% for notice in scripture_limits %}
      <div style="margin:10px 0;">
        {% if not buddhist_day or (notice.name not in buddhist_day and notice.name.replace("诞辰日", "圣诞日") not in buddhist_day) or scripture_limits|length > 1 %}<strong style="font-size:18px;">{{ notice.name }}</strong>{% endif %}
        <div><strong>礼佛大忏悔文：</strong><strong style="color:#a71919;">{{ notice.lifo }}</strong></div>
        {% if notice.xfz %}<div><strong>小房子：</strong>{{ notice.xfz }}</div>{% endif %}
        <small style="color:#675b42;">资料：{{ notice.source }}</small>
      </div>
      {% endfor %}
      {% if scripture_limits|length > 1 %}<div style="font-weight:bold;">今日有多个特殊日子，数量不可自行叠加，请向负责人核实。</div>{% endif %}
    </section>
    {% endif %}

    <div class="summary-grid">
      <div class="summary-box stat-box-1">
        <div class="summary-title">👥 {{ t.checked_in }}</div>
        <div class="summary-value" id="liveTotal">{{ today_count }}</div>
      </div>

      <div class="summary-box stat-box-2">
        <div class="summary-title">🕒 {{ t.on_duty }}</div>
        <div class="summary-value" id="liveOpen">{{ not_out }}</div>
      </div>

      <div class="summary-box stat-box-3">
        <div class="summary-title">✅ {{ t.checked_out }}</div>
        <div class="summary-value" id="liveFinished">{{ done_out }}</div>
      </div>
    </div>
  </div>

  <div class="card attendance-list-highlight" style="padding:14px 18px;">
    <details id="todayAttendanceDetails" {% if request.args.get('attendance') == '1' %}open{% endif %}>
      <summary style="cursor:pointer;font-weight:700;font-size:18px;">👥 {{ '查看今日签到名单' if t.html_lang.startswith('zh') else 'View today’s attendance' }}（<span id="liveListCount">{{ today_count }}</span>）</summary>
      <div id="todayAttendanceList" style="margin-top:12px;">{{ '点击展开后加载名单…' if t.html_lang.startswith('zh') else 'Loading on expand…' }}</div>
    </details>
  </div>

  {% with messages = get_flashed_messages(with_categories=true) %}
    {% for category, message in messages %}
      {% if category in ('signin_ok', 'signin_ok_book_notice') %}
      <div id="signinSuccessNotice" class="card" data-vol-result role="status" aria-live="polite"
           style="background:#e8f9ee;border:3px solid #16844a;text-align:center;padding:30px 18px;">
        <div style="font-size:54px;">✅</div>
        <h2 style="color:#126b39;font-size:32px;margin:8px 0;">{{ '签到成功！' if t.html_lang.startswith('zh') else 'Check-in successful!' }}</h2>
        <div style="font-size:22px;line-height:1.8;white-space:pre-line;overflow-wrap:anywhere;">{{ message }}</div>
        <p style="font-size:18px;color:#126b39;">{{ '感恩您的发心！无需重复签到。' if t.html_lang.startswith('zh') else 'Thank you! No need to check in again.' }}</p>
        <a class="btn-tool btn-green" href="{{ url_for('index') }}">{{ '完成／返回' if t.html_lang.startswith('zh') else 'Done / Return' }}</a>
      </div>
      {% if category == 'signin_ok_book_notice' and book_notice_remaining_ms > 0 %}
      <style>
        #bookApplicationNotice{box-sizing:border-box;width:calc(100% - 32px);max-width:900px;
          max-height:94vh;max-height:94dvh;overflow:auto;padding:0;border:4px solid #a71919;border-radius:20px;
          background:#fff;color:#202124;box-shadow:0 16px 60px rgba(0,0,0,.45);
          font-family:"Microsoft YaHei","PingFang SC","Noto Sans CJK SC",sans-serif;
          font-size:clamp(24px,3vw,32px);line-height:1.55;overscroll-behavior:contain}
        #bookApplicationNotice::backdrop{background:rgba(10,15,25,.85)}
        #bookApplicationNotice h2{font-size:clamp(34px,4.5vw,48px);font-weight:900;text-align:center;
          margin:0;padding:18px 12px;background:#a71919;color:#fff;line-height:1.25}
        #bookApplicationNotice .book-notice-content{padding:22px 26px 12px}
        #bookApplicationNotice p{margin:0 0 18px;font-weight:700;overflow-wrap:anywhere}
        #bookApplicationNotice .book-notice-date{color:#a71919;font-weight:900;text-decoration:underline;text-underline-offset:4px}
        #bookApplicationNotice .book-notice-warning{background:#fff3da;border:3px solid #a71919;
          border-radius:14px;padding:16px 20px;color:#a71919;margin:0 0 8px}
        #bookApplicationNotice .book-notice-warning h3{font-size:clamp(36px,5vw,52px);font-weight:900;margin:0 0 10px;line-height:1.2}
        #bookApplicationNotice .book-notice-warning ul{font-size:clamp(25px,3.3vw,34px);font-weight:900;
          padding-left:1.2em;margin:0;line-height:1.45;overflow-wrap:anywhere}
        #bookApplicationNotice .book-notice-warning li+li{margin-top:12px}
        #bookApplicationNotice .book-notice-footer{position:sticky;bottom:0;background:#fff;padding:10px 26px 20px}
        #bookApplicationNotice .book-notice-close{display:block;width:100%;min-height:58px;border:2px solid #56616b;
          border-radius:12px;background:#f0f2f4;color:#26323b;font-family:inherit;font-size:22px;font-weight:800;cursor:pointer}
        #bookApplicationNotice .book-notice-close:focus-visible{outline:3px solid #111;outline-offset:3px}
        #bookApplicationNotice[open].book-notice-fallback{position:fixed;inset:50% auto auto 50%;
          transform:translate(-50%,-50%);margin:0;z-index:20000;box-shadow:0 0 0 100vmax rgba(10,15,25,.85)}
        @media(max-width:600px){
          #bookApplicationNotice{width:calc(100% - 12px);max-height:96vh;max-height:96dvh;border-width:3px;border-radius:16px}
          #bookApplicationNotice h2{padding:14px 8px}
          #bookApplicationNotice .book-notice-content{padding:16px 14px 8px}
          #bookApplicationNotice .book-notice-warning{padding:12px 13px}
          #bookApplicationNotice .book-notice-footer{padding:8px 14px 14px}
        }
        @media(max-height:650px){ #bookApplicationNotice .book-notice-footer{position:static}}
      </style>
      <dialog id="bookApplicationNotice" aria-labelledby="bookApplicationTitle">
        <h2 id="bookApplicationTitle" tabindex="-1" autofocus>经书申请</h2>
        <div class="book-notice-content">
          <p>有意申请《金刚经》和《佛说阿弥陀经》的师兄可以在<strong class="book-notice-date">27/12/26前</strong>联系秘书处</p>
          <div class="book-notice-warning">
            <h3>注意：</h3>
            <ul>
              <li>请勿转发或宣传此申请</li>
              <li>此申请只限有报名值班的义工</li>
            </ul>
          </div>
        </div>
        <div class="book-notice-footer">
          <button type="button" class="book-notice-close">我已阅读，关闭</button>
        </div>
      </dialog>
      <script>
        (function(){
          const notice = document.getElementById('bookApplicationNotice');
          const remaining = {{ book_notice_remaining_ms|tojson }};
          const expires = Date.now() + remaining;
          let expiryTimer;
          function dismiss(){
            clearTimeout(expiryTimer);
            if (notice.open && typeof notice.close === 'function') notice.close();
            notice.remove();
          }
          function checkExpiry(){ if (Date.now() >= expires) dismiss(); }
          notice.querySelector('.book-notice-close').addEventListener('click', dismiss);
          notice.addEventListener('cancel', function(event){event.preventDefault();dismiss();});
          window.addEventListener('pagehide', dismiss, {once:true});
          window.addEventListener('pageshow', function(event){if(event.persisted) dismiss();});
          document.addEventListener('visibilitychange', checkExpiry);
          if (remaining <= 0) { dismiss(); return; }
          try {
            notice.showModal();
          } catch (_) {
            notice.classList.add('book-notice-fallback');
            notice.setAttribute('open', '');
          }
          expiryTimer = setTimeout(dismiss, remaining);
        })();
      </script>
      {% endif %}
      {% else %}
      <div {% if category == 'signin_failed' %}data-vol-result role="alert"{% endif %} class="alert {{ 'alert-success' if category == 'ok' else 'alert-danger' }}">{{ message }}</div>
      {% endif %}
    {% endfor %}
  {% endwith %}

  <div class="card" id="signinFormCard">
    <h2 class="section-title">✅ {{ t.check_in }}</h2>
    {% if passkey_available %}
    <div id="pk-quick" hidden>
      <button id="pk-quick-btn" type="button" class="btn-tool btn-success" style="width:100%;font-size:1.1rem;padding:14px;margin-bottom:8px">{{ '指纹／人脸快速签到' if t.html_lang.startswith('zh') else 'Fingerprint / Face quick check-in' }}</button>
      <p id="pk-quick-status" role="status" aria-live="polite" style="margin:5px 0 12px"></p>
    </div>
    {% endif %}

    <form method="post" id="volunteerSigninForm" data-vol-submit
          data-vol-status="#signinSubmitStatus" data-vol-records="{{ url_for('index', attendance=1) }}#todayAttendanceList"
          action="{{ url_for('do_sign_in') }}"
          onsubmit="return quickSignIn();">
      <button type="submit" id="signinSubmit" hidden></button>

      <input type="hidden" id="assignment_id" name="assignment_id" value="">

      <div class="login-row">

        <div class="form-group">
          <label class="form-label" for="volunteer_id">{{ t.enter_id }}</label>

          <div class="branch-row">
            <button
              type="button"
              id="branch_btn"
              onclick="toggleBranch()"
              class="btn-tool btn-success branch-btn">
              CHE
            </button>

            <input type="hidden" id="branch" name="branch" value="CHE">

            <input
              class="form-input"
              id="volunteer_id"
              name="volunteer_id"
              inputmode="numeric"
              autocomplete="off"
              placeholder="{{ t.id_placeholder }}"
              required
            >
          </div>
        </div>

        <div class="form-group">
          <label class="form-label" for="pin">{{ t.pin }}</label>
          <input
            class="form-input"
            id="pin"
            name="pin"
            type="password"
            inputmode="numeric"
            pattern="[0-9]*"
            autocomplete="off"
            autocorrect="off"
            autocapitalize="off"
            spellcheck="false"
            value=""
            placeholder="{{ t.pin_placeholder }}"
            readonly
            onfocus="this.removeAttribute('readonly');"
            required
          >
        </div>

      </div>
      <div class="btn-row single-btn-row" id="lookupRetryRow" style="display:none;">
        <button type="button"
                class="btn-tool btn-primary"
                onclick="lookupVolunteer()">
            {{ '重新查询' if t.html_lang.startswith('zh') else 'Retry lookup' }}
        </button>
        </div>

      <div id="personBox"
           class="alert alert-success"
           style="display:none;">
      </div>

        <div
            class="form-group form-col"
            id="card_no_group" style="display:none;">

            <label class="form-label signin-card-label" for="card_no">
                {{ '① 请输入义工卡号码（必填）' if t.html_lang.startswith('zh') else '① Enter volunteer card number (required)' }}
            </label>

            <input
                class="form-input"
                type="text"
                name="card_no"
                id="card_no" inputmode="numeric" autocomplete="off" aria-describedby="cardNoWarning"
                placeholder="{{ t.card_no_duty_placeholder }}">

            <div id="cardNoWarning" role="alert" style="display:none;color:#b02a37;font-weight:700;margin-top:8px;">{{ '⚠️ 请先填写义工卡号' if t.html_lang.startswith('zh') else 'Please enter your volunteer card number.' }}</div>
        </div>

      <div class="form-row" id="signinOnlyFields">

        <div class="form-group form-col">

            <label class="form-label">
                {{ t.role }}
            </label>

    <p id="signinInlineHint" class="signin-action-hint" hidden>{{ '点击下方绿色按钮即可完成签到' if t.html_lang.startswith('zh') else 'Tap a green button below to complete check-in.' }}</p>
            <div id="signinInlineReminder"></div>
            <div id="signinRoleButtons" class="signin-role-list" aria-live="polite"></div>
            <div id="signinInlineStatus"></div>
            <select
                class="form-input"
                style="display:none"
                name="role"
                id="role"
                onchange="toggleCardNo(); refreshRoleAction()">

                <option value="">{{ t.lookup_placeholder }}</option>

            </select>

        </div>


    </div>


    </form>

    <div class="small-note" id="signinOnlyTip">
      💡 {{ t.card_no_duty_tip }}。
    </div>
  </div>

  <div class="two-card-grid">

    <div class="card center">
      <h2 class="section-title">📖 {{ t.bhff_title }}</h2>

      <div class="page-subtitle">
        {{ t.study_records_desc }}
      </div>

      <div class="btn-row single-btn-row">
        <a class="btn-tool btn-primary small-action-btn" href="/reading">
            {{ t.bhff_enter }}
        </a>
      </div>

      <div class="small-note">
        👉 {{ t.bhff_desc }}
      </div>
    </div>

    {% if calendar_is_open %}
    <div class="card center">
      <h2 class="section-title">📅 {{ '日历领取' if t.html_lang.startswith('zh') else 'Calendar Collection' }}</h2>
      <div class="page-subtitle">{{ '义工日历领取登记' if t.html_lang.startswith('zh') else 'Calendar collection and distribution' }}</div>
      <div class="btn-row single-btn-row"><a class="btn-tool btn-purple small-action-btn" style="background:#7952b3;color:#fff;border:0" href="/calendar">{{ '进入日历领取' if t.html_lang.startswith('zh') else 'Open calendar collection' }}</a></div>
    </div>
    {% endif %}

    <div class="card center">
      <h2 class="section-title">📜 {{ '经文组合记录' if t.html_lang.startswith('zh') else 'XFZ Records' }}</h2>
      <div class="page-subtitle">{{ '结缘、烧送与库存管理' if t.html_lang.startswith('zh') else 'Offerings, burning & balance' }}</div>
      <div class="btn-row single-btn-row"><a class="btn-tool small-action-btn" style="background:#f4c84a;color:#3d3000;border:0" href="/xfz">{{ '进入经文组合记录' if t.html_lang.startswith('zh') else 'Enter XFZ Records' }}</a></div>
    </div>

  </div>

  <div class="footer">
    © {{ t.footer_text }} 💚
  </div>

</div>

  <div style="display:none" aria-hidden="true"><button id="signOutBtn"></button><div id="signoutRoleGroup"></div><select id="signoutRole"></select><div id="listSignoutMask" style="display:none"></div><input id="listPinInput"><input id="listSignoutRow"><input id="listSignoutPin"><div id="listSignoutTarget"></div><form id="listQuickSignoutForm"></form><form id="quickSignOutForm"><input id="signout_volunteer_id"><input id="signout_pin"><input id="signout_assignment_id"><input id="signout_role"></form></div>
<div id="signinModal" class="signin-modal-mask vol-dialog-overlay" role="dialog" aria-modal="true" aria-labelledby="signinModalTitle" style="display:none;">
  <div class="signin-modal-card vol-dialog-card">
    <h2 id="signinModalTitle"></h2>
    <div id="signinModalContent" class="vol-dialog-content"></div>
    <div class="vol-dialog-actions" id="signinModalActions">
      <p id="signinSubmitStatus" class="vol-action-status" role="status"></p>
      <button type="button" class="signin-modal-cancel" data-vol-lock="volunteerSigninForm" onclick="closeSigninModal()">{{ '暂不签到' if t.html_lang.startswith('zh') else 'Not now' }}</button>
    </div>
  </div>
</div>
<script>
const LIST_LANG_ZH = {{ t.html_lang.startswith('zh')|tojson }};
let listSignoutId = null;
const todayDetails = document.getElementById('todayAttendanceDetails');
const todayList = document.getElementById('todayAttendanceList');
const attendanceTimeout = () => window.AbortSignal && AbortSignal.timeout ? AbortSignal.timeout(10000) : undefined;
function listText(zh, en) { return LIST_LANG_ZH ? zh : en; }
function safeText(v) { return String(v == null ? '' : v); }
function formatListTime(value) {
  const raw = safeText(value).trim();
  const match = raw.match(/^(\\d{1,2}):(\\d{2})(?::\\d{2})?\\s*(am|pm)?$/i);
  if (!match) return raw;
  let hour = Number(match[1]);
  const minute = match[2];
  const suffix = (match[3] || '').toLowerCase();
  if (hour > 23 || Number(minute) > 59 || (suffix && (hour < 1 || hour > 12))) return raw;
  if (suffix) hour = hour % 12 + (suffix === 'pm' ? 12 : 0);
  return `${hour % 12 || 12}:${minute}${hour >= 12 ? 'pm' : 'am'}`;
}
function renderTodayList(rows) {
  todayList.replaceChildren();
  if (!rows.length) { todayList.textContent = listText('今天暂无签到记录。', 'No attendance records today.'); return; }
  const wrap = document.createElement('div');
  wrap.style.cssText = 'overflow-x:auto;';
  const table = document.createElement('table');
  table.style.cssText = 'width:100%;border-collapse:collapse;min-width:340px;';
  const head = document.createElement('tr');
  [listText('姓名','Name'),listText('岗位','Role'),listText('签到','In'),listText('状态／操作','Status / Action')].forEach(label => {
    const th=document.createElement('th'); th.textContent=label; th.style.cssText='padding:10px 6px;text-align:left;border-bottom:1px solid #ddd;';head.appendChild(th);
  });
  table.appendChild(head);
  rows.forEach(r => {
    const tr=document.createElement('tr');
    [r.name, r.role_label, formatListTime(r.start_time)].forEach(value => {
      const td=document.createElement('td');td.textContent=safeText(value);td.style.cssText='padding:10px 6px;border-bottom:1px solid #eee;';tr.appendChild(td);
    });
    const td=document.createElement('td');td.style.cssText='padding:10px 6px;border-bottom:1px solid #eee;';
    if(r.open) { td.textContent=listText('值班中','On duty'); }
    else { td.textContent='✅ '+listText('已结束','Completed')+(r.end_time?' · '+formatListTime(r.end_time):''); }
    tr.appendChild(td);table.appendChild(tr);
  });
  wrap.appendChild(table);todayList.appendChild(wrap);
}
let todayListLoaded = false;
let todayListBusy = false;
async function loadTodayList() {
  if (todayListBusy) return;
  todayListBusy = true;
  try {
    const resp=await fetch({{ url_for('today_attendance_list')|tojson }},{cache:'no-store', signal:attendanceTimeout()});
    if(!resp.ok) throw new Error('HTTP '+resp.status);
    const data=await resp.json();renderTodayList(data.rows || []);
    todayListLoaded = true;
  } catch(e) {
    if (!todayListLoaded) todayList.textContent=listText('名单加载失败，请稍后再试。','Unable to load list. Please try again.');
  } finally { todayListBusy = false; }
}
todayDetails.addEventListener('toggle',()=>{if(todayDetails.open)loadTodayList();});
if (todayDetails.open) loadTodayList();
// 只更新统计数字和已展开的名单；不刷新整页、不干扰正在输入的编号或 PIN。
let attendanceRefreshBusy = false;
async function refreshAttendanceOverview() {
  if (attendanceRefreshBusy || document.hidden) return;
  attendanceRefreshBusy = true;
  try {
    const resp = await fetch({{ url_for('today_attendance_stats')|tojson }}, {cache:'no-store', signal:attendanceTimeout()});
    if (!resp.ok) throw new Error('HTTP ' + resp.status);
    const data = await resp.json();
    if (data.date !== {{ today_date|tojson }}) {
      // 跨午夜时更新日期、农历信息和当日名单；避免在输入中途刷新。
      if (!document.getElementById('signinSuccessNotice') &&
          !document.getElementById('volunteer_id').value.trim() &&
          !document.getElementById('pin').value.trim() &&
          document.getElementById('listSignoutMask').style.display === 'none') {
        window.location.reload();
      }
      return;
    }
    document.getElementById('liveTotal').textContent = data.total;
    document.getElementById('liveOpen').textContent = data.open;
    document.getElementById('liveFinished').textContent = data.finished;
    document.getElementById('liveListCount').textContent = data.total;
    if (todayDetails.open && document.getElementById('listSignoutMask').style.display === 'none') {
      await loadTodayList();
    }
  } catch (e) {
    // 网络暂时中断时保留现有画面，不影响签到操作。
  } finally {
    attendanceRefreshBusy = false;
  }
}
setInterval(refreshAttendanceOverview, 10000);
document.addEventListener('visibilitychange', () => {if (!document.hidden) refreshAttendanceOverview();});
function openListSignout(id,name,role) {
  listSignoutId=id;
  document.getElementById('listSignoutTarget').textContent=name+' · '+role;
  document.getElementById('listPinInput').value='';
  document.getElementById('listSignoutMask').style.display='flex';
  document.getElementById('listPinInput').focus();
}
function closeListSignout(){listSignoutId=null;document.getElementById('listPinInput').value='';document.getElementById('listSignoutMask').style.display='none';}
function confirmListSignout(){
  const pin=document.getElementById('listPinInput').value.trim();
  if(!pin){alert(listText('请输入本人 PIN。','Please enter your PIN.'));return;}
  document.getElementById('listSignoutRow').value=listSignoutId;
  document.getElementById('listSignoutPin').value=pin;
  document.getElementById('listQuickSignoutForm').submit();
}
document.getElementById('listPinInput').addEventListener('keydown',e=>{if(e.key==='Enter'){e.preventDefault();confirmListSignout();}});
const ROLE_LABELS = {{ role_text_labels|tojson }};
window.ROLE_LABELS = ROLE_LABELS;
const TXT = {
  enter_id_first: {{ t.enter_id_first|tojson }},
  not_found_id: {{ t.not_found_id|tojson }},
  name: {{ t.name|tojson }},
  phone: {{ t.phone|tojson }},
  status: {{ t.status|tojson }},
  lookup_first: {{ t.lookup_first|tojson }},
  enter_pin: {{ t.enter_pin|tojson }},
  signout_prompt: {{ t.signout_prompt|tojson }},
  pin_empty: {{ t.pin_empty|tojson }},
  paid_until: {{ t.paid_until|tojson }},
  pin_wrong: {{ t.pin_wrong|tojson }},
  lookup_placeholder: {{ t.lookup_placeholder|tojson }},
  no_eligible_role: {{ t.no_eligible_role|tojson }},
  verify_pin_first: {{ t.verify_pin_first|tojson }},
  today_duties: {{ t.today_duties|tojson }},
  duty_completed: {{ t.duty_completed|tojson }},
  duty_auto_out: {{ t.duty_auto_out|tojson }},
  duty_active: {{ t.duty_active|tojson }},
  duty_pending: {{ t.duty_pending|tojson }},
  duty_place: {{ t.duty_place|tojson }},
  duty_role: {{ t.duty_role|tojson }},
  duty_time: {{ t.duty_time|tojson }},
  no_formal_duty: {{ t.no_formal_duty|tojson }},
  currently_checked_in: {{ t.currently_checked_in|tojson }},
  currently_can_checkin: {{ t.currently_can_checkin|tojson }},
  formal_duty_finished: {{ t.formal_duty_finished|tojson }},
  pin_search_again: {{ t.pin_search_again|tojson }},
  lookup_required_alert: {{ t.lookup_required_alert|tojson }},
  confirm_checkin: {{ t.confirm_checkin|tojson }},
  confirm_checkout: {{ t.confirm_checkout|tojson }},
  welcome_home: {{ t.welcome_home|tojson }},
  card_no_tip: {{ t.card_no_duty_tip|tojson }}
};

let verifiedLookupKey = null;
let lookupRequestSerial = 0;
let autoLookupTimer = null;
// 只有义工 PIN 输入框中的实际输入才触发自动验证。
let enteredVolunteerPin = '';
function currentLookupKey() {
  return JSON.stringify([
    document.getElementById('branch').value,
    document.getElementById('volunteer_id').value.trim(),
    document.getElementById('pin').value.trim()
  ]);
}
function invalidateLookup() {
  closeSigninModal();
  verifiedLookupKey = null;
  window.lastAttendanceLookup = null;
  document.getElementById('signOutBtn').style.display = 'none';
  document.getElementById('signoutRoleGroup').style.display = 'none';
  document.getElementById('assignment_id').value = '';
  document.getElementById('personBox').style.display = 'none';
  document.getElementById('lookupRetryRow').style.display = 'none';
  const roleSelect = document.getElementById('role');
  roleSelect.innerHTML = '';
  roleSelect.add(new Option(TXT.lookup_placeholder, ''));
  document.getElementById('signinRoleButtons').replaceChildren();
  document.getElementById('signinInlineHint').hidden=true;
  document.getElementById('signinInlineReminder').replaceChildren();
  document.getElementById('card_no').value = '';
  toggleCardNo();
}
async function lookupVolunteer() {
  clearTimeout(autoLookupTimer);
  invalidateLookup();
  const requestSerial = ++lookupRequestSerial;
  document.getElementById('lookupRetryRow').style.display = 'none';
  const lookupKey = currentLookupKey();
  const id = document.getElementById('volunteer_id').value.trim();
  const branch = document.getElementById('branch').value;
  let finalId;

  if (branch === "STW") {
    finalId = "STW-" + id;
  } else {
    finalId = id;
  }

  const box = document.getElementById('personBox');

  if (!id) {
    box.style.display = 'block';
    box.className = 'alert alert-danger';
    box.innerHTML = TXT.enter_id_first;
    return;
  }

  const pin = enteredVolunteerPin === pinInput.value.trim() ? enteredVolunteerPin : '';

  const formData = new FormData();
  formData.append('pin', pin);

  let data;
  try {
    const res = await fetch('/api/volunteer/' + encodeURIComponent(finalId), {
      method: 'POST',
      body: formData
    });
    if (!res.ok) throw new Error('HTTP ' + res.status);
    data = await res.json();
  } catch (error) {
    if (currentLookupKey() !== lookupKey || requestSerial !== lookupRequestSerial) return;
    box.style.display = 'block';
    box.className = 'alert alert-danger';
    box.textContent = LIST_LANG_ZH ? '查询暂时失败，请点击重新查询。' : 'Lookup failed. Please retry.';
    document.getElementById('lookupRetryRow').style.display = 'flex';
    return;
  }
  if (currentLookupKey() !== lookupKey || requestSerial !== lookupRequestSerial) return;
  box.style.display = 'block';

  if (data.ok) {

    box.className = 'alert alert-success';

    let html =
  `${TXT.name}：<b>${data.volunteer.姓名}</b>`;

    if (data.volunteer.pin_ok) {
       const phoneDigits = String(data.volunteer.电话号码 || '').replace(/\D/g, '');
       const displayPhone = /^0\d{8,10}$/.test(phoneDigits)
         ? phoneDigits.slice(0, 3) + '-' + phoneDigits.slice(3)
         : (data.volunteer.电话号码 || '-');
       html += `<br>${TXT.phone}：${displayPhone}`;

      const paidUntil = data.volunteer["月费已缴费至"];

      if (paidUntil && paidUntil !== "-") {
        html += `<br>${TXT.paid_until}：${paidUntil}`;
      }
    }

    if (data.today_assignments && data.today_assignments.length > 0) {
      const escapeDutyText = value => String(value ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
      html += `<hr><div class="today-duty-heading">${escapeDutyText(TXT.today_duties)}</div><div class="today-duty-list">`;
      data.today_assignments.forEach(a => {
        const mark = a.state === "completed" ? (a.auto_signed_out ? "⚠️ " + TXT.duty_auto_out : "✅ " + TXT.duty_completed) :
                     a.state === "active" ? "🟢 " + TXT.duty_active :
                     a.display_state === 'missed' ? (LIST_LANG_ZH ? '🔴 未签到' : '🔴 Missed') :
                     a.display_state === 'cutoff' ? (LIST_LANG_ZH ? '🟠 签到已截止' : '🟠 Check-in closed') :
                     a.display_state === 'unsigned' ? (LIST_LANG_ZH ? '🟠 尚未签到' : '🟠 Not checked in') : "🕒 " + TXT.duty_pending;
        const statusClass = a.state === 'active' ? 'active' : (a.state === 'completed' && a.auto_signed_out ? 'auto' : '');
        const start = formatListTime(a.start_time);
        const end = formatListTime(a.end_time);
        const match = start.match(/^(\\d{1,2}):(\\d{2})(am|pm)$/i);
        const minutes = match ? (Number(match[1]) % 12 + (match[3].toLowerCase() === 'pm' ? 12 : 0))*60 + Number(match[2]) : -1;
        const tone = a.role === '值班' && minutes >= 600 && minutes < 840 ? 'orange' : a.role === '值班' && minutes >= 840 && minutes < 1080 ? 'yellow' : '';
        const role = (window.ROLE_LABELS || {})[a.role] || a.role || '-';
        const title = a.assigned_place && a.assigned_place !== a.role && a.assigned_place !== role ? `${a.assigned_place} · ${role}` : role;
        html += `<div class="today-duty-card ${tone}">
          <div class="today-duty-top"><span class="today-duty-name">${escapeDutyText(title)}</span><span class="today-duty-status ${statusClass}">${escapeDutyText(mark)}</span></div>
          ${(start || end) ? `<div class="today-duty-time">${escapeDutyText(start || '-')} ～ ${escapeDutyText(end || '-')}</div>` : ''}
          </div>`;
      });
      html += '</div>';
    } else {
      html += `<br><hr><b style="color:#b02a37;">${TXT.no_formal_duty}</b>`;
    }

    const signOutBtn = document.getElementById('signOutBtn');
    const assignmentInput = document.getElementById('assignment_id');
    signOutBtn.style.display = 'none';
    assignmentInput.value = '';

    window.lastAttendanceLookup = data;
    const roleSelect = document.getElementById('role');
    roleSelect.innerHTML = '';
    if (pin && data.volunteer.pin_ok) {
      (data.eligible_roles || []).forEach(item => {
        const option = document.createElement('option');
        option.value = item.role;
        option.textContent = item.label;
        roleSelect.appendChild(option);
      });
    }
    if (!roleSelect.options.length) {
      const option = document.createElement('option');
      option.value = '';
      option.textContent = (pin && data.volunteer.pin_ok)
        ? (signinReceiptState(data).records.length ? listText('已有签到记录','Attendance recorded') : TXT.no_eligible_role)
        : TXT.verify_pin_first;
      roleSelect.appendChild(option);
    }
     renderSigninRoleButtons(data, !!(pin && data.volunteer.pin_ok));
    toggleCardNo();
    // 空 PIN 仅查看排班；填写 PIN 时必须验证正确才能操作。
    verifiedLookupKey = (pin && data.volunteer.pin_ok) ? lookupKey : null;
     const openRoles = data.open_roles || [];
     const outSelect = document.getElementById('signoutRole');
     outSelect.innerHTML = '';
     openRoles.forEach(r => outSelect.add(new Option(ROLE_LABELS[r] || r, r)));
     document.getElementById('signoutRoleGroup').style.display = 'none';
     updateSigninOnlyVisibility(false);
    if (data.attendance_action === 'signout') {
      signOutBtn.style.display = 'none';
      assignmentInput.value = data.current_assignment_id || '';
      html += `<br><hr><b style="color:#198754;">${TXT.currently_checked_in}</b>`;
    } else if (data.attendance_action === 'signin') {
      assignmentInput.value = data.current_assignment_id || '';
      if (!(data.volunteer.pin_ok && signinReceiptState(data).records.length)) {
        html += `<br><hr><b style="color:#0d6efd;">${TXT.currently_can_checkin}：${data.current_assignment_text || ''}</b>`;
      }
    } else if (data.attendance_action === 'completed') {
      html += `<br><hr><b style="color:#198754;">✅ ${TXT.formal_duty_finished}</b>`;
    }

    box.innerHTML = html;
    refreshRoleAction();
    if (!pin) {
      signOutBtn.style.display = 'none';
      html += `<br><span style="color:#666;">${TXT.pin_search_again}</span>`;
      box.innerHTML = html;
    }
    if (pin && !data.volunteer.pin_ok) {
      signOutBtn.style.display = 'none';
      html += `<br><b style="color:#842029;">${TXT.pin_wrong}</b>`;
      box.innerHTML = html;
    }

     if (pin && data.volunteer.pin_ok) {
      const activeField = document.activeElement;
      if (activeField && (activeField.id === 'pin' || activeField.id === 'volunteer_id')) activeField.blur();
      showCalendarClaim(box, finalId, pin, lookupKey);
      showSigninModal(data);
    }
  } else {
    box.className = 'alert alert-danger';
    updateSigninOnlyVisibility(false);
    window.lastAttendanceLookup = null;
    box.innerHTML = `${TXT.not_found_id}：${finalId}`;
  }
}

async function showCalendarClaim(box, number, pin, lookupKey) {
  try {
    const f=new FormData();f.set('number',number);f.set('pin',pin);
    const response=await fetch('/calendar/lookup',{method:'POST',body:f});
    const data=await response.json();
    if (!data.ok || data.status || currentLookupKey()!==lookupKey) return;
    const panel=document.createElement('div');
    panel.style.cssText='margin-top:14px;padding:14px;border:2px solid #a6d6b3;border-radius:12px;background:#f1fff4';
    const heading=document.createElement('div');heading.style.cssText='font-size:20px;font-weight:800;margin-bottom:8px';
    heading.textContent=LIST_LANG_ZH?'📅 '+data.year+'年日历：尚未领取':'📅 '+data.year+' calendar: Not collected';
    panel.appendChild(heading);
    const tip=document.createElement('div');tip.style.cssText='margin-bottom:10px;font-size:15px';
    tip.textContent=LIST_LANG_ZH?'领取日历后再点击登记；不影响正常签到。':'Record only after collecting; check-in is unaffected.';
    panel.appendChild(tip);
    for (const [status,label] of [['claimed',LIST_LANG_ZH?'✅ 已领取1本':'✅ Collected one'],['declined',LIST_LANG_ZH?'⚪ 不需要':'⚪ Not needed']]) {
      const btn=document.createElement('button');btn.type='button';btn.textContent=label;
      btn.style.cssText='padding:11px 13px;margin:3px;border:0;border-radius:10px;background:'+(status==='claimed'?'#248a4a':'#69766c')+';color:white;font-size:17px;font-weight:bold';
      btn.addEventListener('click',async()=>{
        if(currentLookupKey()!==lookupKey)return;
        panel.querySelectorAll('button').forEach(b=>b.disabled=true);
        try {const post=new FormData();post.set('number',number);post.set('pin',pin);post.set('status',status);
          const r=await fetch('/calendar/personal',{method:'POST',body:post});const x=await r.json();
          heading.textContent=x.message;
          if(x.ok){panel.querySelectorAll('button').forEach(b=>b.remove());return;}
        }catch(e){heading.textContent=LIST_LANG_ZH?'网络异常，请重新查询确认':'Network error; please check again';}
        panel.querySelectorAll('button').forEach(b=>b.disabled=false);
      });panel.appendChild(btn);
    }
    box.appendChild(panel);
  }catch(e){/* 日历服务异常不影响签到 */}
}

function roleSortMinutes(value) {
  const match = String(value || '').trim().match(/^(\d{1,2}):(\d{2})\s*(am|pm)?/i);
  if (!match) return 9999;
  let hour = Number(match[1]);
  if (match[3]) hour = hour % 12 + (match[3].toLowerCase() === 'pm' ? 12 : 0);
  return hour * 60 + Number(match[2]);
}

// 智能排序仅影响岗位显示；最终签到仍由原有表单和后台校验。
function closeSigninModal(){document.getElementById('signinModal').style.display='none';}
function signinModalNowMinutes(){
  const parts = new Intl.DateTimeFormat('en-GB',{timeZone:'Asia/Kuala_Lumpur',hour:'2-digit',minute:'2-digit',hourCycle:'h23'}).formatToParts(new Date());
  return Number(parts.find(p=>p.type==='hour').value)*60+Number(parts.find(p=>p.type==='minute').value);
}
function appendMissedSigninNotice(holder,data){
  const rows=data.today_assignments||[];
  const now=signinModalNowMinutes();
  const missed=[...new Set(rows.filter(a=>{
    if(a.state!=='pending')return false;
    if(a.role==='值班' && (data.eligible_duty_assignment_ids||[]).includes(Number(a.id)))return false;
    if(rows.some(b=>b.role===a.role && b.state!=='pending'))return false;
    if((data.open_roles||[]).includes(a.role))return false;
    const end=a.role==='佛台'||a.role==='整理佛台' ? data.altar_cutoff_minutes : roleSortMinutes(a.end_time);
    return Number.isFinite(end)&&end<1440&&now>=end;
  }).map(a=>a.role))];
  if(!missed.length)return;
  const note=document.createElement('p');note.className='signin-missed-note';
  note.textContent=LIST_LANG_ZH?'⚠️ 今日尚未签到：'+missed.join('、')+'。如已完成服务但忘记签到，请通知负责人协助补录。':'⚠️ No check-in recorded today: '+missed.map(r=>ROLE_LABELS[r]||r).join(', ')+'. If you served, please inform the person in charge.';
  holder.appendChild(note);
}
function appendSigninShifts(button,item,cls){
  (item.shifts||[]).forEach(shift=>{
    const detail=document.createElement('span');detail.className=cls;
    detail.textContent=[shift.assigned_place,[shift.start_time,shift.end_time].filter(Boolean).join(' ～ ')].filter(Boolean).join(' · ');
    button.appendChild(detail);
  });
}
// 仅根据真实 attendance 记录提示，不将排班当作签到凭证。
function signinReceiptState(data){
  const records=Array.isArray(data.attendance_receipts)?data.attendance_receipts:[];
  return {records,active:records.some(r=>r.active)};
}
function appendSigninReceipt(holder,data,hasChoices){
  const {records,active}=signinReceiptState(data);
  if(!records.length)return;
  const card=document.createElement('div');card.className='signin-record-card';
  card.setAttribute('role','status');
  const heading=document.createElement('strong');
  heading.textContent=active?listText('✅ 您已成功签到','✅ You are already checked in'):listText('✅ 您已有签退记录','✅ You have checked out');
  card.appendChild(heading);
  const name=document.createElement('div');
  name.textContent=listText('姓名：','Name: ')+(data.volunteer.姓名||'');
  card.appendChild(name);
  // 在值班中的记录优先，其他历史记录保留，避免混淆多岗位或分段值班。
  [...records].sort((a,b)=>Number(b.active)-Number(a.active)).forEach(record=>{
    const row=document.createElement('div');row.className='signin-record-row';
    const role=document.createElement('b');
    role.textContent=(ROLE_LABELS[record.role]||record.role||'')+' · '+(record.active?listText('🟢 值班中','🟢 On duty'):listText('✅ 已签退','✅ Checked out'));
    row.appendChild(role);
    const places=(record.places||[]).filter(Boolean);
    if(places.length){
      const place=document.createElement('div');
      place.textContent=listText('安排地点：','Assigned place: ')+places.join('、');
      row.appendChild(place);
    }
    if(record.start_time){
      const start=document.createElement('div');start.textContent=listText('签到时间：','Check-in: ')+formatListTime(record.start_time);row.appendChild(start);
    }
    if(!record.active&&record.end_time){
      const end=document.createElement('div');end.textContent=listText('签退时间：','Check-out: ')+formatListTime(record.end_time);row.appendChild(end);
    }
    card.appendChild(row);
  });
  const note=document.createElement('div');
  note.textContent=hasChoices?listText('已签到的岗位无需重复签到。其他岗位可在下方选择。','No need to repeat a check-in. Other roles are available below.'):listText('已有记录，无需重复签到。','Your attendance is recorded. No need to check in again.');
  card.appendChild(note);
  holder.appendChild(card);
}
function showSigninModal(data, passkeySubmit=null){
  if (!data || (!passkeySubmit && verifiedLookupKey !== currentLookupKey()) || !data.volunteer.pin_ok || document.getElementById('volunteerSigninForm').dataset.volBusy) return;
  const title=document.getElementById('signinModalTitle');
  const content=document.getElementById('signinModalContent');
  content.replaceChildren();
  const status=document.getElementById('signinSubmitStatus');
  document.getElementById('signinModalActions').prepend(status);
  status.textContent = '';
  const modal=document.getElementById('signinModal');
  const now=signinModalNowMinutes();
  const defaults={'卫生':'08:00','佛台':'08:00','供花':'08:00','供果':'08:00','供台':'06:00','膳食':'08:00','佛学班':'10:00'};
  const choices=(data.eligible_roles||[]).map((item,index)=>{
    const shifts=(data.today_assignments||[]).filter(a=>a.role===item.role && a.state==='pending' && (item.role!=='值班'||(data.eligible_duty_assignment_ids||[]).includes(Number(a.id))));
    shifts.sort((a,b)=>roleSortMinutes(a.start_time)-roleSortMinutes(b.start_time));
    const shift=shifts[0];
    const start=shift?roleSortMinutes(shift.start_time):roleSortMinutes(defaults[item.role]);
    const end=shift?roleSortMinutes(shift.end_time):9999;
    const current=now>=start && now<end;
    return {...item,shift,shifts,index,start,current,distance:current?0:Math.abs(now-start)};
  }).sort((a,b)=>Number(b.current)-Number(a.current)||a.distance-b.distance||a.index-b.index);
  const receipt=signinReceiptState(data);
  const cancel=document.querySelector('#signinModalActions .signin-modal-cancel');
  if(cancel){
    const acknowledged=receipt.records.length>0 && !choices.length;
    cancel.textContent=acknowledged?listText('确定','OK'):listText('暂不签到','Not now');
    cancel.classList.toggle('confirmed',acknowledged);
  }
  if(passkeySubmit){
    const identity=document.createElement('p');
    identity.className='signin-modal-hint';
    identity.textContent=listText('已验证义工：','Verified volunteer: ')+data.volunteer.姓名;
    content.appendChild(identity);
  }
  appendSigninReceipt(content,data,choices.length>0);
  appendMissedSigninNotice(content,data);
  if (!choices.length){
    const cutoff=(data.today_assignments||[]).some(a=>a.role==='值班' && a.display_state==='cutoff');
    title.textContent=receipt.records.length
      ? (receipt.active?listText('签到状态确认','Check-in status'):listText('签退状态确认','Check-out status'))
      : (cutoff?listText('⚠️ 值班签到已截止','⚠️ Duty check-in closed'):listText('⚠️ 当前没有可签到岗位','⚠️ No eligible roles'));
    if(cutoff&&receipt.records.length){
      const note=document.createElement('p');note.className='signin-missed-note';
      note.textContent=listText('⚠️ 另有值班时段已超过签到截止时间。','⚠️ Another duty shift is closed for check-in.');
      content.appendChild(note);
    }
    modal.style.display='flex';return;
  }
  title.textContent=receipt.records.length?listText('请选择其他签到岗位','Choose another role'):listText('请选择签到岗位','Choose a role');
  const hint=document.createElement('p');
  hint.className='signin-modal-hint';
  hint.textContent=listText('值班请先填写义工卡号，再确认签到。其他岗位直接点击签到。','For duty, enter your card number first. For other roles, tap to check in.');
  content.appendChild(hint);
  const openRoles=(data.open_roles||[]);
  choices.forEach(item=>{
    const btn=document.createElement('button');btn.type='button';btn.className='signin-modal-choice';if(!passkeySubmit)btn.dataset.volLock='volunteerSigninForm';
    const icons={'卫生':'🧹','佛台':'🙏','值班':'🏠','供台':'🌸','供花':'💐','供果':'🍎','膳食':'🍽️','佛学班':'📖'};
    const label=document.createElement('span');
    label.textContent=(icons[item.role]||'✅')+' '+item.label;
    btn.appendChild(label);
    appendSigninShifts(btn,item,'shift-details');
    const rolesToClose=openRoles.filter(role=>!(role==='值班'&&item.role==='供台')&&!(role==='供台'&&item.role==='值班'));
    if(rolesToClose.length){
      const notice=document.createElement('span');
      notice.className='shift-details';
      notice.textContent=LIST_LANG_ZH
        ? '选择后将自动结束「'+rolesToClose.map(r=>ROLE_LABELS[r]||r).join('、')+'」签到。'
        : 'Choosing this role will automatically check out of '+rolesToClose.map(r=>ROLE_LABELS[r]||r).join(', ')+'.';
      btn.appendChild(notice);
    }
    const action=document.createElement('span');
    action.className='role-action';
    action.textContent=LIST_LANG_ZH?'✅ 点击签到':'✅ Tap to check in';
    btn.appendChild(action);
    if(item.role==='值班'){
      const label=document.createElement('label');label.htmlFor='signinModalCardNumber';label.className='signin-card-label';
      label.textContent=listText('① 请输入义工卡号码（必填）','① Enter volunteer card number (required)');content.appendChild(label);
      const input=document.createElement('input');input.id=label.htmlFor;input.type='text';input.className='form-input';
      input.placeholder=document.getElementById('card_no').placeholder;input.value=document.getElementById('card_no').value;
      input.autocomplete='off';input.inputMode='numeric';input.setAttribute('aria-describedby','signinModalCardWarning');content.appendChild(input);
      const warning=document.createElement('p');warning.id='signinModalCardWarning';warning.className='signin-missed-note';warning.hidden=true;warning.setAttribute('role','alert');
      warning.textContent=LIST_LANG_ZH?'请先填写义工卡号':'Please enter your volunteer card number.';content.appendChild(warning);
      btn.dataset.dutyCardAction='true';
      input.addEventListener('input',()=>{document.getElementById('card_no').value=input.value;warning.hidden=true;warning.style.display='none';input.removeAttribute('aria-invalid');updateDutyCardActions();});
    }
    btn.addEventListener('click',()=>passkeySubmit ? passkeySubmit(item) : submitSigninRole(item));
    content.appendChild(btn);
  });
  modal.style.display='flex';
  updateDutyCardActions();
}
function updateDutyCardActions(){
  const ready=!!document.getElementById('card_no').value.trim();
  document.querySelectorAll('[data-duty-card-action]').forEach(btn=>{
    btn.classList.toggle('signin-card-needed',!ready);
    btn.querySelector('.role-action').textContent=ready?listText('② 确认签到','② Confirm check-in'):listText('① 请先输入义工卡号码','① Enter card number first');
  });
}
function promptDutyCard(input,warning){
  warning.hidden=false;warning.style.display='block';
  input.setAttribute('aria-invalid','true');
  alert(listText('⚠️ 请先输入义工卡号码！填写后再按确认签到。','Please enter your volunteer card number before confirming check-in.'));
  input.focus();input.scrollIntoView({block:'center'});
}
function submitSigninRole(item){
  if(!item)return;
  if(verifiedLookupKey!==currentLookupKey()){closeSigninModal();alert(TXT.lookup_required_alert);return;}
  const form=document.getElementById('volunteerSigninForm');
  if(form.dataset.volBusy)return;
  document.getElementById('role').value=item.role;
  toggleCardNo();
  refreshRoleAction();
  const card=document.getElementById('card_no');
  if(item.role==='值班'&&!card.value.trim()){
    const modalCard=document.getElementById('signinModalCardNumber');
    if(document.getElementById('signinModal').style.display==='flex'&&modalCard){promptDutyCard(modalCard,document.getElementById('signinModalCardWarning'));return;}
    closeSigninModal();
    promptDutyCard(card,document.getElementById('cardNoWarning'));
    return;
  }
  const status=document.getElementById('signinSubmitStatus');
  if(document.getElementById('signinModal').style.display==='none'){
    document.getElementById('signinInlineStatus').appendChild(status);
  }
  form.dataset.volConfirmed='true';
  try{document.getElementById('signinSubmit').click();}
  finally{delete form.dataset.volConfirmed;}
}

function renderSigninRoleButtons(data, verified) {
  const holder = document.getElementById('signinRoleButtons');
  holder.replaceChildren();
  const reminder=document.getElementById('signinInlineReminder');reminder.replaceChildren();
  if (!verified) return;
  appendSigninReceipt(reminder,data,(data.eligible_roles||[]).length>0);
  appendMissedSigninNotice(reminder,data);
  const roles = (data.eligible_roles || []).map((item, index) => {
    const shifts = (data.today_assignments || []).filter(a => a.role === item.role && a.state === 'pending' && (item.role !== '值班' || (data.eligible_duty_assignment_ids || []).includes(Number(a.id))));
    const shift = shifts.sort((a,b) => roleSortMinutes(a.start_time) - roleSortMinutes(b.start_time))[0];
    const defaultStarts = {'卫生':'08:00','佛台':'08:00','供花':'08:00','供果':'08:00','供台':'06:00','膳食':'08:00','佛学班':'10:00'};
    return {...item, index, shift, shifts, sortTime:shift ? roleSortMinutes(shift.start_time) : roleSortMinutes(defaultStarts[item.role])};
  }).sort((a,b) => a.sortTime - b.sortTime || a.index - b.index);
  roles.forEach(item => {
    const button = document.createElement('button');
    button.type = 'button'; button.className = 'signin-role-button'; button.dataset.volLock='volunteerSigninForm';
    const title = document.createElement('span');
    title.textContent = ({'卫生':'🧹 ','佛台':'🙏 ','值班':'🏠 ','供台':'🌸 ','供花':'💐 ','供果':'🍎 ','膳食':'🍽️ ','佛学班':'📖 '}[item.role] || '✅ ') + item.label;
    button.appendChild(title);
    appendSigninShifts(button,item,'role-time');
    const action = document.createElement('span'); action.className='role-action';
    action.textContent = LIST_LANG_ZH ? '✅ 点击签到' : '✅ Tap to check in';
    button.appendChild(action);
    if(item.role==='值班')button.dataset.dutyCardAction='true';
    button.addEventListener('click', () => {
      if (verifiedLookupKey !== currentLookupKey()) {alert(TXT.lookup_required_alert);return;}
      submitSigninRole(item);
    });
    holder.appendChild(button);
  });
  updateDutyCardActions();
  document.getElementById('signinInlineHint').hidden = !roles.length;
  if (!roles.length && !signinReceiptState(data).records.length) holder.textContent = TXT.no_eligible_role;
}

function updateClock(){

    const now = new Date();

    const text = new Intl.DateTimeFormat(
        "en-MY",
        {
            timeZone:"Asia/Kuala_Lumpur",
            hour:"2-digit",
            minute:"2-digit",
            second:"2-digit",
            hour12:true
        }
    ).format(new Date());

    document.getElementById("clock").innerText=text;

}

updateClock();

setInterval(updateClock,1000);

function toggleBranch() {
  const btn = document.getElementById("branch_btn");
  const branch = document.getElementById("branch");

  if (branch.value === "CHE") {
    branch.value = "STW";
    clearTimeout(autoLookupTimer);
    invalidateLookup();
    btn.innerText = "STW";
    btn.className = "btn-tool btn-danger branch-btn";
  } else {
    branch.value = "CHE";
    clearTimeout(autoLookupTimer);
    invalidateLookup();
    btn.innerText = "CHE";
    btn.className = "btn-tool btn-success branch-btn";
  }
}

function updateSigninOnlyVisibility(isSigningOut) {
  const fields = document.getElementById('signinOnlyFields');
  const tip = document.getElementById('signinOnlyTip');
  if (fields) fields.style.display = isSigningOut ? 'none' : '';
  if (tip) tip.style.display = isSigningOut ? 'none' : '';
}

function refreshRoleAction() {
  const data = window.lastAttendanceLookup;
  if (!data || !data.ok) return;
  const role = document.getElementById('role').value;
  const pinEntered = !!document.getElementById('pin').value.trim();
  const pinValid = !pinEntered || (verifiedLookupKey === currentLookupKey() && data.volunteer.pin_ok);
  const signout = document.getElementById('signOutBtn');
  const assignmentInput = document.getElementById('assignment_id');
  signout.style.display = 'none';
  assignmentInput.value = '';
  if (!pinValid || !pinEntered) return;
  if (!role || !(data.eligible_roles || []).some(item => item.role === role)) return;
  // 已完成某一轮值班，不影响同一天其他岗位签到。
  const pending = (data.today_assignments || []).find(a => a.role === role && a.state === 'pending' &&
       (role !== '值班' || (data.eligible_duty_assignment_ids || []).includes(Number(a.id))));
  if (pending && pending.id && !pending.display_only) assignmentInput.value = pending.id;
}

function toggleCardNo() {
    // 岗位改变后，不沿用另一岗位的排班编号。
    document.getElementById("assignment_id").value = "";
    const data = window.lastAttendanceLookup;
    const hasDuty = data && data.volunteer && data.volunteer.pin_ok && (data.eligible_roles || []).some(item => item.role === "值班");
    const group = document.getElementById("card_no_group");

    if (hasDuty) {
        group.style.display = "block";
    } else {
        group.style.display = "none";
    }
    document.getElementById("cardNoWarning").style.display = "none";

}

function toggleAdminBox() {
  const box = document.getElementById("adminBox");

  if (box.style.display === "none") {
    box.style.display = "block";
  } else {
    box.style.display = "none";
  }
}

function quickSignIn() {
  if (!document.getElementById('volunteerSigninForm').dataset.volConfirmed) return false;
  if (verifiedLookupKey !== currentLookupKey()) {
    alert(TXT.lookup_required_alert);
    return false;
  }
  const pin = document.getElementById('pin').value.trim();

  if (!pin) {
    alert(TXT.enter_pin);
    return false;
  }

  const card = document.getElementById('card_no');
  if (document.getElementById('role').value === '值班' && !card.value.trim()) {
    promptDutyCard(card,document.getElementById('cardNoWarning'));
    return false;
  }
  if (document.getElementById('role').value !== '值班') card.value = '';

  const idInput = document.getElementById("volunteer_id");
  const rawId = idInput.value.trim();
  const branch = document.getElementById("branch").value;

  if (branch === "STW" && rawId && !rawId.toUpperCase().startsWith("STW")) {
    idInput.value = "STW-" + rawId;
  }

  return true;
}

let pendingSignOutId = "";

function submitQuickSignOut() {
  if (verifiedLookupKey !== currentLookupKey()) {
    alert(TXT.lookup_required_alert);
    return;
  }
  const pin = document.getElementById('pin').value.trim();
  const volunteerId = document.getElementById("volunteer_id").value.trim();

  if (!volunteerId) {
    alert(TXT.enter_id_first);
    return;
  }

  const branch = document.getElementById("branch").value;

  pendingSignOutId = volunteerId;

  if (
    branch === "STW" &&
    volunteerId &&
    !volunteerId.toUpperCase().startsWith("STW")
  ) {
    pendingSignOutId = "STW-" + volunteerId;
  }

  // 查询时已验证 PIN；直接提交，后台 sign_out() 仍会再次验证。
  document.getElementById('signout_volunteer_id').value = pendingSignOutId;
  document.getElementById('signout_pin').value = pin;
  document.getElementById('signout_assignment_id').value = '';
  document.getElementById('signout_role').value = document.getElementById('signoutRole').value || '';
  document.getElementById('quickSignOutForm').submit();
}

function closeSignOutDialog() {
  document.getElementById("signOutDialog").style.display = "none";
}

function confirmSignOut() {
  const pin = document.getElementById("dialog_pin").value.trim();

  if (!pin) {
    alert("请输入 PIN");
    document.getElementById("dialog_pin").focus();
    return;
  }

  document.getElementById("signout_volunteer_id").value = pendingSignOutId;
  document.getElementById("signout_pin").value = pin;
  document.getElementById("signout_assignment_id").value =
      document.getElementById("assignment_id").value || "";

  document.getElementById("quickSignOutForm").submit();
}

function toggleDialogPin(cb) {
  const input = document.getElementById("dialog_pin");
  input.type = cb.checked ? "text" : "password";
}

const signinSuccessNotice = document.getElementById('signinSuccessNotice');
if (signinSuccessNotice) {
  document.getElementById('signinFormCard').style.display = 'none';
  signinSuccessNotice.scrollIntoView({block:'center'});
}
setTimeout(() => {
  document.querySelectorAll('.alert-success').forEach(el => {
    if (el.id !== 'personBox') {
      el.style.display = 'none';
    }
  });
}, 10000);

const volunteerIdInput = document.getElementById('volunteer_id');
const pinInput = document.getElementById('pin');

if (volunteerIdInput && pinInput) {
  volunteerIdInput.addEventListener('keydown', function(e) {
    if (e.key === 'Enter') {
      e.preventDefault();
      pinInput.focus();
    }
  });
}

window.addEventListener("load", function() {
  pinInput.value = "";
  document.getElementById("admin_pin").value = "";
  ['volunteer_id', 'pin'].forEach(id => {
    document.getElementById(id).addEventListener('input', function(event) {
      if (this === pinInput && event.isTrusted && document.activeElement === pinInput) {
        enteredVolunteerPin = pinInput.value.trim();
      }
      clearTimeout(autoLookupTimer);
      invalidateLookup();
      const number = document.getElementById('volunteer_id').value.trim();
      const pin = pinInput.value.trim();
      if (number && pin && pin === enteredVolunteerPin) {
        autoLookupTimer = setTimeout(() => {
          if (document.getElementById('volunteer_id').value.trim() === number &&
              document.getElementById('pin').value.trim() === pin) lookupVolunteer();
        }, 1000);
      }
    });
  });

  // 手机首次打开签到首页：定位编号区域，不主动弹出键盘。
  const navigation = performance.getEntriesByType('navigation')[0];
  if (window.matchMedia('(max-width:700px)').matches &&
      !signinSuccessNotice && !document.querySelector('[data-vol-result], .alert-danger') &&
      !window.location.hash && !window.location.search &&
      (!navigation || navigation.type === 'navigate') &&
      !volunteerIdInput.value.trim() &&
      (document.activeElement === document.body || document.activeElement === document.documentElement) &&
      window.scrollY < 10) {
    document.getElementById('signinFormCard').scrollIntoView({block:'start', behavior:'instant'});
  }

  toggleCardNo();
  document.getElementById('card_no').addEventListener('input', function() {
    if (this.value.trim()) document.getElementById('cardNoWarning').style.display = 'none';
    this.removeAttribute('aria-invalid');
    updateDutyCardActions();
  });
});
window.addEventListener('pageshow', event => {
  if (!event.persisted) return;
  clearTimeout(autoLookupTimer);
  ++lookupRequestSerial;
  enteredVolunteerPin = pinInput.value = '';
  document.getElementById('admin_pin').value = '';
  document.getElementById('adminBox').style.display = 'none';
  invalidateLookup();
});
</script>

<div id="signOutDialog" class="dialog-mask" style="display:none;">

    <div class="dialog-card">

        <h2 class="section-title">
            {{ t.confirm_signout }}
        </h2>

        <div class="page-subtitle">
            {{ t.enter_volunteer_pin }}
        </div>

        <div class="form-group">

            <input
                id="dialog_pin"
                class="form-input"
                type="password"
                placeholder="{{ t.enter_pin_for_checkout }}">

        </div>

        <label style="display:flex;align-items:center;gap:10px;margin-bottom:20px;">

            <input
                type="checkbox"
                onchange="toggleDialogPin(this)">

            {{ t.show_pin }}

        </label>

        <div class="btn-row">

            <button
                class="btn-tool btn-secondary"
                onclick="closeSignOutDialog()">

                {{ t.cancel }}

            </button>

            <button
                class="btn-tool btn-danger"
                onclick="confirmSignOut()">

                {{ t.confirm_checkout }}

            </button>

        </div>

    </div>

</div>

</body>
</html>
"""


EDIT_PAGE = """
<!doctype html>
<html lang="{{ t.html_lang }}">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>{{ t.edit_title }}</title>

  <link rel="stylesheet" href="{{ url_for('static', filename='css/toolbox.css') }}">
</head>

<body>

<div class="page">

  <div class="card">

    <h1 class="page-title">✏️ {{ t.edit_title }}</h1>

    <div class="summary-grid">
      <div class="summary-box">
        <div class="summary-title">{{ t.name }}</div>
        <div class="summary-value">{{ record.get('姓名','') }}</div>
      </div>

      <div class="summary-box">
        <div class="summary-title">{{ t.date }}</div>
        <div class="summary-value">{{ record.get('日期','') }}</div>
      </div>
    </div>

    <form method="post" action="{{ url_for('save_edit', lang=lang) }}">
      <input type="hidden" name="row_number" value="{{ row_number }}">

      <div class="form-group">
        <label class="form-label">{{ t.role }}</label>
        <select class="form-input" name="role" required>
          {% for role in roles %}
            <option value="{{ role }}"
              {% if role == record.get('岗位') %}selected{% endif %}>
              {{ role_label(role) }}
            </option>
          {% endfor %}
        </select>
      </div>

      <div class="form-group">
        <label class="form-label">{{ t.card_no_label }}</label>
        <input
          class="form-input"
          type="text"
          name="card_no"
          value="{{ record.get('card_no','') }}"
          placeholder="{{ t.card_no_placeholder }}"
        >
      </div>

      <div class="form-group">
        <label class="form-label">{{ t.start_time }}</label>
        <input
          class="form-input"
          name="start_time"
          value="{{ record.get('开始时间','') }}"
          placeholder="10:00am"
        >
      </div>

      <div class="form-group">
        <label class="form-label">{{ t.end_time }}</label>
        <input
          class="form-input"
          name="end_time"
          value="{{ record.get('结束时间','') }}"
        >
      </div>

      <div class="form-group">
        <label class="form-label">{{ t.remark }}</label>
        <input
          class="form-input"
          name="remark"
          value="{{ record.get('备注','') }}"
        >
      </div>

      <div class="btn-row">
        <button class="btn-tool btn-success" type="submit">
          {{ t.save_edit }}
        </button>
      </div>

    </form>

    <hr>

    <form method="post"
          action="{{ url_for('delete_edit', lang=lang) }}"
          onsubmit="return confirm({{ t.delete_confirm|tojson }});">

      <input type="hidden" name="row_number" value="{{ row_number }}">

      <div class="form-group">
        <label class="form-label">{{ t.admin_pin }}</label>
        <input
          class="form-input"
          type="password"
          name="pin"
          placeholder="{{ t.pin_placeholder }}"
          required
        >
      </div>

      <div class="btn-row">
        <button class="btn-tool btn-danger" type="submit">
          {{ t.delete_record }}
        </button>
      </div>

    </form>

    <div class="btn-row">
      <a class="btn-tool btn-secondary"
         href="{{ url_for('index', lang=lang) }}">
        {{ t.back_home }}
      </a>
    </div>

  </div>

</div>

</body>
</html>
"""


PIN_PAGE = """
<!doctype html>
<html lang="{{ t.html_lang }}">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">

<title>{{ t.change_pin_title }}</title>

<link rel="stylesheet"
      href="{{ url_for('static', filename='css/toolbox.css') }}">

</head>

<body>

<div class="page">

    <div class="card">

        <h1 class="page-title">
            🔑 {{ t.change_pin_title }}
        </h1>

        <div class="page-subtitle">
            为了帐号安全，请定期更换 PIN。
        </div>

        {% with messages = get_flashed_messages(with_categories=true) %}
            {% for category, message in messages %}
                <div class="alert {{ 'alert-success' if category == 'ok' else 'alert-danger' }}">
                    {{ message }}
                </div>
            {% endfor %}
        {% endwith %}

        <form method="post">

            <div class="form-group">
                <label class="form-label">
                    {{ t.enter_id }}
                </label>

                <input
                    class="form-input"
                    name="id"
                    inputmode="numeric"
                    placeholder="{{ t.enter_id }}"
                    required>
            </div>

            <div class="form-group">
                <label class="form-label">
                    {{ t.old_pin }}
                </label>

                <input
                    class="form-input"
                    name="old"
                    type="password"
                    inputmode="numeric"
                    placeholder="{{ t.old_pin }}"
                    required>
            </div>

            <div class="form-group">
                <label class="form-label">
                    {{ t.new_pin }}
                </label>

                <input
                    class="form-input"
                    name="new"
                    type="password"
                    inputmode="numeric"
                    placeholder="{{ t.new_pin }}"
                    required>
            </div>

            <div class="form-group">
                <label class="form-label">
                    {{ t.confirm_new_pin }}
                </label>

                <input
                    class="form-input"
                    name="confirm"
                    type="password"
                    inputmode="numeric"
                    placeholder="{{ t.confirm_new_pin }}"
                    required>
            </div>

            <div class="btn-row">

                <button
                    class="btn-tool btn-success"
                    type="submit">

                    {{ t.save }}

                </button>

            </div>

        </form>

        <div class="btn-row">

            <a
                class="btn-tool btn-secondary"
                href="{{ url_for('index') }}">

                {{ t.back_home }}

            </a>

        </div>

    </div>

</div>

</body>
</html>
"""

# =========================
# 7) 路由
# =========================
@app.route("/")
def index():
    auto_signout_unfinished_today()
    stats = get_today_stats()

    from zoneinfo import ZoneInfo
    from datetime import datetime

    now = datetime.now(ZoneInfo("Asia/Kuala_Lumpur"))

    weekday_map = {
        0: "星期一",
        1: "星期二",
        2: "星期三",
        3: "星期四",
        4: "星期五",
        5: "星期六",
        6: "星期日",
    }

    today_text = (now.strftime("%Y年%m月%d日") + " " + weekday_map[now.weekday()]
                  if get_lang() == "zh" else now.strftime("%d %B %Y (%A)"))
    malaysia_time = now.strftime("%I:%M %p")

    special_day_info = get_special_day_info(now.date())

    lunar_text = special_day_info.get("lunar_text", "")

    special_names = special_day_info.get("special_names", [])
    buddhist_day = " / ".join(special_names)

    # 日历卡片仅在负责人开启领取期间显示；查询失败时不影响签到。
    try:
        calendar_is_open = bool(db_query(
            "SELECT 1 FROM calendar_campaigns WHERE is_open = true LIMIT 1",
            fetchone=True,
        ))
    except Exception:
        calendar_is_open = False

    # 念经须知为辅助信息，异常不阻断签到。
    try:
        scripture_limits = get_scripture_limits(now.date())
    except Exception:
        app.logger.exception("Unable to load scripture limits")
        scripture_limits = []

    response = make_response(render_template_string(
        PAGE,
        passkey_available=passkey_enabled(),
        scripture_limits=scripture_limits,
        book_notice_remaining_ms=_book_notice_remaining_ms(),
        calendar_is_open=calendar_is_open,
        t=get_text(),
        roles=ROLES,
        role_label=role_label,
        role_text_labels={r: role_label(r) for r in ROLES},
        today_count=stats["total"],
        today_date=now_date_str(),
        not_out=stats["open"],
        done_out=stats["finished"],

        today_text=today_text,
        lunar_text=lunar_text,
        buddhist_day=buddhist_day,
        malaysia_time=malaysia_time,
    ))
    # 公告属于当前成功签到的响应，不允许浏览器或代理缓存复用。
    if any(category == _BOOK_NOTICE_CATEGORY
           for category, _ in get_flashed_messages(with_categories=True)):
        response.headers["Cache-Control"] = "no-store, private"
    return response

@app.before_request
def _attendance_speed_start():
    if request.path in ("/", "/signin", "/signout") or request.path.startswith("/api/volunteer/"):
        request.environ["attendance_speed_start"] = time.perf_counter()


@app.after_request
def _attendance_speed_report(response):
    started = request.environ.get("attendance_speed_start")
    if started is not None:
        elapsed_ms = (time.perf_counter() - started) * 1000
        route = "/api/volunteer/<id>" if request.path.startswith("/api/volunteer/") else request.path
        app.logger.info("[ATTENDANCE_SPEED] route=%s status=%s elapsed_ms=%.1f", route, response.status_code, elapsed_ms)
        response.headers["Server-Timing"] = f"app;dur={elapsed_ms:.1f}"
    return response


@app.route("/api/today-attendance-stats")
def today_attendance_stats():
    """签到首页刷新：先执行原有到时自动签退，再读取统计。"""
    auto_signout_unfinished_today()
    stats = get_today_stats()
    return jsonify({"date": now_date_str(), **stats})


@app.route("/api/today-attendance-list")
def today_attendance_list():
    """只读名单；按岗位记录显示，不公开编号、电话或 PIN。"""
    rows = load_today_attendance_list()
    return jsonify({"rows": [{
        "id": r["id"], "name": r.get("name") or "",
        "role_label": role_label(r.get("role") or ""),
        "start_time": r.get("start_time") or "",
        "end_time": r.get("end_time") or "",
        "open": not bool(r.get("end_time")),
    } for r in rows]})


@app.route("/quick-list-signout", methods=["POST"])
def quick_list_signout():
    flash("义工无需手动签退，系统会按岗位时间自动结束。", "bad")
    return redirect(url_for("index"))

    """凭本人 PIN 精确签退所点击的一笔记录；复用原有双表事务。"""
    auto_signout_unfinished_today()
    try:
        row_id = int(request.form.get("row_number") or 0)
    except (TypeError, ValueError):
        row_id = 0
    if row_id <= 0:
        flash("签退记录无效。", "bad")
        return redirect(url_for("index"))
    row = db_query("""
        select volunteer_id from attendance
        where id=%s and date=%s and (end_time is null or end_time='')
    """, (row_id, now_date_str()), fetchone=True)
    if not row:
        flash("这笔记录已经签退或不存在。", "bad")
        return redirect(url_for("index"))
    ok, msg = sign_out(str(row["volunteer_id"]), request.form.get("pin", ""), attendance_id=row_id)
    flash((f"{msg}｜签退时间：{now_time_str()}" if ok else msg), "ok" if ok else "bad")
    return redirect(url_for("index"))


@app.route("/signin", methods=["POST"])
def do_sign_in():
    auto_signout_unfinished_today()

    home = url_for("index")
    response = jsonify(next=home) if request.headers.get("X-Volunteer-Submit") == "1" else redirect(home)
    volunteer_id = request.form.get("volunteer_id", "").strip()
    role = request.form.get("role", "").strip()
    if role == "值班" and not request.form.get("card_no", "").strip():
        flash("签到未完成，请先填写义工卡号。" if get_lang() == "zh" else "Check-in incomplete. Enter your volunteer card number.", "signin_failed")
        return response
    # 三种岗位限制由 attendance_service.sign_in() 统一判断。
    # 不在路由重复检查，以免卫生报名被错误要求正式排班。
    receipt = {}
    ok, msg = sign_in(
        volunteer_id,
        request.form.get("pin", ""),
        role,
        request.form.get("card_no", ""),
        request.form.get("assignment_id", ""),
        receipt=receipt,
    )

    return _finish_signin(ok, msg, receipt, response)


def _finish_signin(ok, msg, receipt, response):
    if ok:
        if get_lang() == "zh":
            result = f"义工姓名：{receipt['name']}\n岗位：{receipt['role']}\n地点：{receipt['place']}\n签到时间：{receipt['time']}"
            if receipt.get("continuous_duty"):
                result += "\n同岗位连续换地点无需重新签到。"
            result += "\n系统将按岗位结束时间自动签退。"
        else:
            result = f"Volunteer: {receipt['name']}\nRole: {role_label(receipt['role'])}\nLocation: {receipt['place']}\nCheck-in time: {receipt['time']}"
            if receipt.get("continuous_duty"):
                result += "\nNo need to check in again when moving between locations in the same continuous duty shift."
            result += "\nThe system will automatically check you out at the end of your shift."
        category = (_BOOK_NOTICE_CATEGORY
                    if _can_show_book_notice()
                    else "signin_ok")
        flash(result, category)
    else:
        if get_lang() == "zh":
            error = f"签到未完成。{msg}"
        elif msg == "PIN 不正确。":
            error = "Check-in incomplete. Incorrect volunteer PIN."
        else:
            error = "Check-in incomplete. Check your volunteer number, PIN and role, or view today’s attendance if you already checked in."
        flash(error, "signin_failed")

    return response


@app.route("/signout", methods=["POST"])
def do_sign_out():
    flash("义工无需手动签退，系统会按岗位时间自动结束。", "bad")
    return redirect(url_for("index"))

    auto_signout_unfinished_today()
    pin = request.form.get("pin", "").strip()

    # 旧方式：从今日进行中表格签退
    row_number_raw = request.form.get("row_number", "").strip()

    if row_number_raw:
        try:
            row_number = int(row_number_raw)
        except Exception:
            row_number = 0

        row = db_query(
            "select * from attendance where id=%s",
            (row_number,),
            fetchone=True
        )

        if not row:
            flash("记录不存在", "bad")
            return redirect(url_for("index"))

        volunteer_id = str(row["volunteer_id"]).strip()

    else:
        # 核心服务统一验证编号、PIN 和进行中的签到记录。
        volunteer_id = request.form.get("volunteer_id", "").strip()

    ok, msg = sign_out(
        volunteer_id,
        pin,
        request.form.get("assignment_id", ""),
        role=request.form.get("role", "").strip() or (str(row.get("role") or "") if row_number_raw and row else None)
    )

    if ok:
        flash(f"{msg}｜签退时间：{now_time_str()}", "ok")
    else:
        flash(msg, "bad")

    return redirect(url_for("index"))

@app.route("/edit/<int:row_number>")
def edit_page(row_number):
    lang = request.args.get("lang", "zh")
    t = TEXT.get(lang, TEXT["zh"])

    record = None
    for r in get_today_records():
        if int(r.get("_row", 0)) == row_number:
            record = r
            break

    if not record:
        flash(t["record_not_found"], "bad")
        return redirect(url_for("index", lang=lang))

    return render_template_string(
        EDIT_PAGE,
        t=t,
        lang=lang,
        record=record,
        row_number=row_number,
        roles=ROLES,
        role_label=role_label
    )


@app.route("/edit/save", methods=["POST"])
def save_edit():
    try:
        row_number = int(request.form.get("row_number", "0"))
    except Exception:
        row_number = 0
    ok, msg = update_record(
        row_number=row_number,
        role=request.form.get("role", ""),
        card_no=request.form.get("card_no", ""),
        start_time=request.form.get("start_time", ""),
        end_time=request.form.get("end_time", ""),
        remark=request.form.get("remark", ""),
    )
    flash(msg, "ok" if ok else "bad")
    return redirect(url_for("index"))


@app.route("/edit/delete", methods=["POST"])
def delete_edit():
    try:
        row_number = int(request.form.get("row_number", "0"))
    except Exception:
        row_number = 0
    pin = request.form.get("pin", "")
    ok, msg = delete_record(row_number, pin)
    flash(msg, "ok" if ok else "bad")
    return redirect(url_for("index"))


@app.route("/download_reading")
def download_reading():

    try:
        start_date = request.args.get("start_date", "").strip()
        end_date = request.args.get("end_date", "").strip()

        use_date_filter = bool(start_date and end_date)

        if use_date_filter:
            rows = db_query("""
                select *
                from reading
                where date between %s and %s
                order by date, time
            """, (start_date, end_date), fetchall=True)

            file_date_text = f"{start_date}_to_{end_date}"

        else:
            rows = db_query("""
                select *
                from reading
                order by date, time
            """, fetchall=True)

            file_date_text = "all"

        if not rows:
            return "没有数据"

        df = pd.DataFrame(rows)

        df = df.rename(columns={
            "date": "日期",
            "name": "姓名",
            "identity": "身份",
            "topic": "主题",
            "session": "场次",
            "time": "时间"
        })

        df = df[
            ["日期", "姓名", "身份", "主题", "场次", "时间"]
        ]

        output = io.BytesIO()

        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            df.to_excel(
                writer,
                index=False,
                sheet_name="白话佛法记录"
            )

        output.seek(0)

        return send_file(
            output,
            as_attachment=True,
            download_name=f"reading_report_{file_date_text}.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    except Exception as e:
        return f"下载失败：{e}"


def normalize_member_query_id(value: str) -> str:
    s = str(value or "").strip().upper()

    if not s:
        return ""

    if s.endswith(".0"):
        s = s[:-2]

    if "-" in s:
        return s

    if s.startswith("0") and s.isdigit():
        return f"STW-{int(s)}"

    if s.isdigit():
        return f"CHE-{int(s)}"

    return s


def verify_member_pin(member, input_pin):
    input_pin = str(input_pin or "").strip()

    real_pin = str(member.get("pin") or "").strip()

    if real_pin:
        return input_pin == real_pin

    phone = only_digits(member.get("phone") or "")
    return input_pin == phone[-4:]


def get_member_payment(member_id):
    rows = db_query("""
        select paid_month
        from member_payments
        where member_id = %s
        order by paid_month
    """, (member_id,), fetchall=True)

    months = [r["paid_month"] for r in (rows or [])]
    latest = months[-1] if months else ""

    return months, latest


@app.route("/api/volunteer/<volunteer_id>", methods=["POST"])
def api_volunteer(volunteer_id):
    return _volunteer_lookup(volunteer_id)


def _volunteer_lookup(volunteer_id, *, passkey_volunteer=None):
    try:
        auto_signout_unfinished_today()
        v = passkey_volunteer if passkey_volunteer is not None else find_volunteer(volunteer_id)
        if not v:
            return jsonify({
                "ok": False,
                "error": "find_volunteer returned None"
            })

        pin = request.form.get("pin", "").strip()
        pin_ok = True if passkey_volunteer is not None else (verify_pin_for_volunteer(v, pin) if pin else False)

        today = datetime.now(ZoneInfo("Asia/Kuala_Lumpur")).date()

        # 同一个数据库连接读取排班及签到状态，避免反复借还连接。
        with get_conn() as conn:
            with conn.cursor(cursor_factory=RealDictCursor) as cur:
                cur.execute("""
                    select id, role, assigned_place, start_time, end_time, shift_label
                    from volunteer_schedule_assignments
                    where volunteer_id = ANY(%s) and assignment_date = %s
                      and coalesce(status, 'assigned') <> 'cancelled'
                    order by start_time, assigned_place
                """, (get_assignment_id_candidates(v, volunteer_id), today))
                today_assignments = cur.fetchall()
                # 佛学班地点统一显示为活动中心，不改动数据库排班及签到记录。
                for assignment in today_assignments:
                    if assignment.get('role') == '佛学班':
                        assignment['assigned_place'] = '活动中心'
                # 负责人指定的设师父供台人员保存在每日标记中，仅用于页面显示。
                cur.execute("""
                    SELECT setup_people, remove_people FROM schedule_day_flags
                    WHERE flag_date = %s
                """, (today,))
                setup_flag = cur.fetchone()
                setup_people = (setup_flag.get('setup_people') or '') if setup_flag else ''
                remove_people = (setup_flag.get('remove_people') or '') if setup_flag else ''
                # 膳食组报名独立于正式排班；只补显示，不能伪造 assignment_id。
                cur.execute("""
                    SELECT id, meal_role, start_time, end_time
                    FROM volunteer_schedule_signups
                    WHERE volunteer_id = ANY(%s) AND signup_date = %s
                      AND role = '膳食'
                      AND coalesce(status, 'pending') <> 'cancelled'
                    ORDER BY created_at, id
                """, (get_assignment_id_candidates(v, volunteer_id), today))
                meal_signups = cur.fetchall() or []
                cur.execute("""
                    SELECT role, start_time, end_time, remark FROM attendance
                    WHERE volunteer_id = %s AND date = %s
                    ORDER BY id DESC
                """, (v.get('编号'), now_date_str()))
                today_attendance_roles = cur.fetchall() or []
                cur.execute("""
                    select assignment_id, actual_place from volunteer_attendance_logs
                    where volunteer_id = %s and attendance_date = %s
                      and check_out_time is null
                    order by id desc
                """, (v.get("编号"), today))
                open_logs = cur.fetchall() or []
                open_log = open_logs[0] if open_logs else None
                cur.execute("""
                    select assignment_id, remarks, actual_place from volunteer_attendance_logs
                    where volunteer_id = %s and attendance_date = %s
                      and check_out_time is not null and assignment_id is not null
                """, (v.get("编号"), today))
                completed_rows = cur.fetchall() or []
                cur.execute("""
                    select id, role from attendance
                    where volunteer_id = %s and date = %s
                      and (end_time is null or end_time = '')
                    order by id desc
                """, (v.get("编号"), now_date_str()))
                actual_open_rows = cur.fetchall() or []
                actual_open = actual_open_rows[0] if actual_open_rows else None
                paid_until = None
                if pin_ok and passkey_volunteer is None:
                    cur.execute("""
                        select max(end_month) as paid_until
                        from member_payments where member_id = %s
                    """, (v.get("编号"),))
                    paid_row = cur.fetchone()
                    paid_until = paid_row.get("paid_until") if paid_row else None
        # 佛台显示与实际签到共用资格判断，不新增排班记录。
        from attendance_service import is_fixed_buddha_volunteer, _altar_cutoff_minutes
        from opencc import OpenCC
        _cc = OpenCC('t2s')
        _normalize_name = lambda name: ''.join(_cc.convert(str(name or '')).split())
        is_fixed_buddha = is_fixed_buddha_volunteer(v.get('姓名'), today)

        def _extra_state(role):
            records = [r for r in today_attendance_roles if r.get('role') == role]
            if any(not r.get('end_time') for r in records):
                return 'active'
            if records:
                return 'completed'
            return 'pending'

        # 排班表的「整理佛台」与签到岗位「佛台」名称不同；统一展示为佛台。
        # 整理佛台使用原有固定岗位签到流程，不传入不匹配的排班 ID。
        today_assignments = [a for a in today_assignments if a.get('role') != '整理佛台']
        if is_fixed_buddha:
            altar_end = _altar_cutoff_minutes(today)
            altar_start_text = '6:00am' if altar_end == 480 else '8:00am'
            altar_end_text = '8:00am' if altar_end == 480 else '10:00am'
            altar_rows = [a for a in today_assignments if a.get('role') == '佛台']
            if altar_rows:
                for a in altar_rows:
                    a['start_time'], a['end_time'] = altar_start_text, altar_end_text
            else:
                today_assignments.append({
                    'id': None, 'role': '佛台', 'assigned_place': '观音堂',
                    'start_time': altar_start_text, 'end_time': altar_end_text,
                    'shift_label': '', 'state': _extra_state('佛台'),
                    'display_only': True,
                })
        # 设师父供台名单以姓名换行保存；与固定佛台一样只补显示，不伪造排班 ID。
        setup_names = {_normalize_name(name) for name in setup_people.splitlines() if name.strip()}
        if _normalize_name(v.get('姓名')) in setup_names and not any(
            a.get('role') == '供台' and a.get('assigned_place') == '设师父供台'
            for a in today_assignments
        ):
            today_assignments.append({
                'id': None, 'role': '供台', 'assigned_place': '设师父供台',
                'start_time': '', 'end_time': '', 'shift_label': '',
                'state': _extra_state('供台'), 'display_only': True,
            })
        # 收师父供台同样只补显示，不建立正式排班记录。
        remove_names = {_normalize_name(name) for name in remove_people.splitlines() if name.strip()}
        if _normalize_name(v.get('姓名')) in remove_names and not any(
            a.get('role') == '供台' and a.get('assigned_place') == '收师父供台'
            for a in today_assignments
        ):
            today_assignments.append({
                'id': None, 'role': '供台', 'assigned_place': '收师父供台',
                'start_time': '12:00pm', 'end_time': '2:00pm', 'shift_label': '',
                'state': _extra_state('供台'), 'display_only': True,
            })
        # 供花、供果与签到资格使用同一来源；仅补充「今天工作安排」显示。
        # 不建立正式排班记录，也不改变 PIN 或签到截止时间规则。
        fixed_flower_fruit = db_query("""
            SELECT role FROM volunteer_fixed_roles
            WHERE volunteer_id = ANY(%s) AND role IN ('供花', '供果')
        """, (get_assignment_id_candidates(v, volunteer_id),), fetchall=True) or []
        if fixed_flower_fruit:
            flower_fruit_day = db_query("""
                SELECT 1 FROM flower_fruit_work_days WHERE work_date=%s LIMIT 1
            """, (today,), fetchone=True)
            if flower_fruit_day:
                for fixed_role in ('供花', '供果'):
                    if any(r.get('role') == fixed_role for r in fixed_flower_fruit) and not any(
                        a.get('role') == fixed_role for a in today_assignments
                    ):
                        today_assignments.append({
                            'id': None, 'role': fixed_role,
                            'assigned_place': '观音堂' if fixed_role == '供花' else '活动中心',
                            'start_time': '', 'end_time': '', 'shift_label': '',
                            'state': _extra_state(fixed_role), 'display_only': True,
                        })
        # 佛学班固定老师：周六、周日补充显示，与签到岗位资格保持一致。
        # 仅显示，不新增正式排班或改变签到、签退规则。
        if today.weekday() in (5, 6) and not any(a.get('role') == '佛学班' for a in today_assignments):
            fixed_class = db_query("""
                SELECT 1 FROM volunteer_fixed_roles
                WHERE volunteer_id = ANY(%s) AND role = '佛学班'
                LIMIT 1
            """, (get_assignment_id_candidates(v, volunteer_id),), fetchone=True)
            if fixed_class:
                today_assignments.append({
                    'id': None, 'role': '佛学班', 'assigned_place': '活动中心',
                    'start_time': '', 'end_time': '', 'shift_label': '',
                    'state': _extra_state('佛学班'), 'display_only': True,
                })
        if meal_signups and not any(a.get('role') == '膳食' for a in today_assignments):
            meal = meal_signups[0]
            meal_position = next((i for i, r in enumerate(meal_signups)
                                  if r['id'] == meal['id']), 0)
            meal_role = meal.get('meal_role') or ('派餐义工' if meal_position < 9 else '候补义工')
            today_assignments.append({
                'id': None, 'role': '膳食', 'assigned_place': '活动中心',
                'start_time': meal.get('start_time') or '8:00am',
                'end_time': meal.get('end_time') or '2:00pm',
                'shift_label': meal_role, 'state': _extra_state('膳食'),
                'display_only': True,
            })
        from schedule.builders.time_utils import time_to_minutes
        today_assignments.sort(key=lambda x: time_to_minutes(x.get("start_time")) if time_to_minutes(x.get("start_time")) is not None else 9999)

        completed_ids = {int(x["assignment_id"]) for x in completed_rows if x.get("assignment_id") is not None}
        auto_ids = {int(x["assignment_id"]) for x in completed_rows
                    if x.get("assignment_id") is not None and "系统自动签退" in str(x.get("remarks") or "")}
        open_assignment_id = int(open_log["assignment_id"]) if open_log and open_log.get("assignment_id") is not None else None

        open_ids = {int(r["assignment_id"]) for r in open_logs if r.get("assignment_id") is not None}
        attendance_action = "walkin"
        current_assignment_id = None
        current_assignment_text = ""

        for a in today_assignments:
            if a.get('display_only'):
                continue
            aid = int(a.get("id") or 0)
            if aid in open_ids:
                a["state"] = "active"
            elif aid in completed_ids:
                a["state"] = "completed"
                a["auto_signed_out"] = aid in auto_ids
            else:
                a["state"] = "pending"

        if actual_open:
            attendance_action = "signin"
            current_assignment_id = open_assignment_id
        elif open_assignment_id is not None:
            attendance_action = "signin"
            current_assignment_id = open_assignment_id
        elif not today_assignments:
            attendance_action = "walkin"
        elif today_assignments:
            pending = next((a for a in today_assignments if a.get("state") == "pending" and not a.get('display_only')), None)
            if pending:
                attendance_action = "signin"
                current_assignment_id = pending.get("id")
                current_assignment_text = f"{pending.get('start_time') or ''} ～ {pending.get('end_time') or ''} {pending.get('assigned_place') or ''}".strip()
            else:
                attendance_action = ("walkin" if any(a.get('display_only') and a.get('state') == 'pending'
                                                       for a in today_assignments) else "completed")

        safe_v = {
            "编号": v.get("编号", ""),
            "姓名": v.get("姓名", ""),
            "状态": v.get("状态", ""),
            "pin_ok": pin_ok,
        }

        if pin_ok and passkey_volunteer is None:
            safe_v["电话号码"] = v.get("电话号码", "")

            if paid_until:
                try:
                    paid_until = f"{paid_until.year}年{paid_until.month}月"
                except Exception:
                    paid_until = str(paid_until)

            safe_v["月费已缴费至"] = paid_until

        from attendance_service import _available_duty_ids, duty_signin_cutoff_minutes
        valid_duty_ids = _available_duty_ids(v, today_assignments)
        now_my = datetime.now(ZoneInfo("Asia/Kuala_Lumpur"))
        minute = now_my.hour * 60 + now_my.minute
        pending_duty = [a for a in today_assignments if a.get("role") == "值班" and a.get("state") == "pending" and a.get("id") is not None]
        for a in today_assignments:
            if a.get("state") != "pending":
                continue
            start = time_to_minutes(a.get("start_time"))
            end = time_to_minutes(a.get("end_time"))
            cutoff = duty_signin_cutoff_minutes(pending_duty, a) if a in pending_duty else None
            if cutoff is not None and minute >= cutoff:
                a["display_state"] = "missed" if minute >= end else "cutoff"
            elif a in pending_duty and a["id"] in valid_duty_ids and end is not None and minute >= end:
                a["display_state"] = "unsigned"
            elif end is not None and minute >= end:
                a["display_state"] = "missed"
            elif start is None or minute >= start:
                a["display_state"] = "unsigned"


        eligible_roles = ([{"role": role, "label": role_label(role)}
                           for role in get_eligible_signin_roles(v, volunteer_id)]
                          if pin_ok else [])
        if REQUIRE_ASSIGNMENT_FOR_SIGNIN and not valid_duty_ids:
            eligible_roles = [item for item in eligible_roles if item["role"] != "值班"]
        # 佛台超过截止时间不再提供新签到；其他岗位及签退不变。
        altar_cutoff = None
        if pin_ok:
            from attendance_service import _altar_cutoff_minutes
            now_my = datetime.now(ZoneInfo("Asia/Kuala_Lumpur"))
            altar_cutoff = _altar_cutoff_minutes(now_my.date())
            if now_my.hour * 60 + now_my.minute >= altar_cutoff:
                eligible_roles = [item for item in eligible_roles if item["role"] != "佛台"]

        # 仅 PIN 验证成功后返回真实签到状态；不增加查询、写入或改变签到资格。
        attendance_receipts = []
        if pin_ok:
            from attendance_service import _assignment_ids_from_remark
            places_by_id = {
                int(row["assignment_id"]): str(row.get("actual_place") or "").strip()
                for row in open_logs + completed_rows
                if row.get("assignment_id") is not None
            }
            for row in today_attendance_roles:
                places = list(dict.fromkeys(
                    places_by_id[aid] for aid in _assignment_ids_from_remark(row.get("remark"))
                    if places_by_id.get(aid)
                ))
                attendance_receipts.append({
                    "role": row.get("role") or "",
                    "start_time": str(row.get("start_time") or ""),
                    "end_time": str(row.get("end_time") or ""),
                    "active": not bool(row.get("end_time")),
                    "places": places,
                })

        return jsonify({
            "ok": True,
            "volunteer": safe_v,
            "attendance_receipts": attendance_receipts,
            "eligible_duty_assignment_ids": valid_duty_ids,
            "eligible_roles": eligible_roles,
            "altar_cutoff_minutes": altar_cutoff,
            "today_assignments": today_assignments,
            "attendance_action": attendance_action,
            "current_assignment_id": current_assignment_id,
            "current_assignment_text": current_assignment_text,
            "open_roles": [r["role"] for r in actual_open_rows]
        })

    except Exception as e:
        if passkey_volunteer is not None:
            return jsonify({"ok": False}), 400
        print("API ERROR =", e)
        return jsonify({
            "ok": False,
            "error": str(e)
        })
    
# =========================
# 8) 修改 PIN
# =========================
def change_pin(volunteer_id: str, old_pin: str, new_pin: str, confirm_pin: str):
    volunteer = find_volunteer(volunteer_id)
    if not volunteer:
        return False, "找不到编号"

    if not verify_pin_for_volunteer(volunteer, old_pin):
        return False, "旧 PIN 不正确"

    new_pin = str(new_pin or "").strip()
    confirm_pin = str(confirm_pin or "").strip()

    if not new_pin or len(new_pin) < 4:
        return False, "新 PIN 至少4位"

    if not new_pin.isdigit():
        return False, "新 PIN 只能用数字"

    if new_pin != confirm_pin:
        return False, "两次 PIN 不一致"

    # 同一事务更新义工及同编号月费佛友的 PIN，避免只成功一张表。
    # 不创建 members 记录；纯义工不会受影响。
    canonical_id = str(volunteer["编号"]).strip()
    try:
        with get_conn() as conn:
            with conn.cursor() as cur:
                cur.execute("""
                    UPDATE volunteers SET pin = %s WHERE id = %s
                """, (new_pin, canonical_id))
                if cur.rowcount != 1:
                    raise ValueError("找不到对应义工，PIN 未更新")
                cur.execute("""
                    UPDATE members SET pin = %s WHERE member_id = %s
                """, (new_pin, canonical_id))
    except Exception as exc:
        app.logger.exception("PIN 同步更新失败：%s", type(exc).__name__)
        return False, "PIN 更新失败，请联系负责人。"

    return True, "PIN 已更新"


@app.route("/change_pin", methods=["GET", "POST"])
def change_pin_page():
    if request.method == "POST":
        ok, msg = change_pin(
            request.form.get("id"),
            request.form.get("old"),
            request.form.get("new"),
            request.form.get("confirm")
        )
        flash(msg, "ok" if ok else "bad")
        return redirect(url_for("change_pin_page"))
    return render_template_string(PIN_PAGE, t=get_text())

def _passkey_raw_id(volunteer):
    # Standard CHE PIN form submits numeric portion; retain its assignment aliases.
    canonical = str(volunteer["编号"])
    if canonical.startswith("CHE-"):
        alias = canonical[4:]
        # Do not borrow schedules from a different volunteer with an exact numeric ID.
        if alias and not db_query("SELECT 1 FROM volunteers WHERE id=%s", (alias,), fetchone=True):
            return alias
    return canonical


def _passkey_lookup(volunteer):
    return _volunteer_lookup(_passkey_raw_id(volunteer), passkey_volunteer=volunteer)


def _passkey_signin(volunteer, role, card_no, assignment_id):
    auto_signout_unfinished_today()
    response = jsonify(next=url_for("index"))
    if role == "值班" and not card_no:
        flash("签到未完成，请先填写义工卡号。" if get_lang() == "zh" else "Check-in incomplete. Enter your volunteer card number.", "signin_failed")
        return response
    receipt = {}
    ok, msg = _sign_in_verified(
        volunteer, _passkey_raw_id(volunteer), role, card_no if role == "值班" else "",
        assignment_id, receipt=receipt,
    )
    return _finish_signin(ok, msg, receipt, response)


install_passkey(app, PasskeyStore(db_query, get_conn), verify_pin_for_volunteer,
                _passkey_lookup, _passkey_signin, get_lang)


if __name__ == "__main__":
    print("====================================")
    print("义工签到系统已启动")
    print("====================================")

    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=False)
