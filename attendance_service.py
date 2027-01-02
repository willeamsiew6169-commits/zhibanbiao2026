# attendance_service.py

import datetime

from db import db_query, get_conn
from signin_policy import get_signin_policies
from psycopg2.extras import RealDictCursor
from schedule.builders.time_utils import malaysia_today, malaysia_now, time_to_minutes
from utils import (
    now_date_str,
    now_time_str,
    get_lang,
    parse_time_to_datetime,
)


ENABLE_SIGNIN_TIME_LIMIT = False      # 是否限制签到时间
SIGNIN_EARLY_MINUTES = 30             # 可提前几分钟签到
ENABLE_AUTO_SIGNOUT = True           # 自动签退
AUTO_SIGNOUT_TIME = "19:00"           # 系统几点执行自动签退
AUTO_SIGNOUT_DISPLAY = "18:30"        # 报表显示的签退时间
REQUIRE_ASSIGNMENT_FOR_SIGNIN = False   # 值班：正式排班限制（试用期关闭）
REQUIRE_CLEANING_SIGNUP_FOR_SIGNIN = False  # 卫生：当天有效报名即可，不必正式排班
REQUIRE_MEAL_SIGNUP_FOR_SIGNIN = False      # 膳食：预留独立限制，正式启用前关闭


def has_active_signup_for_role(volunteer, raw_id, role):
    """只认本人、当天、对应岗位的未取消报名；不把其他岗位报名算进去。"""
    ids = get_assignment_id_candidates(volunteer, raw_id)
    if not ids:
        return False
    row = db_query("""
        select 1
        from volunteer_schedule_signups
        where volunteer_id = any(%s)
          and signup_date = %s
          and role = %s
          and coalesce(status, 'pending') <> 'cancelled'
        limit 1
    """, (ids, now_date_str(), role), fetchone=True)
    return bool(row)



def format_date_value(v):
    if v is None:
        return ""

    try:
        return v.strftime("%Y-%m-%d")
    except Exception:
        return str(v)


def load_attendance_rows() -> list[dict]:
    rows = db_query("""
        select *
        from attendance
        order by id desc
        limit 200
    """, fetchall=True)

    result = []
    for r in rows:
        result.append({
            "日期": r.get("date"),
            "编号": r.get("volunteer_id"),
            "姓名": r.get("name"),
            "报名": r.get("signup"),
            "签到": r.get("signin"),
            "岗位": r.get("role"),
            "card_no": r.get("card_no", ""),
            "开始时间": r.get("start_time"),
            "结束时间": r.get("end_time") or "",
            "时数": r.get("hours") or "",
            "备注": r.get("remark") or "",
            "_row": r.get("id"),
        })

    return result

def get_today_records(limit: int | None = None) -> list[dict]:
    today = now_date_str()
    out = []
    for item in load_attendance_rows():
        if format_date_value(item.get("日期")) == today:
            out.append(item)
    if limit is not None:
        return out[-limit:]
    return out

def load_today_attendance_list():
    return db_query("""
        select id, volunteer_id, name, role, start_time, end_time
        from attendance
        where date=%s
        order by case when end_time is null or end_time='' then 0 else 1 end,
                 start_time desc, id desc
    """, (now_date_str(),), fetchall=True) or []


def get_today_open_records() -> list[dict]:
    today = now_date_str()

    rows = db_query("""
        select *
        from attendance
        where date = %s
          and (end_time is null or end_time = '')
        order by id desc
    """, (today,), fetchall=True)

    result = []
    for r in rows:
        result.append({
            "日期": r.get("date"),
            "编号": r.get("volunteer_id"),
            "姓名": r.get("name"),
            "报名": r.get("signup"),
            "签到": r.get("signin"),
            "岗位": r.get("role"),
            "开始时间": r.get("start_time"),
            "结束时间": r.get("end_time") or "",
            "时数": r.get("hours") or "",
            "备注": r.get("remark") or "",
            "_row": r.get("id"),
        })

    return result

def role_label(role: str, lang: str | None = None) -> str:
    lang = lang or get_lang()
    return ROLE_TEXT.get(role, {}).get(lang, role)

# 系统内部岗位永远用中文；英文只用于网页显示
ROLES = ["值班", "卫生", "佛台", "供台", "供花", "供果", "膳食", "佛学班"]

ROLE_TEXT = {
    "值班": {"zh": "值班", "en": "Duty"},
    "卫生": {"zh": "卫生", "en": "Cleaning"},
    "佛台": {"zh": "佛台", "en": "Altar"},
    "供台": {"zh": "供台", "en": "Offering Table"},
    "供花": {"zh": "供花", "en": "Flowers"},
    "供果": {"zh": "供果", "en": "Fruit Offering"},
    "膳食": {"zh": "膳食组", "en": "Meal Team"},
    "佛学班": {"zh": "佛学班", "en": "Buddhist Class"},
}


# =========================
# 5) 签到 / 签退 / 修改
# =========================
def same_role_contiguous_group(assignments, selected):
    """Combine only directly adjacent duty segments; never combine different roles or gaps."""
    if selected.get("role") != "值班":
        return [selected]
    def interval(a):
        return time_to_minutes(a.get("start_time")), time_to_minutes(a.get("end_time"))

    start, end = interval(selected)
    if start is None or end is None or end <= start:
        return [selected]
    group = {int(selected["id"]): selected}
    changed = True
    while changed:
        changed = False
        for a in assignments:
            if a.get("role") != "值班" or a.get("display_only") or a.get("status") == "cancelled":
                continue
            aid = int(a["id"])
            lo, hi = interval(a)
            if aid not in group and lo is not None and hi is not None and lo < hi and lo <= end and hi >= start:
                group[aid] = a
                start, end = min(start, lo), max(end, hi)
                changed = True
    return sorted(group.values(), key=lambda a: (interval(a)[0], int(a["id"])))




def is_fixed_buddha_volunteer(volunteer_name, duty_date):
    """Match the effective altar roster (day overrides and first-day helper).

    Uses OpenCC to handle traditional/simplified name spellings.  An explicit
    empty override means no assigned altar volunteers on that day.
    """
    from opencc import OpenCC
    from schedule.schedule_web import get_fixed_buddha_for_date

    converter = OpenCC("t2s")
    def normalized(value):
        return "".join(converter.convert(str(value or "")).split()).casefold()

    target = normalized(volunteer_name)
    if not target:
        return False
    if any(normalized(name) == target for name in get_fixed_buddha_for_date(str(duty_date))):
        return True

    # 与正式 WhatsApp 值班表相同：初一补人独立保存，实时读取，取消即失效。
    from lunar_rules import get_special_day_info
    day = datetime.date.fromisoformat(str(duty_date))
    info = get_special_day_info(day) or {}
    if info.get("template_type") != "lunar_1_15" or "初一" not in str(info.get("lunar_text") or ""):
        return False
    flag = db_query("""
        SELECT extra_buddha_person FROM schedule_day_flags WHERE flag_date=%s
    """, (day,), fetchone=True) or {}
    return normalized(flag.get("extra_buddha_person")) == target

def get_eligible_signin_roles(volunteer, raw_id, assignments=None):
    """Today's eligible roles; always read current DB state and policy switches."""
    from opencc import OpenCC
    today = malaysia_today()
    ids = get_assignment_id_candidates(volunteer, raw_id)
    assignments = assignments if assignments is not None else load_today_assignments_for_volunteer(volunteer, raw_id)
    roles = set()

    # 值班试用期：关闭排班限制时，允许无排班的义工现场测试签到。
    # 其他岗位仍按各自报名／固定名单规则筛选。
    if not get_signin_policies()["duty"] or any(a.get("role") == "值班" for a in assignments):
        roles.add("值班")
    for role in ("卫生", "膳食"):
        if has_active_signup_for_role(volunteer, raw_id, role):
            roles.add(role)

    converter = OpenCC("t2s")
    def norm(value):
        return "".join(converter.convert(str(value or "")).split()).casefold()

    name = norm(volunteer.get("姓名"))
    # 佛台统一使用有效固定名单、请假换人及初一补人资格；
    # 不受值班签到限制开关影响。
    if is_fixed_buddha_volunteer(volunteer.get("姓名"), today):
        roles.add("佛台")

    # Supply: manager-assigned setup/removal people OR an active supply signup.
    flags = db_query("""
        SELECT setup_people, remove_people FROM schedule_day_flags WHERE flag_date=%s
    """, (today,), fetchone=True) or {}
    assigned_people = (str(flags.get("setup_people") or "") + "\n" +
                       str(flags.get("remove_people") or "")).splitlines()
    if name and any(norm(n) == name for n in assigned_people):
        roles.add("供台")
    if has_active_signup_for_role(volunteer, raw_id, "供台"):
        roles.add("供台")

    fixed = db_query("""
        SELECT role FROM volunteer_fixed_roles
        WHERE volunteer_id = ANY(%s) AND role IN ('供花','供果','佛学班','膳食')
    """, (ids,), fetchall=True) or []
    fixed_roles = {r["role"] for r in fixed}
    # 膳食固定负责人：仅指定膳食服务日免报名；派餐义工仍按当天有效报名判断。
    if "膳食" in fixed_roles:
        from schedule.services.settings_service import is_meal_festival_day
        if is_meal_festival_day(today):
            roles.add("膳食")
    if "佛学班" in fixed_roles and today.weekday() in (5, 6):
        roles.add("佛学班")
    if fixed_roles.intersection(("供花", "供果")):
        work = db_query("""
            SELECT 1 FROM flower_fruit_work_days WHERE work_date=%s LIMIT 1
        """, (today,), fetchone=True)
        if work:
            roles.update(fixed_roles.intersection(("供花", "供果")))

    completed = db_query("""SELECT DISTINCT role FROM attendance WHERE date=%s AND volunteer_id=%s""",
                         (today.isoformat(), volunteer["编号"]), fetchall=True) or []
    done = {r["role"] for r in completed}
    if "值班" in roles and any(a.get("role") == "值班" for a in assignments):
        if _available_duty_ids(volunteer, assignments):
            done.discard("值班")
        else:
            roles.discard("值班")
    return [role for role in ROLES if role in roles and role not in done]


def _altar_cutoff_minutes(duty_date):
    """Use the same Buddhist-day classification as the scheduling system."""
    from lunar_rules import get_special_day_info
    day = duty_date if isinstance(duty_date, datetime.date) else datetime.date.fromisoformat(str(duty_date))
    info = get_special_day_info(day) or {}
    return 8 * 60 if info.get("template_type") in ("lunar_1_15", "buddhist_festival") else 10 * 60


def duty_signin_cutoff_minutes(assignments, selected):
    """Short or continuous duty may check in until the group ends."""
    group = same_role_contiguous_group(assignments, selected)
    ends = [time_to_minutes(a.get("end_time")) for a in group]
    if not ends or any(end is None for end in ends):
        return None
    starts = [time_to_minutes(a.get("start_time")) for a in group]
    if any(start is None for start in starts) or any(end <= start for start, end in zip(starts, ends)):
        return None
    return max(ends) if len(group) > 1 or max(ends) - min(starts) <= 60 else max(ends) - 30

def _duty_group_signin_allowed(assignments, selected, now=None):
    now = now or malaysia_now()
    cutoff = duty_signin_cutoff_minutes(assignments, selected)
    return cutoff is not None and now.hour * 60 + now.minute < cutoff


def eligible_duty_assignment_ids(assignments):
    """IDs of duty segments within their applicable check-in window."""
    duty = [a for a in assignments if a.get("role") == "值班"
            and a.get("id") is not None and not a.get("display_only")
            and a.get("status") != "cancelled"]
    # Only the earliest unfinished time group is offered; never skip a current shift.
    valid = [a for a in duty if _duty_group_signin_allowed(duty, a)]
    if not valid:
        return []
    first = min(valid, key=lambda a: min(time_to_minutes(x["start_time"]) for x in same_role_contiguous_group(duty, a)))
    return [int(a["id"]) for a in same_role_contiguous_group(duty, first)]


def _available_duty_ids(volunteer, assignments):
    """Offer unused duty segments, even when they touch an already closed shift."""
    rows = db_query("""SELECT end_time FROM attendance WHERE date=%s AND volunteer_id=%s AND role='值班'""",
                    (now_date_str(), volunteer["编号"]), fetchall=True) or []
    if any(not r.get("end_time") for r in rows):
        return []
    logs = db_query("""SELECT assignment_id FROM volunteer_attendance_logs WHERE attendance_date=%s AND volunteer_id=%s AND actual_role='值班'""",
                    (now_date_str(), volunteer["编号"]), fetchall=True) or []
    used = {int(r["assignment_id"]) for r in logs if r.get("assignment_id") is not None}
    remaining = [a for a in assignments if a.get("id") is not None and int(a["id"]) not in used]
    return eligible_duty_assignment_ids(remaining)


def _close_previous_roles(cur, volunteer_id, new_role):
    cur.execute("""SELECT * FROM attendance WHERE date=%s AND volunteer_id=%s
                   AND (end_time IS NULL OR end_time='') FOR UPDATE""", (now_date_str(), volunteer_id))
    now = malaysia_now()
    minute = now.hour * 60 + now.minute
    for row in cur.fetchall() or []:
        old = row.get("role")
        # Preserve existing parallel duty/offering-table permission.
        if {old, new_role} == {"值班", "供台"}:
            continue
        # 不同岗位在15分钟内连续签到，保留各自记录；超过则沿用旧转换规则。
        start = time_to_minutes(row.get("start_time"))
        if old != new_role and start is not None and 0 <= minute - start <= 15:
            continue
        cutoff = _role_cutoff_minutes(cur, row)
        _close_attendance_row(cur, row, min(minute, cutoff) if cutoff is not None else minute,
                              "系统转换岗位自动结束")


def sign_in(volunteer_id: str, pin: str, role: str, card_no: str = "", assignment_id=None, *, receipt=None) -> tuple[bool, str]:
    raw_id = str(volunteer_id or "").strip()
    role = str(role or "").strip()
    card_no = str(card_no or "").strip()

    if not raw_id:
        return False, "请输入编号。"
    if not pin:
        return False, "请输入 PIN。"

    volunteer = find_volunteer(raw_id)
    if not volunteer:
        return False, f"找不到编号：{raw_id}"
    if volunteer.get("状态") not in ["在册", "", None]:
        return False, f"此义工状态不是在册：{volunteer.get('状态')}"
    if not verify_pin_for_volunteer(volunteer, pin):
        return False, "PIN 不正确。"

    return _sign_in_verified(volunteer, raw_id, role, card_no, assignment_id, receipt=receipt)


def _sign_in_verified(volunteer, raw_id, role, card_no="", assignment_id=None, *, receipt=None):
    """Internal business logic: callers must authenticate identity on the server first."""
    # Preserve legacy accepted status values. Passkey boundary additionally requires 在册.
    if volunteer.get("状态") not in ["在册", "", None]:
        return False, "此义工状态不是在册。"
    if role not in ROLES:
        return False, "请选择正确岗位。"

    if role == "值班" and not str(card_no or "").strip():
        return False, "请先填写义工卡号。"

    # 其他岗位每日一次；值班按不连续的服务组分别签到。
    existing = db_query("""SELECT 1 FROM attendance WHERE date=%s AND volunteer_id=%s AND role=%s LIMIT 1""",
                        (now_date_str(), volunteer["编号"], role), fetchone=True)
    if existing and role != "值班":
        return False, f"{volunteer['姓名']} 今天已经签到过{role}。"

    assignments = load_today_assignments_for_volunteer(volunteer, raw_id)

    # 方案 A：前端显示与后台签到使用同一份当天资格判断，防止绕过页面提交。
    if role not in get_eligible_signin_roles(volunteer, raw_id, assignments):
        return False, f"今天没有有效的{role}报名、排班或固定岗位资格，不能签到。"

    # 佛台不限制最早签到时间，但大日子 08:00、普通日 10:00 起禁止新签到。
    if role == "佛台":
        now = malaysia_now()
        cutoff = _altar_cutoff_minutes(now.date())
        if now.hour * 60 + now.minute >= cutoff:
            return False, f"佛台签到已截止（{cutoff // 60:02d}:00），不能再签到。"

    # 即使限制关闭，也不允许把其他岗位的 assignment_id 当作本岗位。
    assignments = [a for a in assignments if a.get("role") == role]

    # 有正式排班时：一轮 assignment = 一次签到。
    if assignments:
        selected = None
        available = set(_available_duty_ids(volunteer, assignments)) if role == "值班" else None
        if assignment_id not in (None, ""):
            try:
                aid = int(assignment_id)
            except Exception:
                aid = 0
            selected = next((a for a in assignments if int(a.get("id") or 0) == aid), None)
            if not selected:
                return False, "找不到这轮正式排班，请重新查询后再签到。"
        else:
            # 兼容旧页面：自动找第一轮尚未完成的排班。
            assignment_ids = [int(a["id"]) for a in assignments]
            done_rows = db_query("""
                select distinct assignment_id from volunteer_attendance_logs
                where assignment_id = any(%s) and volunteer_id=%s
                  and attendance_date=%s and check_out_time is not null
            """, (assignment_ids, volunteer["编号"], now_date_str()), fetchall=True) or []
            done_ids = {int(r["assignment_id"]) for r in done_rows if r.get("assignment_id") is not None}
            selected = next((a for a in assignments if int(a["id"]) not in done_ids
                             and (role != "值班" or int(a["id"]) in available)), None)

        if not selected:
            return False, f"{volunteer['姓名']} 今天的正式排班已经全部完成。"

        if role == "值班" and int(selected["id"]) not in available:
            return False, "本轮值班尚未开放、已经签到或已超过签到截止时间。"

        # A closed earlier duty shift must not block a newly added adjacent shift.
        # Keep completed segments out of this new check-in's grouping and logs.
        if role == "值班":
            used_rows = db_query("""
                SELECT assignment_id FROM volunteer_attendance_logs
                WHERE volunteer_id=%s AND attendance_date=%s AND actual_role='值班'
            """, (volunteer["编号"], now_date_str()), fetchall=True) or []
            used_ids = {int(r["assignment_id"]) for r in used_rows if r.get("assignment_id") is not None}
            group_pool = [a for a in assignments if a.get("id") is not None and int(a["id"]) not in used_ids]
        else:
            group_pool = assignments
        group = same_role_contiguous_group(group_pool, selected)
        group_ids = [int(a["id"]) for a in group]
        # Any segment already checked in means the group cannot be started again.
        existing_log = db_query("""
            select assignment_id, check_out_time from volunteer_attendance_logs
            where assignment_id = any(%s) and volunteer_id=%s and attendance_date=%s
            order by id desc limit 1
        """, (group_ids, volunteer["编号"], now_date_str()), fetchone=True)
        if existing_log:
            return False, "这段值班已经签到或完成，请勿重复签到。"

        job_text = "；".join(format_assignment_for_attendance(a) for a in group)
        # 同一事务写入实际签到及各段排班日志；避免只写入其中一张表。
        with get_conn() as conn:
            with conn.cursor(cursor_factory=RealDictCursor) as cur:
                _close_previous_roles(cur, volunteer["编号"], role)
                saved_time = now_time_str()
                cur.execute("""
                    insert into attendance
                    (date, volunteer_id, name, signup, signin, role, start_time, end_time, hours, card_no, remark)
                    values (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
                """, (
                    now_date_str(), volunteer["编号"], volunteer["姓名"], 1, 1,
                    role, saved_time, "", None, card_no,
                    f"按排班签到｜{job_text}｜assignment_ids={','.join(map(str, group_ids))}"
                ))
                from psycopg2.extras import execute_values
                execute_values(cur, """
                    insert into volunteer_attendance_logs (
                        assignment_id, volunteer_id, name, attendance_date,
                        actual_role, actual_place, walk_in, remarks
                    ) values %s
                """, [(
                    segment["id"], segment["volunteer_id"], segment["name"],
                    segment["assignment_date"], segment["role"], segment["assigned_place"],
                    False, "按排班签到（同岗位连续时段）"
                ) for segment in group])

        if receipt is not None:
            places = []
            for segment in group:
                place = str(segment.get("assigned_place") or "").strip()
                if place and place not in places:
                    places.append(place)
            receipt.update(volunteer_id=volunteer["编号"], name=volunteer["姓名"], role=role, time=saved_time,
                           place="、".join(places) or role,
                           continuous_duty=role == "值班" and len(group) > 1)
        return True, f"{volunteer['姓名']} 已签到\n\n岗位：{role}\n安排：{job_text}\n\n同岗位连续换地点无需重新签到；系统将按岗位结束时间自动签退。"

    if existing and role == "值班":
        return False, "今天已经签到过无正式排班的值班。"

    # 固定佛台不写普通 assignments：依有效固定名单判断正式签到。
    fixed_altar = role == "佛台" and is_fixed_buddha_volunteer(
        volunteer["姓名"], now_date_str()
    )
    fallback_signup = 1 if fixed_altar else 0
    fallback_walk_in = not fixed_altar
    fallback_remark = "按固定佛台安排签到" if fixed_altar else f"现场签到：{role}"

    # 没有该岗位正式排班：允许符合政策的现场签到。
    if role not in ROLES:
        return False, "今天没有排班记录，请选择实际协助岗位。"

    with get_conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            _close_previous_roles(cur, volunteer["编号"], role)
            saved_time = now_time_str()
            cur.execute("""
                insert into attendance
                (date, volunteer_id, name, signup, signin, role, start_time, end_time, hours, card_no, remark)
                values (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
            """, (
                now_date_str(), volunteer["编号"], volunteer["姓名"], fallback_signup, 1, role,
                saved_time, "", None, card_no, fallback_remark
            ))
            cur.execute("""
                insert into volunteer_attendance_logs (
                    assignment_id, volunteer_id, name, attendance_date,
                    actual_role, actual_place, walk_in, remarks
                ) values (null,%s,%s,%s,%s,%s,%s,%s)
            """, (
                volunteer["编号"], volunteer["姓名"], now_date_str(), role, role,
                fallback_walk_in, fallback_remark
            ))
    if receipt is not None:
        receipt.update(volunteer_id=volunteer["编号"], name=volunteer["姓名"], role=role, place=role, time=saved_time)
    if fixed_altar:
        return True, f"{volunteer['姓名']} 已按固定佛台安排签到\n\n岗位：佛台\n\n系统将按岗位结束时间自动签退。"
    return True, f"{volunteer['姓名']} 已签到\n\n今天没有正式排班记录。\n已登记：{role}\n\n系统将按岗位结束时间自动签退。"


def sign_out(volunteer_id: str, pin: str, assignment_id=None, role=None, attendance_id=None) -> tuple[bool, str]:
    raw_id = str(volunteer_id or "").strip()
    if not raw_id:
        return False, "请输入编号。"
    if not pin:
        return False, "请输入 PIN。"

    volunteer = find_volunteer(raw_id)
    if not volunteer:
        return False, f"找不到编号：{raw_id}"
    if not verify_pin_for_volunteer(volunteer, pin):
        return False, "PIN 不正确。"

    with get_conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute("""
                select * from attendance
                where date=%s and volunteer_id=%s
                  and (end_time is null or end_time='')
                order by id desc
                for update
            """, (now_date_str(), volunteer["编号"]))
            open_rows = cur.fetchall() or []
            if not open_rows:
                cur.execute("""
                    select role, end_time, remark from attendance
                    where date=%s and volunteer_id=%s
                      and remark like '%%系统自动签退%%'
                    order by id desc limit 1
                """, (now_date_str(), volunteer["编号"]))
                auto_closed = cur.fetchone()
                if auto_closed:
                    return False, (f"{volunteer['姓名']} 今天的{auto_closed['role']}已由系统自动签退。"
                                   f"\n服务记录截止时间：{auto_closed['end_time']}。"
                                   "\n原因：超过签退宽限时间，无需重复签退。")
                return False, f"{volunteer['姓名']} 今天没有未签退记录。"
            if attendance_id is not None:
                # 快捷签退必须精确匹配点击的记录，不能误签退同岗位的另一笔。
                row = next((r for r in open_rows if int(r["id"]) == int(attendance_id)), None)
                if row is None:
                    return False, "这笔记录已经签退或不属于今天的进行中记录。"
            elif role:
                row = next((r for r in open_rows if r.get("role") == role), None)
                if row is None:
                    return False, f"今天没有进行中的{role}记录。"
            elif len(open_rows) == 1:
                row = open_rows[0]  # 兼容原本单岗位签退页面
            else:
                return False, "目前有多个岗位进行中，请选择要签退的岗位。"

            end_time = now_time_str()
            try:
                start_dt = parse_time_to_datetime(row["start_time"])
                end_dt = parse_time_to_datetime(end_time)
                hours = round((end_dt - start_dt).total_seconds() / 3600, 2)
                if hours < 0:
                    hours = 0
            except Exception:
                hours = None

            # 有正式排班时，服务时数不能超过最后一段排班结束时间。
            scheduled_end, _ = _scheduled_end_minutes(cur, row)
            if scheduled_end is not None:
                actual_end = time_to_minutes(end_time)
                actual_start = time_to_minutes(row.get("start_time"))
                if actual_end is not None and actual_start is not None:
                    credited_end = min(actual_end, scheduled_end)
                    credited_start = _credited_start_minutes(cur, row, actual_start)
                    hours = round(max(0, credited_end - credited_start) / 60, 2)

            # 签退更新两张表必须同一事务提交。
            remark = str(row.get("remark") or "")
            group_marker = "assignment_ids="
            legacy_marker = "assignment_id="
            aids = []
            if group_marker in remark:
                try:
                    value = remark.split(group_marker, 1)[1].split("｜", 1)[0].strip()
                    aids = [int(x) for x in value.split(",") if x.strip()]
                except ValueError:
                    aids = []
            elif legacy_marker in remark:
                try:
                    aids = [int(remark.split(legacy_marker, 1)[1].split("｜", 1)[0].strip())]
                except ValueError:
                    aids = []

            cur.execute("update attendance set end_time=%s, hours=%s where id=%s",
                        (end_time, hours, row["id"]))
            if aids:
                cur.execute("""
                    update volunteer_attendance_logs set check_out_time=now()
                    where assignment_id = any(%s) and volunteer_id=%s
                      and attendance_date=%s and check_out_time is null
                """, (aids, volunteer["编号"], now_date_str()))
            else:
                cur.execute("""
                    update volunteer_attendance_logs set check_out_time=now()
                    where id = (
                        select id from volunteer_attendance_logs
                        where volunteer_id=%s and attendance_date=%s
                          and check_out_time is null and assignment_id is null
                          and actual_role=%s
                        order by id desc limit 1
                    )
                """, (volunteer["编号"], now_date_str(), row["role"]))

    return True, f"{volunteer['姓名']} 的{row['role']}已签退。"

def find_volunteer(volunteer_id: str):
    raw_id = str(volunteer_id or "").strip()

    if not raw_id:
        return None

    ids = [raw_id]

    # CHE-108 / STW-160 → 同时尝试数字部分
    if "-" in raw_id:
        branch, num = raw_id.split("-", 1)
        branch = branch.strip().upper()
        num = num.strip()

        ids.append(num)

        # STW-160 也尝试 0160
        if branch == "STW" and num.isdigit():
            ids.append("0" + num)

    else:
        # 108 → 尝试 CHE-108
        ids.append(f"CHE-{raw_id}")

        # 0160 → 尝试 STW-160
        if raw_id.startswith("0") and raw_id[1:].isdigit():
            ids.append(f"STW-{raw_id[1:]}")

    # 去重
    ids = list(dict.fromkeys(ids))

    placeholders = ",".join(["%s"] * len(ids))

    result = db_query(f"""
        select
            id as "编号",
            name as "姓名",
            status as "状态",
            phone as "电话号码",
            pin as "PIN",
            branch as "分会"
        from volunteers
        where id in ({placeholders})
        limit 1
    """, tuple(ids), fetchone=True)

    # 兼容仍使用800系列旧义工编号、但已有正式月费编号的人员。
    # 只在正式义工编号查询不到时查找，且必须唯一匹配，避免误认他人。
    if not result:
        member_ids = [x for x in ids if x.upper().startswith(('CHE-', 'STW-'))]
        if member_ids:
            matched = db_query("""
                select id as "编号", name as "姓名", status as "状态",
                       phone as "电话号码", pin as "PIN", branch as "分会"
                from volunteers where member_id = any(%s)
                limit 2
            """, (member_ids,), fetchall=True) or []
            if len(matched) == 1:
                return matched[0]
    return result

def verify_pin_for_volunteer(volunteer, pin):
    input_pin = str(pin).strip()

    # 1️⃣ 先用数据库 PIN（如果有）
    real_pin = volunteer.get("PIN")

    if real_pin:
        return input_pin == str(real_pin).strip()

    # 2️⃣ fallback → 电话后4位 or 0000
    phone = only_digits(volunteer.get("电话号码", ""))

    if not phone:
        return input_pin == "0000"   # ✅ 关键在这里

    return input_pin == phone[-4:]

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
        and coalesce(status,'assigned') <> 'cancelled'
    """, (
        ids,
        now_date_str()
    ), fetchall=True) or []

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

def only_digits(value) -> str:
    return "".join(ch for ch in str(value or "") if ch.isdigit())

def get_assignment_id_candidates(volunteer, raw_id):
    ids = []

    if volunteer.get("编号"):
        ids.append(str(volunteer["编号"]).strip())

    if raw_id:
        ids.append(str(raw_id).strip())

    # 去重复
    return list(dict.fromkeys(ids))


def get_today_assignments(volunteer_id, role=None, current_time=False):

    with get_conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:

            if role:
                cur.execute("""
                    select *
                    from volunteer_schedule_assignments
                    where volunteer_id = %s
                      and assignment_date = %s
                      and role = %s
                      and coalesce(status, 'assigned') <> 'cancelled'
                    order by start_time
                """, (
                    volunteer_id,
                    malaysia_today(),
                    role
                ))
            else:
                cur.execute("""
                    select *
                    from volunteer_schedule_assignments
                    where volunteer_id = %s
                      and assignment_date = %s
                      and coalesce(status, 'assigned') <> 'cancelled'
                    order by start_time
                """, (
                    volunteer_id,
                    malaysia_today()
                ))

            rows = cur.fetchall()


            # 开关关闭：不检查时间，直接回传今天安排
            if not current_time or not ENABLE_SIGNIN_TIME_LIMIT:
                return rows

            now = malaysia_now()
            now_min = now.hour * 60 + now.minute

            valid_rows = []

            for r in rows:
                start_min = time_to_minutes(r.get("start_time"))
                end_min = time_to_minutes(r.get("end_time"))

                if start_min is None or end_min is None:
                    continue

                allowed_start = start_min - SIGNIN_EARLY_MINUTES

                if allowed_start <= now_min <= end_min:
                    valid_rows.append(r)


            return valid_rows

    # 开关关闭：不检查时间，直接回传今天安排
    if not current_time or not ENABLE_SIGNIN_TIME_LIMIT:
        return rows

    now = malaysia_now()
    now_min = now.hour * 60 + now.minute

    valid_rows = []

    for r in rows:
        start_min = time_to_minutes(r.get("start_time"))
        end_min = time_to_minutes(r.get("end_time"))

        if start_min is None or end_min is None:
            continue

        allowed_start = start_min - SIGNIN_EARLY_MINUTES

        if allowed_start <= now_min <= end_min:
            valid_rows.append(r)

        print("volunteer_id =", volunteer_id)
        print("role =", role)
        print("today =", malaysia_today())
        print("rows =", rows)

    return valid_rows


def _assignment_ids_from_remark(remark):
    """Extract the original scheduled segments from an attendance row."""
    remark = str(remark or "")
    for marker in ("assignment_ids=", "assignment_id="):
        if marker in remark:
            raw = remark.split(marker, 1)[1].split("｜", 1)[0].strip()
            try:
                return [int(x.strip()) for x in raw.split(",") if x.strip()]
            except ValueError:
                return []
    return []


def _role_cutoff_minutes(cur, row):
    """Return today's scheduled service end; no guessed checkout for unknown shifts."""
    role = str(row.get("role") or "").strip()
    day = row["date"]
    if role == "值班":
        return _scheduled_end_minutes(cur, row)[0]
    if role == "佛台":
        return _altar_cutoff_minutes(day)
    if role == "卫生":
        return 8 * 60 if _altar_cutoff_minutes(day) == 8 * 60 else 10 * 60
    if role == "供花":
        return 12 * 60 + 30
    if role == "供果":
        cur.execute("SELECT icon FROM flower_fruit_work_days WHERE work_date=%s LIMIT 1", (day,))
        work = cur.fetchone()
        if not work:
            return None
        return 13 * 60 if work.get("icon") == "👉" else (11 * 60 if work.get("icon") == "💧" else None)
    if role == "膳食":
        return 14 * 60
    if role == "佛学班":
        d = day if isinstance(day, datetime.date) else datetime.date.fromisoformat(str(day))
        return 18 * 60 if d.weekday() == 5 else (12 * 60 + 30 if d.weekday() == 6 else None)
    if role == "供台":
        # Distinguish setup vs removal using the actual manager's assigned list.
        cur.execute("SELECT setup_people, remove_people FROM schedule_day_flags WHERE flag_date=%s", (day,))
        flags = cur.fetchone() or {}
        name = str(row.get("name") or "").strip()
        setup = name in str(flags.get("setup_people") or "").splitlines()
        removal = name in str(flags.get("remove_people") or "").splitlines()
        if setup and not removal:
            return 8 * 60
        if removal and not setup:
            return 14 * 60
        # Same person may do both; use sign-in clock to determine session.
        start = time_to_minutes(row.get("start_time"))
        if start is not None:
            return 8 * 60 if start < 10 * 60 else 14 * 60
    return None


def _credited_start_minutes(cur, row, start):
    """早到不增加正式值班时数；其他岗位及无排班记录保持原规则。"""
    role = str(row.get("role") or "")
    # Duty credited from assigned start, not early arrival.
    if role == "值班":
        ids = _assignment_ids_from_remark(row.get("remark"))
        if ids:
            cur.execute("SELECT start_time FROM volunteer_schedule_assignments WHERE id=any(%s)", (ids,))
            starts = [time_to_minutes(r.get("start_time")) for r in cur.fetchall() or []]
            scheduled_start = min((v for v in starts if v is not None), default=None)
            if scheduled_start is not None:
                start = max(start, scheduled_start)
    return start


def _close_attendance_row(cur, row, cutoff, reason):
    """Close attendance and its log in the same transaction."""
    start = time_to_minutes(row.get("start_time"))
    if start is None:
        return False
    end = max(start, cutoff)
    role = str(row.get("role") or "")
    start = _credited_start_minutes(cur, row, start)
    hours = round(max(0, end - start) / 60, 2)
    end_text = f"{end // 60:02d}:{end % 60:02d}"
    remark = str(row.get("remark") or "") + "｜" + reason
    cur.execute("UPDATE attendance SET end_time=%s, hours=%s, remark=%s WHERE id=%s AND (end_time IS NULL OR end_time='')", (end_text, hours, remark, row["id"]))
    ids = _assignment_ids_from_remark(row.get("remark"))
    if ids:
        cur.execute("""UPDATE volunteer_attendance_logs SET check_out_time=now(), remarks=concat_ws('｜',nullif(remarks,''),%s)
                       WHERE assignment_id=any(%s) AND volunteer_id=%s AND attendance_date=%s AND check_out_time IS NULL""",
                    (reason, ids, row["volunteer_id"], row["date"]))
    else:
        cur.execute("""UPDATE volunteer_attendance_logs SET check_out_time=now(), remarks=concat_ws('｜',nullif(remarks,''),%s)
                       WHERE id=(SELECT id FROM volunteer_attendance_logs WHERE volunteer_id=%s AND attendance_date=%s
                                 AND actual_role=%s AND assignment_id IS NULL AND check_out_time IS NULL ORDER BY id DESC LIMIT 1)""",
                    (reason, row["volunteer_id"], row["date"], role))
    return True


def _scheduled_end_minutes(cur, row):
    """Only scheduled attendance can be capped/auto-closed."""
    ids = _assignment_ids_from_remark(row.get("remark"))
    if not ids:
        return None, []
    cur.execute("""
        select id, end_time from volunteer_schedule_assignments
        where id = any(%s) and assignment_date::text = %s
    """, (ids, str(row["date"])))
    assignments = cur.fetchall() or []
    if len(assignments) != len(set(ids)):
        return None, []
    ends = [time_to_minutes(a["end_time"]) for a in assignments]
    if any(x is None for x in ends):
        return None, []
    return max(ends), ids


def _refresh_open_duty_group(cur, row):
    """Before auto checkout, include duty segments appended after the original check-in.

    Only extend a still-open attendance row; never retroactively reopen completed
    attendance or join a separate shift across a gap.
    """
    if row.get("role") != "值班":
        return
    old_ids = _assignment_ids_from_remark(row.get("remark"))
    if not old_ids:
        return  # Walk-in / legacy attendance: leave unchanged.
    cur.execute("""
        SELECT id, volunteer_id, name, assignment_date, role, assigned_place,
               start_time, end_time, status
        FROM volunteer_schedule_assignments
        WHERE assignment_date::text=%s AND volunteer_id=%s AND role='值班'
          AND COALESCE(status, 'assigned') <> 'cancelled'
        ORDER BY id
    """, (str(row["date"]), row["volunteer_id"]))
    assignments = cur.fetchall() or []
    anchor = next((a for a in assignments if int(a["id"]) in old_ids), None)
    if anchor is None:
        return  # Removed/cancelled original assignment; don't infer replacement.
    group = same_role_contiguous_group(assignments, anchor)
    new_segments = [a for a in group if int(a["id"]) not in old_ids]
    if not new_segments:
        return
    # Do not attach a segment already claimed by a separate attendance.
    new_ids = [int(a["id"]) for a in new_segments]
    cur.execute("""
        SELECT assignment_id FROM volunteer_attendance_logs
        WHERE assignment_id=ANY(%s) AND volunteer_id=%s AND attendance_date=%s
        LIMIT 1
    """, (new_ids, row["volunteer_id"], row["date"]))
    if cur.fetchone():
        return
    # Use the original check-in timestamp, not the moment the new shift was added.
    cur.execute("""
        SELECT check_in_time FROM volunteer_attendance_logs
        WHERE assignment_id=ANY(%s) AND volunteer_id=%s AND attendance_date=%s
        ORDER BY id LIMIT 1
    """, (old_ids, row["volunteer_id"], row["date"]))
    source_log = cur.fetchone()
    if not source_log or not source_log.get("check_in_time"):
        return
    all_ids = sorted(set(old_ids + new_ids))
    from psycopg2.extras import execute_values
    execute_values(cur, """
        INSERT INTO volunteer_attendance_logs
        (assignment_id, volunteer_id, name, attendance_date, actual_role,
         actual_place, walk_in, remarks, check_in_time)
        VALUES %s
    """, [(
        a["id"], row["volunteer_id"], row["name"], row["date"],
        "值班", a["assigned_place"], False,
        "签到后新增连续值班，系统自动关联", source_log["check_in_time"]
    ) for a in new_segments])
    import re
    remark = re.sub(r"assignment_ids=\d+(?:,\d+)*",
                    "assignment_ids=" + ",".join(map(str, all_ids)),
                    str(row.get("remark") or ""), count=1)
    cur.execute("""UPDATE attendance SET remark=%s WHERE id=%s
                   AND (end_time IS NULL OR end_time='')""", (remark, row["id"]))
    row["remark"] = remark


def auto_signout_unfinished_today():
    """Close each role at its scheduled end when a web request processes it."""
    if not ENABLE_AUTO_SIGNOUT:
        return {"ok": False, "msg": "自动签退功能未开启", "count": 0}
    now = malaysia_now()
    today = now.date().isoformat()
    minute = now.hour * 60 + now.minute
    count = 0
    with get_conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute("""SELECT * FROM attendance WHERE date=%s AND (end_time IS NULL OR end_time='')
                           FOR UPDATE SKIP LOCKED""", (today,))
            for row in cur.fetchall() or []:
                _refresh_open_duty_group(cur, row)
                cutoff = _role_cutoff_minutes(cur, row)
                if cutoff is not None and minute >= cutoff:
                    if _close_attendance_row(cur, row, cutoff, "系统自动签退（服务计至岗位结束）"):
                        count += 1
    return {"ok": True, "msg": f"自动签退完成：{count} 位", "count": count}
