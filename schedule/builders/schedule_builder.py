# schedule_builder.py

import os
import logging
import re
import psycopg2
import traceback
import threading
import pandas as pd

from datetime import datetime
from zoneinfo import ZoneInfo


def malaysia_today():
    """取得马来西亚当地日期，供现有卫生排班默认日期使用。"""
    return datetime.now(ZoneInfo("Asia/Kuala_Lumpur")).date()

from db import get_db, db_query, get_conn
from psycopg2.extras import RealDictCursor
from sqlalchemy import create_engine, text
from lunar_rules import get_special_day_info, get_next_day_remove_info
from schedule.services.publish_service import is_schedule_published, mark_schedule_need_republish
from schedule.builders.time_utils import (
    parse_min,
    min_to_ampm,
    fix_time_format,
    normalize_time_text,
    choose_split_time,
)

from schedule.builders.flatten_builder import (
    flatten_arranged_for_db
)

from schedule.services.smart_assignment_engine import (
    load_place_history_cache,
    get_rotation_preferred_place,
    update_place_history_cache,
    calculate_best_place,
    PLACE_ROTATION_ENABLED,
    PLACE_ROTATION_LOOKBACK,
)

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

DATA_DIR = os.path.join(BASE_DIR, "data")

FIXED_FILE = os.path.join(
    DATA_DIR,
    "fixed_schedule.xlsx"
)
PREBOOK_FILE = os.path.join(BASE_DIR, "prebook_schedule.xlsx")
OUTPUT_FILE = os.path.join(BASE_DIR, "schedule_output.txt")
DATABASE_URL = os.environ.get("DATABASE_URL")
engine = create_engine(
    DATABASE_URL,
    pool_pre_ping=True,
    pool_recycle=300,
) if DATABASE_URL else None
VOLUNTEER_SIGNUP_URL = "https://gyt-checkin-sg.onrender.com/volunteer"


_FILE_CACHE_LOCK = threading.Lock()
_FILE_CACHE = {}


def _cached_excel(path, *, sheet_name=None):
    """
    按文件修改时间缓存 Excel。

    返回副本，避免调用方修改缓存内的 DataFrame。
    """
    if not os.path.exists(path):
        return None

    key = (os.path.abspath(path), sheet_name)
    mtime_ns = os.stat(path).st_mtime_ns

    cached = _FILE_CACHE.get(key)

    if cached and cached["mtime_ns"] == mtime_ns:
        value = cached["value"]
        return value.copy() if hasattr(value, "copy") else value

    with _FILE_CACHE_LOCK:
        cached = _FILE_CACHE.get(key)

        if cached and cached["mtime_ns"] == mtime_ns:
            value = cached["value"]
            return value.copy() if hasattr(value, "copy") else value

        if sheet_name is None:
            value = pd.read_excel(path)
        else:
            value = pd.read_excel(
                path,
                sheet_name=sheet_name,
            )

        _FILE_CACHE[key] = {
            "mtime_ns": mtime_ns,
            "value": value,
        }

        return value.copy() if hasattr(value, "copy") else value


def clear_schedule_builder_excel_cache(path=None):
    """
    Excel 被外部流程修改后可主动清除缓存。
    不传 path 时清除全部。
    """
    with _FILE_CACHE_LOCK:
        if path is None:
            _FILE_CACHE.clear()
            return

        abs_path = os.path.abspath(path)

        for key in list(_FILE_CACHE):
            if key[0] == abs_path:
                _FILE_CACHE.pop(key, None)


DUTY_TARGETS = {
    "normal": {
        "卫生": 2,
        "绿观音堂": 1,
        "绿活动中心": 1,
        "橙观音堂": 1,
        "橙活动中心": 1,
        "黄观音堂": 1,
        "黄活动中心": 1,
    },

    "lunar_1_15": {
        "卫生": 3,
        "绿观音堂": 1,
        "绿活动中心": 1,
        "橙观音堂": 2,
        "橙活动中心": 2,
        "黄观音堂": 2,
        "黄活动中心": 2,
    },

    "buddhist_festival": {
        "卫生": 3,
        "绿观音堂": 2,
        "绿活动中心": 2,
        "橙观音堂": 2,
        "橙活动中心": 2,
        "黄观音堂": 2,
        "黄活动中心": 2,
    },
}


def get_duty_targets(template_type="normal"):
    return DUTY_TARGETS.get(
        template_type,
        DUTY_TARGETS["normal"]
    )

def get_shortage_targets(template_type):
    return DUTY_TARGETS.get(
        template_type,
        DUTY_TARGETS["normal"]
    )


def build_master_table_section(arranged):
    setup_master = format_people_inline(
        arranged.get("设师父供台", [])
    )

    remove_master = format_people_inline(
        arranged.get("收师父供台", [])
    )

    section = ""

    if setup_master:
        section += f"""
6:00am~8:00am 或 
6:00am~完成供台工作
设师父供台:
{setup_master}
"""

    if remove_master:
        section += f"""
12:00pm~2:00pm
收师父供台:
{remove_master}
12pm的香结束之后，请下供桌。
"""

    return section


def patch_schedule_for_date(date_str, only_signup_id=None):
    """
    发布后的补排。

    - 正常先走原有整日计算逻辑。
    - only_signup_id 有值时，只写入这一次报名的 assignment。
    - 如果正常算法没有产生这位「值班」报名，则启动单人 fallback，
      让发布后的临时报名不会一直卡在 pending。
    """

    try:
        # V2 单笔值班补排：只安排本次报名，已有排班仅作不可变参考。
        if only_signup_id is not None:
            signup = db_query("""
                select id, volunteer_id, name, signup_date, role,
                       start_time, end_time, status
                from volunteer_schedule_signups
                where id=%s and signup_date=%s
                  and coalesce(status,'pending') <> 'cancelled'
            """, (int(only_signup_id), date_str), fetchone=True)
            if signup and signup.get('role') == '值班':
                inserted, _ = _replace_duty_signup_atomic(int(only_signup_id), date_str)
                return inserted

        # 单笔值班补排即使整日计算失败，也必须继续尝试单人安全补排。
        # 例如 fixed_schedule.xlsx 缺失时，不能让当天报名永久停在 pending。
        assigned_rows = []
        try:
            date_obj, arranged, assigned_rows, special_info, remove_info = \
                calculate_schedule_for_date(date_str, patch_mode=True)
        except Exception as calc_error:
            if only_signup_id is None:
                raise
            print("⚠️ 整日计算失败，改用单人补排：", repr(calc_error))
            traceback.print_exc()

        print("========== PATCH DEBUG ==========")
        print("日期:", date_str)
        print("only_signup_id:", only_signup_id)
        print("理论排班数量:", len(assigned_rows))

        for r in assigned_rows:
            print(
                r.get("signup_id"),
                r.get("role"),
                r.get("assigned_place"),
                r.get("shift_label"),
                r.get("start_time"),
                r.get("end_time")
            )

        # =========================================================
        # 发布后单笔补排保险：只针对「值班」
        # =========================================================
        if only_signup_id is not None:
            target_id = int(only_signup_id)

            target_rows = [
                r for r in assigned_rows
                if r.get("signup_id") is not None
                and int(r.get("signup_id")) == target_id
            ]

            if not target_rows:
                signup = db_query("""
                    select
                        id,
                        volunteer_id,
                        name,
                        signup_date,
                        role,
                        start_time,
                        end_time,
                        status
                    from volunteer_schedule_signups
                    where id = %s
                    and coalesce(status, 'pending') <> 'cancelled'
                """, (target_id,), fetchone=True)

                if signup and signup.get("role") == "值班":

                    def _to_minutes(value):
                        if value is None:
                            return None

                        txt = str(value).replace("：", ":").strip().lower().replace(" ", "")

                        if re.match(r"^\d{1,2}(am|pm)$", txt):
                            txt = txt.replace("am", ":00am").replace("pm", ":00pm")

                        for fmt in ("%H:%M", "%H:%M:%S", "%I:%M%p"):
                            try:
                                dt = datetime.strptime(txt, fmt)
                                return dt.hour * 60 + dt.minute
                            except Exception:
                                pass

                        return None

                    def _to_ampm(minutes):
                        hour = minutes // 60
                        minute = minutes % 60
                        suffix = "am" if hour < 12 else "pm"
                        hour12 = hour % 12 or 12
                        return f"{hour12}:{minute:02d}{suffix}"

                    def _shift_of(minutes):
                        if minutes < 10 * 60:
                            return "绿"
                        if minutes < 14 * 60:
                            return "橙"
                        return "黄"

                    def _choose_place(shift, volunteer_id):
                        # 财政特殊规则：STW-152 永远活动中心
                        if str(volunteer_id or "").strip().upper() == "STW-152":
                            return "活动中心"

                        from schedule.builders.duty_v2 import MEAL_CENTER_IDS, is_meal_center_day
                        if (is_meal_center_day(date_str)
                                and str(volunteer_id or "").strip().upper() in MEAL_CENTER_IDS
                                and start_min < 780):
                            if (start_min, end_min) == (600, 1080) and shift == "黄":
                                return "观音堂"
                            return "活动中心"

                        rows = db_query("""
                            select assigned_place, count(*) as cnt
                            from volunteer_schedule_assignments
                            where assignment_date = %s
                            and role = '值班'
                            and shift_label = %s
                            and assigned_place in ('观音堂', '活动中心')
                            group by assigned_place
                        """, (date_str, shift), fetchall=True) or []

                        counts = {"观音堂": 0, "活动中心": 0}
                        for row in rows:
                            place = row.get("assigned_place")
                            if place in counts:
                                counts[place] = int(row.get("cnt") or 0)

                        if counts["观音堂"] <= counts["活动中心"]:
                            return "观音堂"
                        return "活动中心"

                    start_min = _to_minutes(signup.get("start_time"))
                    end_min = _to_minutes(signup.get("end_time"))

                    if start_min is None:
                        start_min = 10 * 60
                    if end_min is None:
                        end_min = 14 * 60

                    if end_min > start_min:
                        segments = []

                        # 4 小时或以上：与原有发布后补排规则一致，拆两段
                        if end_min - start_min >= 4 * 60:
                            mid = start_min + ((end_min - start_min) // 2)
                            segments = [
                                (start_min, mid),
                                (mid, end_min),
                            ]
                        else:
                            segments = [(start_min, end_min)]

                        last_place = None

                        for seg_start, seg_end in segments:
                            shift = _shift_of(seg_start)
                            place = _choose_place(
                                shift,
                                signup.get("volunteer_id")
                            )

                            # 两段时尽量换地点；STW-152 除外
                            if (
                                last_place is not None
                                and not (
                                    str(signup.get("volunteer_id") or "").strip().upper() == "STW-152"
                                    or (is_meal_center_day(date_str)
                                        and str(signup.get("volunteer_id") or "").strip().upper() in MEAL_CENTER_IDS
                                        and start_min < 780)
                                )
                                and place == last_place
                            ):
                                place = "活动中心" if place == "观音堂" else "观音堂"

                            target_rows.append({
                                "signup_id": target_id,
                                "volunteer_id": signup.get("volunteer_id"),
                                "name": signup.get("name"),
                                "role": "值班",
                                "shift_label": shift,
                                "assigned_place": place,
                                "start_time": _to_ampm(seg_start),
                                "end_time": _to_ampm(seg_end),
                            })

                            last_place = place

                        print(
                            "✅ fallback 自动补排：",
                            signup.get("name"),
                            len(target_rows),
                            "笔"
                        )

            # 单笔 patch 只交目标 signup 的 rows 给数据库
            if target_rows:
                assigned_rows = target_rows

        print("=================================")

        inserted = sync_patch_assignments(
            date_str,
            assigned_rows,
            only_signup_id=only_signup_id
        )

        print(f"✅ Patch 完成，共新增 {inserted} 笔 assignment")
        return inserted

    except Exception as e:
        print("❌ patch_schedule_for_date 失败：", e)
        traceback.print_exc()
        return 0

# 卫生统一公平轮排：自动排班、发布后补排共用同一算法。
_CLEAN_NO_HALL = {'葉荔銖', '葉茘銖', '叶荔铢'}


def _clean_hall_restricted(target_date):
    """仅大日子限制指定义工负责佛堂卫生；普通日正常公平轮排。"""
    from datetime import date
    day = date.fromisoformat(str(target_date)[:10])
    info = get_special_day_info(day) or {}
    return info.get('template_type') in ('lunar_1_15', 'buddhist_festival') or bool(info.get('special_names'))


_CLEAN_PLACES = ('佛堂', '二楼', '楼梯')


def _clean_identity(person):
    return str(person.get('volunteer_id') or person.get('name') or person.get('姓名') or '').strip()


def _choose_fair_cleaning(people, target_date, cursor=None, reserved=None):
    """返回每人唯一的主要卫生地点；两人共同清洁楼梯仅在展示层补充。"""
    from itertools import permutations
    from datetime import date, timedelta

    reserved = reserved or {}
    occupied = set(reserved)
    people = list(people)[:max(0, 3 - len(occupied))]
    if not people:
        return []

    # 一人只存一个主要岗位，避免数据库重复计算签到及历史次数。
    # 两人负责佛堂、二楼；三人分别负责三个地点。
    total = len(people) + len(occupied)
    required = _CLEAN_PLACES[:min(total, 3)]
    places = [place for place in required if place not in occupied]
    if len(places) != len(people):
        return []

    history = {}
    def fetch(cur):
        cur.execute("""
            SELECT volunteer_id, name, assigned_place, assignment_date
            FROM volunteer_schedule_assignments
            WHERE role='卫生' AND assignment_date < %s
              AND assigned_place IN ('佛堂卫生','二楼卫生','楼梯卫生')
              AND COALESCE(status,'assigned') <> 'cancelled'
        """, (str(target_date)[:10],))
        for row in cur.fetchall():
            identity = str(row.get('volunteer_id') or row.get('name') or '').strip()
            place = str(row['assigned_place']).replace('卫生', '')
            history.setdefault(identity, {}).setdefault(place, set()).add(str(row['assignment_date'])[:10])

    if cursor is not None:
        fetch(cursor)
    else:
        with get_conn() as conn:
            with conn.cursor(cursor_factory=RealDictCursor) as cur:
                fetch(cur)

    yesterday = (date.fromisoformat(str(target_date)[:10]) - timedelta(days=1)).isoformat()
    best = None
    best_score = None
    for perm in permutations(people, len(places)):
        pairs = list(zip(perm, places))
        if any(place == '佛堂' and str(person.get('name') or person.get('姓名') or '').strip() in _CLEAN_NO_HALL
               for person, place in pairs) and _clean_hall_restricted(target_date):
            continue
        repeat, counts, recent = 0, [], []
        for person, place in pairs:
            dates = history.get(_clean_identity(person), {}).get(place, set())
            repeat += yesterday in dates
            counts.append(len(dates))
            recent.append(max(dates) if dates else '')
        # 昨日不重复优先；其次照顾轮值最多者，再考虑最近一次日期。
        score = (repeat, sum(counts), max(counts), tuple(sorted(recent, reverse=True)))
        if best_score is None or score < best_score:
            best, best_score = pairs, score
    if best is None:
        raise ValueError('卫生排班没有符合人员限制的可行组合')
    return best


def rebuild_published_cleaning_assignments(date_str):
    """发布后仅重新分配卫生（最多三处），保留其他岗位和管理员锁定项。"""
    with get_conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            # 同一天的卫生重排串行化，防止两名义工同时报名造成重复。
            cur.execute("SELECT pg_advisory_xact_lock(hashtext(%s))", ("cleaning:" + str(date_str),))
            cur.execute("""
                SELECT id, volunteer_id, name, start_time, end_time
                FROM volunteer_schedule_signups
                WHERE signup_date=%s AND role='卫生'
                  AND COALESCE(status, 'pending') <> 'cancelled'
                ORDER BY created_at, id
            """, (date_str,))
            signups = cur.fetchall()
            cur.execute("""
                SELECT signup_id, volunteer_id, name, assigned_place
                FROM volunteer_schedule_assignments
                WHERE assignment_date=%s AND role='卫生'
                  AND COALESCE(status, 'assigned') <> 'cancelled'
                  AND COALESCE(locked_by_admin, false)=true
            """, (date_str,))
            locked = cur.fetchall()
            locked_ids = {int(x['signup_id']) for x in locked if x.get('signup_id') is not None}
            locked_people = {str(x.get('volunteer_id') or x.get('name') or '').strip() for x in locked}
            def place_of(raw):
                v = str(raw or '')
                return v.replace('卫生', '').strip() if v.replace('卫生', '').strip() in ('佛堂', '二楼', '楼梯') else None
            locked_places = {place_of(x['assigned_place']) for x in locked}
            locked_places.discard(None)
            # 只安排最多三位，重复报名及锁定的义工不再重复分配。
            unique, seen = [], set(locked_people)
            for x in signups:
                identity = str(x.get('volunteer_id') or x.get('name') or x['id']).strip()
                if int(x['id']) in locked_ids or identity in seen:
                    continue
                seen.add(identity)
                unique.append(x)
            # 发布后已有的安排保持稳定；只有缺位或人员退出时才补位。
            cur.execute("""
                SELECT signup_id, volunteer_id, name, assigned_place
                FROM volunteer_schedule_assignments
                WHERE assignment_date=%s AND role='卫生'
                  AND COALESCE(status,'assigned') <> 'cancelled'
                  AND COALESCE(locked_by_admin,false)=false
            """, (date_str,))
            existing = cur.fetchall()
            active = {_clean_identity(person) for person in unique}
            preserved = []
            used_places = set(locked_places)
            used_people = set()
            needed = set(_CLEAN_PLACES[:min(3, len(unique) + len(locked_people))])
            for row in existing:
                place = place_of(row.get('assigned_place'))
                identity = _clean_identity(row)
                if (identity in active and identity not in used_people
                        and place in needed and place not in used_places
                        and not (place == '佛堂' and _clean_hall_restricted(date_str)
                                 and str(row.get('name') or '').strip() in _CLEAN_NO_HALL)):
                    preserved.append(row)
                    used_people.add(identity)
                    used_places.add(place)
            remaining = [person for person in unique if _clean_identity(person) not in used_people]
            chosen = _choose_fair_cleaning(remaining, date_str, cursor=cur,
                                           reserved={place: True for place in used_places})
            # 所有新安排先算好，再在同一事务内删除旧的非锁定卫生记录。
            preserved_signup_ids = [int(row['signup_id']) for row in preserved if row.get('signup_id') is not None]
            cur.execute("""
                DELETE FROM volunteer_schedule_assignments
                WHERE assignment_date=%s AND role='卫生'
                  AND COALESCE(locked_by_admin, false)=false
                  AND NOT (signup_id = ANY(%s))
            """, (date_str, preserved_signup_ids))
            for x, place in chosen:
                cur.execute("""
                    INSERT INTO volunteer_schedule_assignments
                      (signup_id, volunteer_id, name, assignment_date, role,
                       shift_label, assigned_place, start_time, end_time,
                       status, remarks, assignment_source, locked_by_admin)
                    VALUES (%s,%s,%s,%s,'卫生','卫生',%s,%s,%s,
                            'assigned','发布后自动安排卫生','system',false)
                """, (x['id'], x['volunteer_id'], x['name'], date_str,
                      place + '卫生', *_cleaning_times(date_str, x['start_time'], x['end_time'])))
            # 先清理没有分配到的报名，再以 assignments 为准恢复状态。
            cur.execute("""
                UPDATE volunteer_schedule_signups
                SET status='pending', assigned_place=NULL
                WHERE signup_date=%s AND role='卫生'
                  AND COALESCE(status,'pending') <> 'cancelled'
            """, (date_str,))
            cur.execute("""
                UPDATE volunteer_schedule_signups s
                SET status='assigned', assigned_place=a.assigned_place
                FROM volunteer_schedule_assignments a
                WHERE s.id=a.signup_id AND s.signup_date=%s
                  AND s.role='卫生' AND a.assignment_date=%s
                  AND a.role='卫生' AND COALESCE(a.status,'assigned') <> 'cancelled'
                  AND COALESCE(s.status,'pending') <> 'cancelled'
            """, (date_str, date_str))
        conn.commit()
    return len(chosen) + len(preserved) + len(locked)


def sync_schedule_after_signup_change(signup_id, action="upsert", changed_by="system"):
    """
    V2 统一同步函数

    action:
    - upsert = 新增 / 修改报名后同步
    - cancel = 取消报名后同步

    原则：
    - 发布前：只改 signups，不动 assignments
    - 发布后：只处理这个 signup_id 相关 assignment
    """

    signup = db_query("""
        select
            id,
            volunteer_id,
            name,
            signup_date,
            role,
            status
        from volunteer_schedule_signups
        where id = %s
    """, (int(signup_id),), fetchone=True)

    if not signup:
        print("❌ sync_schedule_after_signup_change：找不到 signup", signup_id)
        return 0

    date_str = str(signup["signup_date"])

    # 发布前的未来报名：只保存报名，等待负责人正式排班。
    # 当天的「值班」报名例外：立即单人补排，不改变其他人的既有排班。
    # 使用马来西亚日期，避免 Render 服务器 UTC 日期与观音堂当地日期不一致。
    from zoneinfo import ZoneInfo
    today_my = datetime.now(ZoneInfo("Asia/Kuala_Lumpur")).date().isoformat()
    published = is_schedule_published(date_str)
    same_day_duty = date_str == today_my and signup.get("role") == "值班"

    if not published and not same_day_duty:
        print("ℹ️ 尚未发布，未来报名暂不建立 assignments：", signup_id, date_str)
        return 0

    # 卫生报名发布后必须同步全部卫生位置（最多三人）；不影响值班。
    if signup.get("role") == "卫生":
        if not published:
            return 0
        count = rebuild_published_cleaning_assignments(date_str)
        mark_schedule_need_republish(date_str)
        print("✅ 卫生重新安排完成：", date_str, "人数：", count)
        return count

    # 自动补排只处理值班；卫生、供台、佛台由各自流程安排。
    # 取消报名仍可清理该报名原有记录。
    if action != "cancel" and signup.get("status") != "cancelled" and signup.get("role") != "值班":
        print("ℹ️ 非值班报名，交由专用岗位排班流程：", signup_id, signup.get("role"))
        return 0

    # ✅ 发布后取消：只删除这个人的 assignment
    if action == "cancel" or signup.get("status") == "cancelled":

        deleted = db_query("""
            delete from volunteer_schedule_assignments
            where signup_id = %s
            and coalesce(locked_by_admin, false) = false
            returning id
        """, (int(signup_id),), fetchall=True)

        deleted_count = len(deleted or [])

        print(
            "✅ 已取消报名并删除 assignment：",
            signup_id,
            signup.get("name"),
            "删除数量：",
            deleted_count
        )

        if published and deleted_count > 0:
            mark_schedule_need_republish(date_str)

        return deleted_count

    # V2 安全补排：在同一事务中计算并新增缺口；失败时自动回滚。
    try:
        inserted_count, deleted_count = _replace_duty_signup_atomic(int(signup_id), date_str)
    except Exception as exc:
        print("❌ V2 报名补排失败，原排班已回滚保留：", repr(exc))
        traceback.print_exc()
        return 0

    if published and (deleted_count > 0 or inserted_count > 0):
        mark_schedule_need_republish(date_str)
    return inserted_count
    
def _replace_duty_signup_atomic(signup_id, date_str):
    """在同一事务中仅补入本报名尚未覆盖的值班区间。"""
    from schedule.builders.duty_v2 import PLACES, plan_for_date

    # 历史只读，不能在事务中触发另一条连接写入。
    history = load_place_history_cache(target_date=date_str)
    with get_conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            # 同一天的值班补排串行化，避免两笔报名并发读到相同空位。
            cur.execute("SELECT pg_advisory_xact_lock(hashtext(%s))", ("duty:" + str(date_str),))
            cur.execute("""
                SELECT id, volunteer_id, name, start_time, end_time, role, status
                FROM volunteer_schedule_signups
                WHERE id=%s AND signup_date=%s FOR UPDATE
            """, (signup_id, date_str))
            signup = cur.fetchone()
            if not signup or signup['role'] != '值班' or signup.get('status') == 'cancelled':
                raise ValueError('报名不存在、不是值班或已取消')

            cur.execute("""
                SELECT id, signup_id, volunteer_id, assigned_place, start_time, end_time,
                       COALESCE(locked_by_admin,false) AS locked_by_admin
                FROM volunteer_schedule_assignments
                WHERE assignment_date=%s AND role='值班'
                  AND COALESCE(status,'assigned') <> 'cancelled'
                FOR UPDATE
            """, (date_str,))
            old_rows = cur.fetchall()
            target = [r for r in old_rows if r.get('signup_id') is not None
                      and int(r['signup_id']) == signup_id]
            if any(r['locked_by_admin'] for r in target):
                return 0, 0
            start = _wa6_minutes(signup['start_time'])
            end = _wa6_minutes(signup['end_time'])
            covered = []
            for row in target:
                a, b = _wa6_minutes(row['start_time']), _wa6_minutes(row['end_time'])
                if not (start <= a < b <= end and row['assigned_place'] in PLACES):
                    raise ValueError(f"报名 {signup_id} 的已有安排与报名时间或地点冲突，请负责人核对")
                covered.append((a, b, row['assigned_place']))
            if not _wa6_gaps(start, end, [(a, b) for a, b, _ in covered]):
                return 0, 0
            existing = [r for r in old_rows if r not in target]
            person = dict(signup)
            person['signup_id'] = signup_id
            cur.execute("""
                SELECT volunteer_id, assigned_place FROM volunteer_schedule_assignments
                WHERE assignment_date=%s AND role='卫生'
                  AND COALESCE(status,'assigned') <> 'cancelled'
            """, (date_str,))
            arranged = plan_for_date([person], existing=existing, history=history,
                            cleaning=_v2_cleaning_rows(cur.fetchall()), target_date=date_str,
                            patch_mode=True, preserved=covered)
            if not arranged:
                raise ValueError('V2 未能生成有效值班安排，保留原有记录')

            proposed = [dict(item, assigned_place=key[1:], shift_label=key[0]) for key, item in arranged]
            additions = plan_2200_safe_duty_merge(
                [signup], [dict(row, role='值班') for row in target], proposed
            )
            for item in additions:
                cur.execute("""
                    INSERT INTO volunteer_schedule_assignments
                      (signup_id, volunteer_id, name, assignment_date, role,
                       shift_label, assigned_place, start_time, end_time,
                       status, remarks, assignment_source, locked_by_admin)
                    VALUES (%s,%s,%s,%s,'值班',%s,%s,%s,%s,
                            'assigned','发布后自动补排','system',false)
                """, (signup_id, signup['volunteer_id'], signup['name'], date_str,
                      item['shift_label'], item['assigned_place'],
                      min_to_ampm(_wa6_minutes(item['start_time'])),
                      min_to_ampm(_wa6_minutes(item['end_time']))))
            cur.execute("""
                UPDATE volunteer_schedule_signups
                SET status='assigned'
                WHERE id=%s AND COALESCE(status,'pending') <> 'cancelled'
            """, (signup_id,))
        conn.commit()
    return len(additions), 0


def repair_unassigned_duty_for_date(date_str):
    """只补指定日期缺漏的值班报名，不重排已有义工；可重复安全执行。

    返回 {checked, repaired, failed, skipped}，供负责人维护入口或一次性脚本调用。
    """
    from datetime import date as _date
    _date.fromisoformat(str(date_str))
    signups = db_query("""
        select s.id, s.name
        from volunteer_schedule_signups s
        where s.signup_date = %s
          and s.role = '值班'
          and coalesce(s.status, 'pending') <> 'cancelled'
          and not exists (
              select 1 from volunteer_schedule_assignments a
              where a.signup_id = s.id
                and a.assignment_date = s.signup_date
                and a.role = '值班'
          )
        order by s.id
    """, (date_str,), fetchall=True) or []
    result = {"checked": len(signups), "repaired": [], "failed": [], "skipped": []}
    for signup in signups:
        sid = int(signup["id"])
        try:
            # 再查一次，避免重复补排。
            exists = db_query("""
                select id from volunteer_schedule_assignments
                where signup_id=%s and assignment_date=%s and role='值班'
                limit 1
            """, (sid, date_str), fetchone=True)
            if exists:
                result["skipped"].append(sid)
                continue
            count = patch_schedule_for_date(date_str, only_signup_id=sid)
            if count > 0:
                result["repaired"].append(sid)
            else:
                result["failed"].append(sid)
        except Exception:
            traceback.print_exc()
            result["failed"].append(sid)
    print("🛠️ 缺漏值班补排结果：", result)
    return result


def choose_cleaning_place_for_patch(date_str, volunteer_id):

    places = ["佛堂卫生", "二楼卫生", "楼梯卫生"]

    last = db_query("""
        select assigned_place
        from volunteer_schedule_assignments
        where volunteer_id = %s
        and role = '卫生'
        and assignment_date < %s
        and assigned_place in ('佛堂卫生', '二楼卫生', '楼梯卫生')
        order by assignment_date desc, id desc
        limit 1
    """, (volunteer_id, date_str), fetchone=True)

    last_place = last["assigned_place"] if last else None

    today_rows = db_query("""
        select assigned_place, count(*) as cnt
        from volunteer_schedule_assignments
        where assignment_date = %s
        and role = '卫生'
        and assigned_place in ('佛堂卫生', '二楼卫生', '楼梯卫生')
        group by assigned_place
    """, (date_str,), fetchall=True)

    counts = {p: 0 for p in places}

    for r in today_rows:
        counts[r["assigned_place"]] = int(r["cnt"])

    candidates = [p for p in places if p != last_place]

    if not candidates:
        candidates = places

    candidates.sort(key=lambda p: counts.get(p, 0))

    return candidates[0]

    
def sync_patch_assignments(date_str, assigned_rows, only_signup_id=None):

    # ✅ 如果这次 patch 的是卫生报名：
    # 删除当天旧卫生 assignments，再重写当天卫生安排
    if only_signup_id is not None:

        signup = db_query("""
            select role
            from volunteer_schedule_signups
            where id = %s
        """, (int(only_signup_id),), fetchone=True)

        if signup and signup.get("role") == "卫生":

            db_query("""
                delete from volunteer_schedule_assignments
                where assignment_date = %s
                and role = '卫生'
                and coalesce(locked_by_admin, false) = false
            """, (date_str,))

            cleaning_rows = []

            for r in assigned_rows:
                if r.get("role") != "卫生":
                    continue

                if r.get("signup_id") is None:
                    continue

                cleaning_rows.append(r)

            inserted = 0

            for r in cleaning_rows:

                db_query("""
                    insert into volunteer_schedule_assignments
                    (
                        signup_id,
                        volunteer_id,
                        name,
                        assignment_date,
                        role,
                        shift_label,
                        assigned_place,
                        start_time,
                        end_time,
                        status,
                        remarks,
                        assignment_source,
                        locked_by_admin
                    )
                    values
                    (
                        %s, %s, %s, %s,
                        %s, %s, %s,
                        %s, %s,
                        'assigned',
                        '发布后自动重排卫生',
                        'system',
                        false
                    )
                """, (
                    int(r["signup_id"]),
                    r.get("volunteer_id"),
                    r.get("name"),
                    date_str,
                    r.get("role"),
                    r.get("shift_label"),
                    r.get("assigned_place"),
                    r.get("start_time"),
                    r.get("end_time"),
                ))

                db_query("""
                    update volunteer_schedule_signups
                    set status='assigned'
                    where id=%s
                """, (int(r["signup_id"]),))

                inserted += 1

            return inserted

    rows = db_query("""
        select
            signup_id,
            shift_label,
            assigned_place,
            start_time,
            end_time,
            coalesce(locked_by_admin, false) as locked_by_admin
        from volunteer_schedule_assignments
        where assignment_date=%s
    """, (date_str,), fetchall=True)

    locked_signup_ids = set()

    existing_keys = set()

    for r in rows:
        if r["signup_id"] is None:
            continue

        if r.get("locked_by_admin"):
            locked_signup_ids.add(int(r["signup_id"]))

        existing_keys.add((
            int(r["signup_id"]),
            r.get("shift_label"),
            r.get("assigned_place"),
            str(r.get("start_time") or ""),
            str(r.get("end_time") or ""),
        ))

    print("已有 assignment key：", existing_keys)

    new_rows = []

    patched_cleaning_signup_ids = set()

    for r in assigned_rows:

        signup_id = r.get("signup_id")

        if signup_id is None:
            continue

        signup_id = int(signup_id)

        if signup_id in locked_signup_ids:
            continue
                
        if only_signup_id is not None and signup_id != int(only_signup_id):
            continue
                
        key = (
            int(signup_id),
            r.get("shift_label"),
            r.get("assigned_place"),
            str(r.get("start_time") or ""),
            str(r.get("end_time") or ""),
        )

        if key in existing_keys:
            continue

        new_rows.append(r)
        existing_keys.add(key)

    print("需要新增：", len(new_rows))

    for r in new_rows:
        print(
            "新增 assignment：",
            r["signup_id"],
            r["name"],
            r["role"],
            r["assigned_place"],
            r.get("start_time"),
            r.get("end_time"),
        )

        db_query("""
            insert into volunteer_schedule_assignments
            (
                signup_id,
                volunteer_id,
                name,
                assignment_date,
                role,
                shift_label,
                assigned_place,
                start_time,
                end_time,
                status,
                remarks,
                assignment_source,
                locked_by_admin
            )
            values
            (
                %s, %s, %s, %s,
                %s, %s, %s,
                %s, %s,
                'assigned',
                '发布后自动补排',
                'system',
                false
            )
        """, (
            int(r["signup_id"]),
            r.get("volunteer_id"),
            r.get("name"),
            date_str,
            r.get("role"),
            r.get("shift_label"),
            r.get("assigned_place"),
            r.get("start_time"),
            r.get("end_time"),
        ))

        db_query("""
            update volunteer_schedule_signups
            set status='assigned'
            where id=%s
        """, (int(r["signup_id"]),))

    return len(new_rows)

def _v2_cleaning_context(result):
    context = {}
    for key, place in (("佛堂卫生", "观音堂"), ("二楼卫生", "活动中心"), ("楼梯卫生", "活动中心")):
        for person in result.get(key, []):
            if isinstance(person, dict):
                identity = str(person.get("volunteer_id") or person.get("编号") or "").strip().upper()
                if identity:
                    context.setdefault(identity, set()).add(place)
    return {identity: next(iter(places)) for identity, places in context.items() if len(places) == 1}


def _v2_cleaning_rows(rows):
    result = {}
    for row in rows:
        result.setdefault(row.get("assigned_place"), []).append(row)
    return _v2_cleaning_context(result)


def auto_assign_new_duty(result, target_date=None):
    """V2：覆盖优先、历史公平、按需换岗；仅处理本次 result 的值班人员。"""
    from schedule.builders.duty_v2 import plan_for_date
    duty_keys = [f"{shift}{place}" for shift in ("绿", "橙", "黄")
                 for place in ("观音堂", "活动中心")]
    pool = [dict(person) for key in duty_keys for person in result.get(key, [])
            if isinstance(person, dict)]
    # 历史仅作次级决策，不改变数据库中的任何历史记录。
    history = load_place_history_cache()
    rows = plan_for_date(pool, history=history, cleaning=_v2_cleaning_context(result), target_date=target_date,
                patch_mode=True)
    for key in duty_keys:
        result[key] = []
    for key, person in rows:
        result[key].append(person)
    return result


def load_prebook_input(target_date_str):
    if not os.path.exists(PREBOOK_FILE):
        return pd.DataFrame(
            columns=[
                "姓名",
                "岗位",
                "开始时间",
                "结束时间",
                "优先岗位",
                "备注",
            ]
        )

    df = _cached_excel(
        PREBOOK_FILE,
        sheet_name="预报名",
    )

    if df is None:
        return pd.DataFrame(
            columns=[
                "姓名",
                "岗位",
                "开始时间",
                "结束时间",
                "优先岗位",
                "备注",
            ]
        )

    df.columns = df.columns.astype(str).str.strip()

    need_cols = [
        "姓名",
        "岗位",
        "日期",
        "开始时间",
        "结束时间",
    ]

    missing = [
        column
        for column in need_cols
        if column not in df.columns
    ]

    if missing:
        raise ValueError(
            f"prebook_schedule.xlsx 缺少栏位：{missing}"
        )

    df["日期"] = pd.to_datetime(
        df["日期"],
        errors="coerce",
    ).dt.strftime("%Y-%m-%d")

    df = df[
        df["日期"] == target_date_str
    ].copy()

    if df.empty:
        return pd.DataFrame(
            columns=[
                "姓名",
                "岗位",
                "开始时间",
                "结束时间",
                "优先岗位",
                "备注",
            ]
        )

    df["姓名"] = df["姓名"].astype(str).str.strip()
    df["岗位"] = (
        df["岗位"]
        .astype(str)
        .str.strip()
        .map(normalize_job_name)
    )
    df["开始时间"] = (
        df["开始时间"]
        .astype(str)
        .str.strip()
    )
    df["结束时间"] = (
        df["结束时间"]
        .astype(str)
        .str.strip()
    )
    df["优先岗位"] = ""

    if "备注" not in df.columns:
        df["备注"] = ""
    else:
        df["备注"] = (
            df["备注"]
            .astype(str)
            .str.strip()
        )

    return df[
        [
            "姓名",
            "岗位",
            "开始时间",
            "结束时间",
            "优先岗位",
            "备注",
        ]
    ].copy()

def get_latest_date_from_prebook():
    if not os.path.exists(PREBOOK_FILE):
        return None

    df = _cached_excel(
        PREBOOK_FILE,
        sheet_name="预报名",
    )

    if df is None:
        return None

    df.columns = df.columns.astype(str).str.strip()

    if "日期" not in df.columns:
        return None

    dates = pd.to_datetime(
        df["日期"],
        errors="coerce",
    ).dropna()

    if dates.empty:
        return None

    return dates.max().to_pydatetime()

def merge_signup_and_prebook(signup_df, prebook_df):
    if signup_df is None or signup_df.empty:
        return prebook_df.copy()

    if prebook_df is None or prebook_df.empty:
        return signup_df.copy()

    merged = pd.concat([signup_df, prebook_df], ignore_index=True)

    merged = merged.drop_duplicates(
        subset=["姓名", "岗位", "开始时间", "结束时间"],
        keep="first"
    ).reset_index(drop=True)

    return merged

# ===== 星期映射 =====
WEEKDAY_MAP = {
    0: "星期一",
    1: "星期二",
    2: "星期三",
    3: "星期四",
    4: "星期五",
    5: "星期六",
    6: "星期日",
}

DEFAULT_TIME = {
    "佛台": ("08:00", "10:00"),
    "整理佛台": ("08:00", "10:00"),
    "佛堂卫生": ("08:00", "10:00"),
    "二楼卫生": ("08:00", "10:00"),
    "楼梯卫生": ("08:00", "10:00"),
    "设师父供台": ("06:00", "08:00"),
    "师父供台": ("06:00", "08:00"),
    "观音堂": ("10:00", "14:00"),
    "活动中心": ("10:00", "14:00"),
    "绿观音堂": ("08:00", "10:00"),
    "绿活动中心": ("08:00", "10:00"),
}

SPECIAL_DEFAULT_TIME = {
    "佛台": ("06:00", "08:00"),
    "整理佛台": ("06:00", "08:00"),
    "佛堂卫生": ("06:00", "08:00"),
    "二楼卫生": ("06:00", "08:00"),
    "楼梯卫生": ("06:00", "08:00"),
    "设师父供台": ("06:00", "08:00"),
    "师父供台": ("06:00", "08:00"),
    "观音堂": ("10:00", "14:00"),
    "活动中心": ("10:00", "14:00"),
    "绿观音堂": ("08:00", "10:00"),
    "绿活动中心": ("08:00", "10:00"),
}


def save_assignment_history(date_obj, result):
    if not engine:
        print("⚠️ 没有 DATABASE_URL，不能保存 assignment_history")
        return

    records = []

    def add_records(names, job):
        for n in names:
            if n:
                records.append({
                    "date": date_obj.strftime("%Y-%m-%d"),
                    "name": str(n).strip(),
                    "role": job
                })

    for key in ["橙观音堂", "橙活动中心", "黄观音堂", "黄活动中心"]:
        for item in result.get(key, []):
            name = item[0]
            job = "观音堂" if "观音堂" in key else "活动中心"
            add_records([name], job)

    add_records(result.get("佛堂卫生", []), "佛堂卫生")
    add_records(result.get("二楼卫生", []), "二楼卫生")
    add_records(result.get("楼梯卫生", []), "楼梯卫生")
    add_records(result.get("整理佛台", []), "整理佛台")
    add_records(result.get("设师父供台", []), "设师父供台")

    if not records:
        return

    date_str = date_obj.strftime("%Y-%m-%d")

    with engine.begin() as conn:
        # 重新生成同一天时，先删旧记录，避免重复
        conn.execute(
            text("delete from assignment_history where date = :date"),
            {"date": date_str}
        )

        for r in records:
            conn.execute(
                text("""
                    insert into assignment_history (date, name, role)
                    values (:date, :name, :role)
                """),
                r
            )


def load_supabase_signups(target_date_str):
    database_url = os.environ.get("DATABASE_URL")
    if not database_url:
        return pd.DataFrame(columns=["姓名", "岗位", "开始时间", "结束时间", "优先岗位", "备注"])

    with psycopg2.connect(database_url) as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute("""
                select id, volunteer_id, name, role, start_time, end_time
                from volunteer_schedule_signups
                where signup_date = %s
                and coalesce(status, 'pending') <> 'cancelled'
                order by created_at
            """, (target_date_str,))
            rows = cur.fetchall()

    if not rows:
        return pd.DataFrame(columns=["姓名", "岗位", "开始时间", "结束时间", "优先岗位", "备注"])

    data = []
    for r in rows:
        data.append({
            "姓名": r["name"],
            "岗位": r["role"],
            "开始时间": r["start_time"],
            "结束时间": r["end_time"],
            "优先岗位": "",
            "signup_id": r["id"],
            "volunteer_id": r["volunteer_id"],
            "备注": "义工网页报名",
        })

    return pd.DataFrame(data)


def update_assigned_places(target_date, assigned_rows):
    date_str = str(target_date)

    with get_conn() as conn:
        with conn.cursor() as cur:

            cur.execute("""
                delete from volunteer_schedule_assignments
                where assignment_date = %s
            """, (date_str,))

            for row in assigned_rows:
                signup_id = row.get("signup_id") or row.get("id")
                volunteer_id = row.get("volunteer_id")
                name = row.get("name") or row.get("姓名")
                role = row.get("role") or row.get("岗位")
                shift_label = row.get("shift_label")
                assigned_place = row.get("assigned_place")
                start_time = row.get("start_time")
                end_time = row.get("end_time")
                remarks = row.get("remarks") or row.get("备注")

                if not name or not role or not assigned_place:
                    continue

                cur.execute("""
                    insert into volunteer_schedule_assignments (
                        signup_id,
                        volunteer_id,
                        name,
                        assignment_date,
                        role,
                        shift_label,
                        assigned_place,
                        start_time,
                        end_time,
                        status,
                        remarks,
                        created_at
                    )
                    values (
                        %s, %s, %s, %s, %s, %s, %s, %s, %s, 'assigned', %s, now()
                    )
                """, (
                    signup_id,
                    volunteer_id,
                    name,
                    date_str,
                    role,
                    shift_label,
                    assigned_place,
                    start_time,
                    end_time,
                    remarks
                ))

                if signup_id:
                    cur.execute("""
                        update volunteer_schedule_signups
                        set status = 'assigned'
                        where id = %s
                        and coalesce(status, 'pending') <> 'cancelled'
                    """, (signup_id,))
                else:
                    cur.execute("""
                        update volunteer_schedule_signups
                        set status = 'assigned'
                        where signup_date = %s
                        and name = %s
                        and role = %s
                        and coalesce(status, 'pending') <> 'cancelled'
                    """, (
                        date_str,
                        name,
                        role
                    ))

        conn.commit()




# ================================================================
# 22:00 安全预演：只读数据库，不修改排班、发布状态或 WhatsApp 队列。
# ================================================================
def _dry_run_2200_gaps(start, end, intervals):
    """Pure interval coverage check shared by DB dry-run and offline simulation."""
    cursor = start
    missing = []
    for a, b in sorted(intervals):
        if b <= cursor or a >= end:
            continue
        if a > cursor:
            missing.append((cursor, min(a, end)))
        cursor = max(cursor, min(b, end))
        if cursor >= end:
            break
    if cursor < end:
        missing.append((cursor, end))
    return missing


def simulate_2200_coverage_offline():
    """No database or network: exercise the same interval coverage used by dry-run."""
    scenarios = [
        ('完整排班', (600, 840), [(600, 720), (720, 840)], []),
        ('只排前半段', (600, 840), [(600, 720)], [(720, 840)]),
        ('中间漏排', (600, 840), [(600, 660), (720, 840)], [(660, 720)]),
        ('重叠不等于完整', (600, 840), [(600, 720), (660, 780)], [(780, 840)]),
        ('没有排班', (600, 840), [], [(600, 840)]),
    ]
    def show(pair):
        return f'{pair[0]//60:02d}:{pair[0]%60:02d}-{pair[1]//60:02d}:{pair[1]%60:02d}'
    checks = []
    for label, (start, end), existing, expected in scenarios:
        actual = _dry_run_2200_gaps(start, end, existing)
        checks.append({
            'scenario': label,
            'passed': actual == expected,
            'missing_intervals': [show(x) for x in actual],
        })
    return {
        'all_passed': all(x['passed'] for x in checks),
        'checks': checks,
        'database_access': False,
        'writes_performed': 0,
        'safe_to_publish': False,
    }


def dry_run_2200_missing_assignments(target_date):
    """比较值班报名、现有排班及理论排班；发现问题时只报告，不写入。"""
    from datetime import date as _date
    date_str = _date.fromisoformat(str(target_date)).isoformat()

    def minutes(value):
        if value is None:
            return None
        raw = str(value).replace("：", ":").strip().lower().replace(" ", "")
        if re.fullmatch(r"\d{1,2}(am|pm)", raw):
            raw = raw.replace("am", ":00am").replace("pm", ":00pm")
        for fmt in ("%H:%M:%S", "%H:%M", "%I:%M%p"):
            try:
                t = datetime.strptime(raw, fmt)
                return t.hour * 60 + t.minute
            except ValueError:
                continue
        return None

    def gaps(start, end, intervals):
        return _dry_run_2200_gaps(start, end, intervals)

    def fmt(interval):
        def one(m):
            return f"{m // 60:02d}:{m % 60:02d}"
        return f"{one(interval[0])}-{one(interval[1])}"

    with get_conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute("""
                SELECT id, volunteer_id, name, role, start_time, end_time, status
                FROM volunteer_schedule_signups
                WHERE signup_date=%s AND role='值班'
                  AND COALESCE(status,'pending') <> 'cancelled'
                ORDER BY id
            """, (date_str,))
            signups = cur.fetchall()
            cur.execute("""
                SELECT id, signup_id, volunteer_id, name, role, shift_label,
                       assigned_place, start_time, end_time,
                       COALESCE(locked_by_admin,false) AS locked_by_admin
                FROM volunteer_schedule_assignments
                WHERE assignment_date=%s
                  AND COALESCE(status,'assigned') <> 'cancelled'
                ORDER BY id
            """, (date_str,))
            existing = cur.fetchall()
            cur.execute("""
                SELECT COALESCE(is_published,false) AS is_published
                FROM schedule_day_flags WHERE flag_date=%s
            """, (date_str,))
            flag = cur.fetchone()

    # 计算理论结果：本函数本身不调用任何写入函数。
    _, _, proposed, _, _ = calculate_schedule_for_date(date_str)
    proposed = [r for r in proposed if r.get('role') == '值班'
                and r.get('signup_id') is not None]
    by_signup = {}
    for row in existing:
        if row.get('role') == '值班' and row.get('signup_id') is not None:
            by_signup.setdefault(int(row['signup_id']), []).append(row)
    proposed_by_signup = {}
    for row in proposed:
        proposed_by_signup.setdefault(int(row['signup_id']), []).append(row)

    report = {
        'date': date_str,
        'published': bool(flag and flag['is_published']),
        'signup_count': len(signups),
        'existing_assignment_count': len(existing),
        'existing_locked_count': sum(bool(r['locked_by_admin']) for r in existing),
        'fully_covered': [],
        'missing': [],
        'warnings': [],
        'safe_to_publish': False,
        'writes_performed': 0,
    }
    for signup in signups:
        sid = int(signup['id'])
        start, end = minutes(signup['start_time']), minutes(signup['end_time'])
        if start is None or end is None or end <= start:
            report['warnings'].append(f"报名 {sid} 时间无法解析：{signup['start_time']} ~ {signup['end_time']}")
            continue
        old_intervals = []
        for row in by_signup.get(sid, []):
            a, b = minutes(row['start_time']), minutes(row['end_time'])
            if a is None or b is None or b <= a:
                report['warnings'].append(f"已有排班 {row['id']} 时间格式错误")
            else:
                old_intervals.append((a, b))
        missing = gaps(start, end, old_intervals)
        if not missing:
            report['fully_covered'].append({'signup_id': sid, 'name': signup['name']})
            continue
        proposed_intervals = []
        for row in proposed_by_signup.get(sid, []):
            a, b = minutes(row.get('start_time')), minutes(row.get('end_time'))
            if a is not None and b is not None and b > a:
                proposed_intervals.append((a, b))
        theoretical_gaps = gaps(start, end, old_intervals + proposed_intervals)
        report['missing'].append({
            'signup_id': sid, 'name': signup['name'],
            'missing_intervals': [fmt(x) for x in missing],
            'theory_can_cover_missing': not bool(theoretical_gaps),
            'uncovered_even_with_theory': [fmt(x) for x in theoretical_gaps],
            'existing_locked': any(r['locked_by_admin'] for r in by_signup.get(sid, [])),
        })
    # 仅供人工审查；不代表可以安全自动发布。
    return report

def insert_2200_assignments_if_empty(target_date, assigned_rows):
    """22:00 专用：只允许空白日期插入；绝不删除既有排班。

    返回插入数量。事务内再次检查发布状态和已有记录。
    """
    date_str = str(target_date)
    if not assigned_rows or not isinstance(assigned_rows, (list, tuple)):
        raise ValueError("22:00 排班为空")
    for index, row in enumerate(assigned_rows, 1):
        if not isinstance(row, dict):
            raise ValueError(f"第 {index} 条排班格式错误")
        if not (row.get("name") or row.get("姓名")) or not (row.get("role") or row.get("岗位")) or not row.get("assigned_place"):
            raise ValueError(f"第 {index} 条排班缺少姓名、岗位或地点")
        if not row.get("start_time") or not row.get("end_time"):
            raise ValueError(f"第 {index} 条排班缺少开始或结束时间")

    with get_conn() as conn:
        with conn.cursor() as cur:
            # 同日期的自动执行程序需要遵守同一 advisory lock。
            # 锁住日标记，确保本函数自身的检查和写入在一个事务中。
            cur.execute("""
                INSERT INTO schedule_day_flags (flag_date)
                VALUES (%s) ON CONFLICT (flag_date) DO NOTHING
            """, (date_str,))
            cur.execute("""
                SELECT coalesce(is_published, false)
                FROM schedule_day_flags WHERE flag_date=%s FOR UPDATE
            """, (date_str,))
            state = cur.fetchone()
            if (state['is_published'] if isinstance(state, dict) else state[0]):
                raise RuntimeError("当天已经发布，禁止22:00自动写入")
            cur.execute("SELECT count(*) FROM volunteer_schedule_assignments WHERE assignment_date=%s", (date_str,))
            existing = cur.fetchone()
            if int(existing['count'] if isinstance(existing, dict) else existing[0]):
                raise RuntimeError("当天已有人工或其他排班，禁止22:00自动写入")

            for row in assigned_rows:
                sid = row.get("signup_id") or row.get("id")
                cur.execute("""
                    INSERT INTO volunteer_schedule_assignments
                    (signup_id, volunteer_id, name, assignment_date, role,
                     shift_label, assigned_place, start_time, end_time,
                     status, remarks, created_at)
                    VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,'assigned',%s,now())
                """, (sid, row.get("volunteer_id"), row.get("name") or row.get("姓名"),
                      date_str, row.get("role") or row.get("岗位"),
                      row.get("shift_label"), row.get("assigned_place"),
                      row.get("start_time"), row.get("end_time"),
                      row.get("remarks") or row.get("备注")))
                if sid:
                    cur.execute("""
                        UPDATE volunteer_schedule_signups SET status='assigned'
                        WHERE id=%s AND signup_date=%s
                          AND coalesce(status,'pending') <> 'cancelled'
                    """, (sid, date_str))
        conn.commit()
    return len(assigned_rows)

def load_last_assignment():
    if not engine:
        return {}

    try:
        with engine.connect() as conn:
            rows = conn.execute(text("""
                select distinct on (name)
                    name, role
                from assignment_history
                order by name, date desc, id desc
            """)).mappings().all()

        return {r["name"]: r["role"] for r in rows}

    except Exception as e:
        print("load_last_assignment error:", e)
        return {}
    
def load_yesterday_hygiene_assignment(date_obj):
    if not engine:
        return {}

    yesterday = (pd.to_datetime(date_obj) - pd.Timedelta(days=1)).strftime("%Y-%m-%d")

    try:
        with engine.connect() as conn:
            rows = conn.execute(text("""
                select distinct on (name)
                    name, role
                from assignment_history
                where date = :date
                  and role in ('佛堂卫生', '二楼卫生', '楼梯卫生')
                order by name, id desc
            """), {"date": yesterday}).mappings().all()

        return {r["name"]: r["role"] for r in rows}

    except Exception as e:
        print("load_yesterday_hygiene_assignment error:", e)
        return {}

def assign_hygiene_no_same_as_yesterday(hygiene_names, date_obj):
    jobs = ["佛堂卫生", "二楼卫生", "楼梯卫生"]
    no_fotang_names = _CLEAN_NO_HALL if _clean_hall_restricted(date_obj) else set()

    yesterday_map = load_yesterday_hygiene_assignment(date_obj)

    result = {
        "佛堂卫生": [],
        "二楼卫生": [],
        "楼梯卫生": []
    }

    used = set()

    for job in jobs:
        candidates = []

        for name in hygiene_names:
            name = str(name).strip()

            if not name or name in used:
                continue

            if job == "佛堂卫生" and name in no_fotang_names:
                continue

            # 核心规则：不要做昨天同一个岗位
            if yesterday_map.get(name) != job:
                candidates.append(name)

        # 如果没人可选，才放宽允许重复昨天岗位
        if not candidates:
            for name in hygiene_names:
                name = str(name).strip()

                if not name or name in used:
                    continue

                if job == "佛堂卫生" and name in no_fotang_names:
                    continue

                candidates.append(name)

        if candidates:
            chosen = candidates[0]
            result[job].append(chosen)
            used.add(chosen)

    return result

def parse_time_str(t):
    if pd.isna(t):
        return None
    s = str(t).replace("：", ":").strip()
    if not s:
        return None
    return s


def get_weekday_name(date_obj):
    return WEEKDAY_MAP[date_obj.weekday()]


def load_fixed_schedule():
    if not os.path.exists(FIXED_FILE):
        raise FileNotFoundError(
            f"找不到 fixed_schedule.xlsx：{FIXED_FILE}"
        )

    buddhist_df = _cached_excel(
        FIXED_FILE,
        sheet_name="佛台固定",
    )

    if buddhist_df is None:
        raise ValueError("❌ 必须有【佛台固定】sheet")

    buddhist_df.columns = (
        buddhist_df.columns
        .astype(str)
        .str.strip()
    )

    try:
        cleaning_df = _cached_excel(
            FIXED_FILE,
            sheet_name="卫生固定",
        )
        cleaning_df.columns = (
            cleaning_df.columns
            .astype(str)
            .str.strip()
        )
    except ValueError:
        cleaning_df = pd.DataFrame(
            columns=[
                "星期",
                "佛堂卫生",
                "二楼卫生",
                "楼梯卫生1",
                "楼梯卫生2",
            ]
        )

    return buddhist_df, cleaning_df

def fix_time_range(text):
    text = fix_time_format(text.replace("：", ":") if isinstance(text, str) else text)

    # 1030-1230pm → 10:30am~12:30pm
    text = re.sub(
        r"(\d{3,4})(am|pm)?\s*[-~]\s*(\d{3,4})(am|pm)",
        lambda m: f"{fix_time_format(m.group(1)+ (m.group(2) or 'am'))}~{fix_time_format(m.group(3)+m.group(4))}",
        text,
        flags=re.IGNORECASE
    )

    return text


def fix_time_range_v2(text):
    """
    修复：
    10 - 2 pm → 10am~2pm
    10-2pm → 10am~2pm
    10 - 2pm → 10am~2pm
    """

    text = str(text).replace("：", ":")

    def repl(m):
        h1 = int(m.group(1))
        h2 = int(m.group(2))
        ap2 = m.group(3).lower()

        # 推断第一个时间
        ap1 = "am" if h1 < h2 else ap2

        return f"{h1}{ap1}~{h2}{ap2}"

    text = re.sub(
        r"\b(\d{1,2})\s*[-~]\s*(\d{1,2})\s*(am|pm)\b",
        repl,
        text,
        flags=re.IGNORECASE
    )

    return text



def normalize_time_range(text):
    import re

    if not text:
        return None, None

    s = str(text).replace("：", ":").lower().strip()
    s = s.replace("～", "~").replace("-", "~")
    s = s.replace(".", ":")
    s = re.sub(r"\s+", " ", s)

    # 12:00pm~3:00pm
    m = re.search(r"(\d{1,2}:\d{2}(?:am|pm))\s*~\s*(\d{1,2}:\d{2}(?:am|pm))", s)
    if m:
        return m.group(1), m.group(2)

    # 4~6pm
    m = re.search(r"(\d{1,2})\s*~\s*(\d{1,2})(am|pm)", s)
    if m:
        start_hour = int(m.group(1))
        end_hour = int(m.group(2))
        suffix = m.group(3)

        # 特别规则：
        # 10-12pm / 9-12pm / 11-12pm 这种，前一个通常应视为 am
        if suffix == "pm" and start_hour < end_hour and end_hour == 12:
            return f"{start_hour}:00am", f"{end_hour}:00pm"

        return f"{start_hour}:00{suffix}", f"{end_hour}:00{suffix}"

    # 12pm 5pm
    m = re.findall(r"(\d{1,2})(am|pm)", s)
    if len(m) >= 2:
        return f"{m[0][0]}:00{m[0][1]}", f"{m[1][0]}:00{m[1][1]}"

    return None, None

def get_fixed_people(date_obj, buddhist_df, cleaning_df):
    weekday = get_weekday_name(date_obj)

    result = {
        "整理佛台": [],
        "佛堂卫生": [],
        "二楼卫生": [],
        "楼梯卫生": [],
    }

    if not buddhist_df.empty:
        buddhist_df = buddhist_df.copy()
        buddhist_df.columns = buddhist_df.columns.astype(str).str.strip()

        if "星期" not in buddhist_df.columns:
            raise ValueError(f"❌【佛台固定】缺少栏位：星期。当前栏位：{list(buddhist_df.columns)}")

        buddhist_row = buddhist_df[buddhist_df["星期"].astype(str).str.strip() == weekday]

        print("DEBUG weekday =", weekday)
        print("DEBUG buddhist_row =", buddhist_row)

        if not buddhist_row.empty:
            row = buddhist_row.iloc[0]
            name_cols = [c for c in buddhist_df.columns if str(c).startswith("姓名")]

            for col in name_cols:
                if pd.notna(row[col]) and str(row[col]).strip():
                    result["整理佛台"].append(str(row[col]).strip())

    if not cleaning_df.empty:
        cleaning_df = cleaning_df.copy()
        cleaning_df.columns = cleaning_df.columns.astype(str).str.strip()

        if "星期" in cleaning_df.columns:
            cleaning_row = cleaning_df[cleaning_df["星期"].astype(str).str.strip() == weekday]

            if not cleaning_row.empty:
                row = cleaning_row.iloc[0]

                if "佛堂卫生" in cleaning_df.columns and pd.notna(row.get("佛堂卫生")) and str(row.get("佛堂卫生")).strip():
                    result["佛堂卫生"].append(str(row.get("佛堂卫生")).strip())

                if "二楼卫生" in cleaning_df.columns and pd.notna(row.get("二楼卫生")) and str(row.get("二楼卫生")).strip():
                    result["二楼卫生"].append(str(row.get("二楼卫生")).strip())

                for col in ["楼梯卫生1", "楼梯卫生2"]:
                    if col in cleaning_df.columns and pd.notna(row.get(col)) and str(row.get(col)).strip():
                        result["楼梯卫生"].append(str(row.get(col)).strip())

    return result

def load_buddha_override(date_obj):
    """读取指定日期的 Supabase 佛台覆盖名单。

    None = 没有特别调整，沿用固定轮值。
    []   = 已保存全部请假，不得恢复固定轮值。
    [..] = 当天完整最终名单（不是按位置替换的差异列表）。

    数据库故障时直接抛错，避免错误名单被发布或发往 WhatsApp。
    """
    date_str = date_obj.strftime("%Y-%m-%d") if hasattr(date_obj, "strftime") else str(date_obj)
    with get_conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute("""
                SELECT names
                FROM public.schedule_buddha_overrides
                WHERE duty_date = %s
            """, (date_str,))
            row = cur.fetchone()

    if row is None:
        return None

    names = row["names"]
    if not isinstance(names, list):
        raise ValueError(f"{date_str} 佛台覆盖名单格式错误，停止排班")
    return list(dict.fromkeys(
        name.strip() for name in names
        if isinstance(name, str) and name.strip()
    ))


def normalize_job_name(job):
    job = str(job).strip()

    mapping = {
        "佛台": "整理佛台",
        "整理佛台": "整理佛台",
        "卫生": "卫生",
        "佛堂卫生": "佛堂卫生",
        "二楼卫生": "二楼卫生",
        "楼梯卫生": "楼梯卫生",
        "设师父供台": "设师父供台",
        "师父供台": "设师父供台",
        "观音堂": "观音堂",
        "活动中心": "活动中心",
        "绿观音堂": "绿观音堂",
        "绿活动中心": "绿活动中心",
    }
    return mapping.get(job, job)

def parse_signup_line_multi(text):
    text = str(text).replace("：", ":").strip()
    if not text:
        return []

    text = text.replace("　", " ")
    text = re.sub(r"\s+", " ", text)

    # 统一常见字
    text = text.replace("衛生", "卫生")

    # ===== 全日规则 =====
    is_full_day = "全日" in text

    # 全日先去掉，避免被吃进名字
    clean_text = text.replace("全日", "").strip()

    # 抓时间
    start, end = normalize_time_range(clean_text)

    # 如果写了全日但没写时间，默认 10am~6pm
    if is_full_day and (not start or not end):
        start, end = "10:00am", "6:00pm"

    role_text = clean_text
    if start:
        role_text = role_text.replace(start, "")
    if end:
        role_text = role_text.replace(end, "")
    role_text = role_text.replace("~", " ").replace("-", " ")
    role_text = re.sub(r"\s+", " ", role_text).strip()

    role_text = role_text.replace("&", "/").replace("＆", "/").replace("和", "/")

    job_keywords = ["活动中心", "观音堂", "卫生", "佛台", "值班"]

    found = []
    for kw in job_keywords:
        start_pos = 0
        while True:
            pos = role_text.find(kw, start_pos)
            if pos == -1:
                break
            found.append((pos, kw))
            start_pos = pos + len(kw)

    found.sort(key=lambda x: x[0])

    if not found:
        m = re.match(r"^([A-Za-z\u4e00-\u9fff·•.]+)", role_text)
        if not m:
            return []
        name = m.group(1).rstrip(".").strip()
        return [{
            "姓名": name,
            "岗位": "值班",
            "开始时间": start,
            "结束时间": end,
            "优先岗位": "",
            "备注": "",
        }]

    first_pos = found[0][0]
    name = role_text[:first_pos].strip().rstrip(".")

    if not name:
        return []

    records = []

    for _, kw in found:
        if kw == "卫生":
            job = "卫生"
            job_start, job_end = None, None
        elif kw == "观音堂":
            job = "观音堂"
            job_start, job_end = start, end
        elif kw == "活动中心":
            job = "活动中心"
            job_start, job_end = start, end
        elif kw == "佛台":
            job = "整理佛台"
            job_start, job_end = start, end
        elif kw == "值班":
            job = "值班"
            job_start, job_end = start, end
        else:
            continue

        records.append({
            "姓名": name,
            "岗位": job,
            "开始时间": job_start,
            "结束时间": job_end,
            "优先岗位": "",
            "备注": "",
        })

    dedup = []
    seen = set()
    for r in records:
        key = (r["姓名"], r["岗位"], r["开始时间"], r["结束时间"])
        if key not in seen:
            seen.add(key)
            dedup.append(r)

    return dedup

def parse_signup_line(text):
    text = str(text).replace("：", ":").strip()
    if not text:
        return None

    text = text.replace("　", " ")
    text = re.sub(r"\s+", " ", text)

    # 先定义岗位关键词
    job_keywords = ["活动中心", "观音堂", "卫生", "佛台", "值班"]

    found_job = None
    found_pos = None

    for kw in job_keywords:
        pos = text.find(kw)
        if pos >= 0:
            if found_pos is None or pos < found_pos:
                found_job = kw
                found_pos = pos

    # 时间先抓出来
    start, end = normalize_time_range(text)

    if found_job is not None:
        before_job = text[:found_pos].strip()
        after_job = text[found_pos + len(found_job):].strip()

        # 名字通常在岗位前面；如果岗位前面还有时间，要去掉
        name = before_job

        # 去掉名字后面可能混进去的时间
        name = re.sub(r"\d{1,2}[:.]?\d{0,2}\s*(?:am|pm)?\s*[-~]?\s*\d{0,2}[:.]?\d{0,2}\s*(?:am|pm)?", "", name, flags=re.I).strip()
        name = name.rstrip(".").strip()

        rest = f"{found_job} {after_job}".strip()
    else:
        # 没岗位关键词时，抓开头名字
        m = re.match(r"^([A-Za-z\u4e00-\u9fff·•.]+)", text)
        if not m:
            return None

        name = m.group(1).rstrip(".").strip()
        rest = text[len(m.group(0)):].strip()
        found_job = None

    # 最终岗位映射
    if found_job == "卫生":
        job = "卫生"
    elif found_job == "观音堂":
        job = "观音堂"
    elif found_job == "活动中心":
        job = "活动中心"
    elif found_job == "佛台":
        job = "整理佛台"
    elif found_job == "值班":
        job = "值班"
    else:
        # 没写岗位时，默认值班
        job = "值班"

    return {
        "姓名": name,
        "岗位": job,
        "开始时间": start,
        "结束时间": end,
        "优先岗位": "",
        "备注": "",
    }

def auto_assign_cleaning_roles(result, signup_df, target_date=None):
    """兼容旧入口；与正式排班使用同一公平轮排算法。"""
    people, seen = [], set()
    for _, row in signup_df.iterrows():
        if str(row.get('岗位', '')).strip() != '卫生':
            continue
        person = row.to_dict()
        person['name'] = str(row.get('姓名', '')).strip()
        identity = _clean_identity(person)
        if identity and identity not in seen:
            people.append(person)
            seen.add(identity)
    for place in _CLEAN_PLACES:
        result[place + '卫生'] = []
    if not people:
        return result
    if target_date is None and not signup_df.empty and '日期' in signup_df.columns:
        target_date = str(signup_df.iloc[0]['日期'])[:10]
    target_date = target_date or malaysia_today().isoformat()
    pairs = _choose_fair_cleaning(people[:3], target_date)
    for person, place in pairs:
        result[place + '卫生'].append(person['name'])
    if len(people) == 2:
        result['楼梯卫生'] = [person['name'] for person in people[:2]]
    elif len(people) == 1:
        # 单人三处仅作显示；正式数据库只存一个主要岗位。
        person = people[0]['name']
        for place in _CLEAN_PLACES:
            if place != '佛堂' or not _clean_hall_restricted(target_date) or person not in _CLEAN_NO_HALL:
                result[place + '卫生'] = [person]
    return result


def normalize_signup(df, is_special_day=False):
    rows = []

    for _, r in df.iterrows():
        name = str(r.get("姓名", "")).strip()
        wishes = str(r.get("岗位意向", "")).strip()
        start = parse_time_str(r.get("开始时间", ""))
        end = parse_time_str(r.get("结束时间", ""))
        priority = str(r.get("优先岗位", "")).strip()
        note = str(r.get("备注", "")).strip()

        if not name or not wishes:
            continue

        jobs = [x.strip() for x in wishes.split(",") if x.strip()]
        for raw_job in jobs:
            job = normalize_job_name(raw_job)

            job_start = start
            job_end = end

            if not job_start or not job_end:
                if is_special_day and job in SPECIAL_DEFAULT_TIME:
                    job_start, job_end = SPECIAL_DEFAULT_TIME[job]
                elif job in DEFAULT_TIME:
                    job_start, job_end = DEFAULT_TIME[job]

            rows.append({
                "姓名": name,
                "岗位": job,
                "开始时间": job_start,
                "结束时间": job_end,
                "优先岗位": priority,
                "备注": note,
            })

    return pd.DataFrame(rows)


def classify_shift_slot(start_time):
    s = parse_time_str(start_time)
    if not s:
        return "橙"

    for fmt in ("%H:%M:%S", "%H:%M"):
        try:
            dt = datetime.strptime(s, fmt)
            hm = dt.hour * 60 + dt.minute
            if 8 * 60 <= hm < 10 * 60:
                return "绿"
            elif 10 * 60 <= hm < 14 * 60:
                return "橙"
            else:
                return "黄"
        except ValueError:
            pass

    s2 = s.lower().replace(" ", "")
    if "am" in s2 or "pm" in s2:
        for fmt in ("%I:%M%p", "%I.%M%p"):
            try:
                dt = datetime.strptime(s2, fmt)
                hm = dt.hour * 60 + dt.minute
                if 8 * 60 <= hm < 10 * 60:
                    return "绿"
                elif 10 * 60 <= hm < 14 * 60:
                    return "橙"
                else:
                    return "黄"
            except ValueError:
                pass

    return "橙"


def get_person_name(p):
    if isinstance(p, dict):
        return p.get("name") or p.get("姓名")
    if isinstance(p, (list, tuple)):
        return p[0] if p else None
    return p


def assign_jobs(fixed_people, signup_df, special_info, patch_mode=False, cleaning_date=None):
    result = {
        "整理佛台": fixed_people["整理佛台"][:],
        "佛堂卫生": fixed_people["佛堂卫生"][:],
        "二楼卫生": fixed_people["二楼卫生"][:],
        "楼梯卫生": fixed_people["楼梯卫生"][:],
        "设师父供台": [],
        "绿观音堂": [],
        "绿活动中心": [],
        "橙观音堂": [],
        "橙活动中心": [],
        "黄观音堂": [],
        "黄活动中心": [],
    }

    cleaning_signups = []

    for _, r in signup_df.iterrows():
        name = r["姓名"]
        job = r["岗位"]
        start = r["开始时间"]
        end = r["结束时间"]

        signup_id = r.get("signup_id")
        volunteer_id = r.get("volunteer_id")

        person = {
            "name": name,
            "姓名": name,
            "start_time": start,
            "end_time": end,
            "开始时间": start,
            "结束时间": end,
            "signup_id": signup_id,
            "volunteer_id": volunteer_id,
        }

        if job == "整理佛台":
            person["role"] = "整理佛台"
            person["岗位"] = "整理佛台"
            result["整理佛台"].append(person)

        elif job in ["卫生", "佛堂卫生", "二楼卫生", "楼梯卫生"]:
            person["role"] = "卫生"
            person["岗位"] = "卫生"
            cleaning_signups.append(person)

        elif job in ["设师父供台", "供台"]:
            person["role"] = "供台"
            person["岗位"] = "供台"
            result["设师父供台"].append(person)

        elif job == "绿观音堂":
            person["role"] = "值班"
            person["岗位"] = "值班"
            result["绿观音堂"].append(person)

        elif job == "绿活动中心":
            person["role"] = "值班"
            person["岗位"] = "值班"
            result["绿活动中心"].append(person)

        elif job in ["观音堂", "活动中心", "值班"]:
            if not start or not end:
                start = "10:00am"
                end = "2:00pm"

            person["start_time"] = start
            person["end_time"] = end
            person["开始时间"] = start
            person["结束时间"] = end
            person["role"] = "值班"
            person["岗位"] = "值班"

            slot = classify_shift_slot(start)

            if job == "值班":
                key = f"{slot}观音堂"
            else:
                key = f"{slot}{job}"

            result[key].append(person)

    # ✅ 合并固定卫生 + 报名卫生
    all_cleaners = []
    all_cleaners.extend(result["佛堂卫生"])
    all_cleaners.extend(result["二楼卫生"])
    all_cleaners.extend(result["楼梯卫生"])
    all_cleaners.extend(cleaning_signups)

    # ✅ 卫生去重
    unique_cleaners = []
    seen = set()

    for p in all_cleaners:
        if isinstance(p, dict):
            name = p.get("name") or p.get("姓名")
            item = dict(p)
        else:
            name = str(p).strip()
            item = {
                "name": name,
                "姓名": name,
            }

        if not name:
            continue

        if name in seen:
            continue

        seen.add(name)

        item["role"] = "卫生"
        item["岗位"] = "卫生"
        unique_cleaners.append(item)

    # ✅ 重新分配卫生
    result["佛堂卫生"] = []
    result["二楼卫生"] = []
    result["楼梯卫生"] = []

    cleaning_count = len(unique_cleaners)

    # 使用与发布后补排相同的公平轮排算法；不改变其他岗位。
    target_date = cleaning_date or (special_info.get('date') if isinstance(special_info, dict) else None)
    if not target_date and not signup_df.empty and '日期' in signup_df.columns:
        target_date = str(signup_df.iloc[0]['日期'])[:10]
    if not target_date:
        target_date = malaysia_today().isoformat()
    if cleaning_count:
        pairs = _choose_fair_cleaning(unique_cleaners[:3], target_date)
        for person, place in pairs:
            person = dict(person)
            a, b = _cleaning_times(target_date, person.get('start_time'), person.get('end_time'))
            person.update(start_time=a, end_time=b, 开始时间=a, 结束时间=b)
            result[place + '卫生'].append(person)
        # 两人共同负责楼梯、一人兼顾其他地点由名单显示层补充；
        # assignments 只保存每人一条，防止重复签到和历史统计失真。

    if patch_mode:
        result = auto_assign_new_duty(result, target_date=target_date)
    else:
        result = auto_assign_duty(result, target_date=target_date)

    return result

    
def auto_assign_duty(result, target_date=None):
    """V2：覆盖优先、历史公平、按需换岗；仅处理本次 result 的值班人员。"""
    from schedule.builders.duty_v2 import plan_for_date
    duty_keys = [f"{shift}{place}" for shift in ("绿", "橙", "黄")
                 for place in ("观音堂", "活动中心")]
    pool = [dict(person) for key in duty_keys for person in result.get(key, [])
            if isinstance(person, dict)]
    # 历史仅作次级决策，不改变数据库中的任何历史记录。
    history = load_place_history_cache()
    rows = plan_for_date(pool, history=history, cleaning=_v2_cleaning_context(result), target_date=target_date)
    for key in duty_keys:
        result[key] = []
    for key, person in rows:
        result[key].append(person)
    return result


def get_recent_place_counts(volunteer_id):
    """
    读取这位义工最近 N 次值班地点。
    回传：
    {
        "观音堂": 3,
        "活动中心": 5
    }
    """

    counts = {
        "观音堂": 0,
        "活动中心": 0,
    }

    if not PLACE_ROTATION_ENABLED:
        return counts

    if not volunteer_id:
        return counts

    with get_conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute("""
                select assigned_place
                from volunteer_schedule_assignments
                where volunteer_id = %s
                  and role = '值班'
                  and assigned_place in ('观音堂', '活动中心')
                order by assignment_date desc, id desc
                limit %s
            """, (
                volunteer_id,
                PLACE_ROTATION_LOOKBACK
            ))

            rows = cur.fetchall()

    for r in rows:
        place = r.get("assigned_place")

        if place in counts:
            counts[place] += 1

    return counts

def format_people_inline(names, sep="  "):
    if not names:
        return ""

    result = []

    for item in names:
        if isinstance(item, dict):
            name = item.get("name") or item.get("姓名")
        elif isinstance(item, (list, tuple)):
            name = item[0] if item else ""
        else:
            name = item

        if name:
            result.append(str(name))

    return sep.join(result)


def to_ampm_text(t):
    if pd.isna(t):
        return ""

    s = str(t).replace("：", ":").strip()
    if not s:
        return ""

    s_lower = s.lower().replace(" ", "")

    if "am" in s_lower or "pm" in s_lower:
        return s_lower

    for fmt in ("%H:%M:%S", "%H:%M"):
        try:
            dt = datetime.strptime(s, fmt)
            hour = dt.hour
            minute = dt.minute
            suffix = "am" if hour < 12 else "pm"
            hour12 = hour % 12
            if hour12 == 0:
                hour12 = 12
            return f"{hour12}:{minute:02d}{suffix}"
        except ValueError:
            pass

    return s


def format_shift_block(items):
    """WhatsApp 紧凑排版：同地点、同时间合并姓名；姓名上、时间下。"""
    if not items:
        return ""

    groups = {}  # 同时段姓名合并；输出时按开始、结束时间排序
    for item in items:
        if isinstance(item, dict):
            name = item.get("name") or item.get("姓名") or ""
            start = item.get("start_time") or item.get("开始时间")
            end = item.get("end_time") or item.get("结束时间")
        elif isinstance(item, (list, tuple)):
            name = item[0] if len(item) > 0 else ""
            start = item[1] if len(item) > 1 else ""
            end = item[2] if len(item) > 2 else ""
        else:
            name, start, end = item, "", ""

        name = str(name or "").strip()
        if not name:
            continue
        start_txt = to_ampm_text(start) if start else ""
        end_txt = to_ampm_text(end) if end else ""
        key = (start_txt, end_txt)
        names = groups.setdefault(key, [])
        if name not in names:
            names.append(name)

    def _time_order(value):
        value = str(value or "").replace("：", ":").strip().lower().replace(" ", "")
        if not value:
            return (1, 0)
        if re.fullmatch(r"\d{1,2}(am|pm)", value):
            value = value[:-2] + ":00" + value[-2:]
        for fmt in ("%I:%M%p", "%H:%M", "%H:%M:%S"):
            try:
                dt = datetime.strptime(value, fmt)
                return (0, dt.hour * 60 + dt.minute)
            except ValueError:
                continue
        return (1, 0)

    lines = []
    for (start_txt, end_txt), names in sorted(
        groups.items(), key=lambda entry: (_time_order(entry[0][0]), _time_order(entry[0][1])[0], -_time_order(entry[0][1])[1])
    ):
        lines.append("、".join(names))
        if start_txt and end_txt:
            lines.append(f"{start_txt}~{end_txt}")
    return "\n".join(lines)


def _build_unified_roster_message(date_obj, arranged, special_info, remove_info, kind):
    """统一从 WhatsApp 文案中心取格式；保留原有函数入口。"""
    from schedule.services.whatsapp_message_templates import build_roster_message
    return build_roster_message(date_obj, arranged, special_info, remove_info, kind)


def build_normal_message(date_obj, arranged, special_info, remove_info):
    return _build_unified_roster_message(date_obj, arranged, special_info, remove_info, "normal")


def build_lunar_1_15_message(date_obj, arranged, special_info, remove_info):
    return _build_unified_roster_message(date_obj, arranged, special_info, remove_info, "lunar")


def build_buddhist_festival_message(date_obj, arranged, special_info, remove_info):
    return _build_unified_roster_message(date_obj, arranged, special_info, remove_info, "festival")


def main():
    try:
        date_obj = get_latest_date_from_prebook()
        if date_obj is None:
            print("❌ prebook_schedule.xlsx 没有有效日期")
            return

        target_date_str = date_obj.strftime("%Y-%m-%d")
        print(f"自动使用日期：{target_date_str}")

    except Exception as e:
        print(f"❌ 读取日期失败：{e}")
        return

    try:
        message = run_schedule_for_date(target_date_str)

        with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
            f.write(message)

        print("已生成排班文案：", OUTPUT_FILE)
        print("=" * 50)
        print(message)

    except Exception as e:
        print(f"❌ 生成排班失败：{e}")



def calculate_schedule_for_date(date_str, patch_mode=False,):
    from datetime import datetime

    date_obj = datetime.strptime(date_str, "%Y-%m-%d")

    buddhist_df, cleaning_df = load_fixed_schedule()
    fixed_people = get_fixed_people(date_obj, buddhist_df, cleaning_df)
    # 仅替换佛台固定轮值；卫生固定名单仍按原 Excel 读取。
    try:
        with get_conn() as conn:
            with conn.cursor(cursor_factory=RealDictCursor) as cur:
                cur.execute("""
                    SELECT v.name
                    FROM schedule_fixed_buddha_weekly f
                    JOIN volunteers v ON v.id::text = f.volunteer_id::text
                    WHERE f.weekday = %s
                    ORDER BY f.position
                """, (date_obj.weekday(),))
                fixed_people["整理佛台"] = [str(r["name"]).strip() for r in cur.fetchall()]
    except Exception as e:
        print("⚠️ Supabase 佛台固定名单读取失败，暂用 Excel：", repr(e))
    override_names = load_buddha_override(date_obj)

    # 云端保存的是当天的完整最终名单，绝不可用原固定名单补回空位。
    # 特别是 [] 代表全部请假，不是没有设置。
    if override_names is not None:
        fixed_people["整理佛台"] = override_names

    # 初一额外第3位：只追加到当天名单，避免自动排班遗漏已保存的补人。
    with get_conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute("""
                SELECT extra_buddha_person FROM schedule_day_flags
                WHERE flag_date=%s
            """, (date_str,))
            extra_row = cur.fetchone()
    extra_name = str((extra_row or {}).get("extra_buddha_person") or "").strip()
    if extra_name and extra_name not in fixed_people["整理佛台"]:
        fixed_people["整理佛台"].append(extra_name)

    special_info = get_special_day_info(date_obj)
    remove_info = get_next_day_remove_info(date_obj)

    signup_df = load_prebook_input(date_str)
    web_df = load_supabase_signups(date_str)

    if web_df is not None and not web_df.empty:
        signup_df = pd.concat(
            [signup_df, web_df],
            ignore_index=True
        )

    arranged = assign_jobs(fixed_people, signup_df, special_info, patch_mode=patch_mode, cleaning_date=date_str)
    assigned_rows = flatten_arranged_for_db(arranged)

    return date_obj, arranged, assigned_rows, special_info, remove_info


        


def run_schedule_for_date(date_str):
    try:
        date_obj, arranged, assigned_rows, special_info, remove_info = calculate_schedule_for_date(date_str)

        print("========== DEBUG ==========")
        print("排班结果数量:", len(assigned_rows))
        for row in assigned_rows:
            if row.get("role") == "值班":
                print(f"[duty-publish-plan] date={date_str} signup={row.get('signup_id')} "
                      f"volunteer={row.get('volunteer_id')} {row.get('start_time')}–{row.get('end_time')} "
                      f"{row.get('assigned_place')}", flush=True)
        print("===========================")

        try:
            update_assigned_places(date_str, assigned_rows)
        except Exception as e:
            print("⚠️ 写入 Supabase assignments 失败：", e)
            traceback.print_exc()

        if special_info["template_type"] == "normal":
            message = build_normal_message(date_obj, arranged, special_info, remove_info)

        elif special_info["template_type"] == "lunar_1_15":
            message = build_lunar_1_15_message(date_obj, arranged, special_info, remove_info)

        else:
            message = build_buddhist_festival_message(date_obj, arranged, special_info, remove_info)

        return message

    except Exception as e:
        traceback.print_exc()
        return f"❌ 排班失败：{e}"

if __name__ == "__main__":
    main()



# ============================================================================
# Stage 6: 22:00 conservative duty-only merge. Never deletes or updates an
# existing assignment. Not wired to the automatic tick until integration tests.
# ============================================================================
def _wa6_minutes(value):
    from datetime import time as _time
    if isinstance(value, _time):
        return value.hour * 60 + value.minute
    raw = str(value or '').replace("：", ":").strip().lower().replace(' ', '')
    if re.fullmatch(r"\d{1,2}(am|pm)", raw):
        raw = raw[:-2] + ':00' + raw[-2:]
    for fmt in ('%H:%M:%S', '%H:%M', '%I:%M%p'):
        try:
            t = datetime.strptime(raw, fmt)
            return t.hour * 60 + t.minute
        except ValueError:
            pass
    raise ValueError(f'无法识别排班时间: {value!r}')


def _wa6_gaps(start, end, intervals):
    if start >= end:
        raise ValueError('开始时间必须早于结束时间')
    cursor, missing = start, []
    for a, b in sorted(intervals):
        if a >= b:
            raise ValueError('现有排班时间错误')
        if b <= cursor or a >= end:
            continue
        if a > cursor:
            missing.append((cursor, min(a, end)))
        cursor = max(cursor, min(b, end))
        if cursor >= end:
            break
    if cursor < end:
        missing.append((cursor, end))
    return missing


def _wa6_time(m):
    return f'{m // 60:02d}:{m % 60:02d}:00'


def _validate_full_duty_before_publish(signups, rows, *, existing=()):
    from schedule.builders.duty_v2 import FULL_DUTY, PLACES, is_fixed_center, is_full_duty

    start, switch, end = FULL_DUTY
    full_ids = {int(s['id']): s for s in signups if s['role'] == '值班' and is_full_duty(s)}
    grouped = {sid: [] for sid in full_ids}
    # 只有已落库、由负责人编辑且锁定的行才可成为例外。
    manual_ids = {id(row) for row in existing
                  if row.get('assignment_source') == 'admin' and row.get('locked_by_admin') is True}
    for row in rows:
        sid = row.get('signup_id') or row.get('id')
        if (sid is not None and int(sid) in full_ids and row.get('role') == '值班'
                and row.get('status') != 'cancelled'):
            grouped[int(sid)].append((_wa6_minutes(row['start_time']), _wa6_minutes(row['end_time']),
                                     row.get('assigned_place'), id(row) in manual_ids))

    def fits_four_four(segments):
        return any(all((b <= switch and place == morning) or (a >= switch and place == afternoon)
                       for a, b, place, _ in segments)
                   for morning, afternoon in (PLACES, PLACES[::-1]))

    def improves_coverage(sid, segments):
        ordered = sorted(segments)
        if sum(left[2] != right[2] for left, right in zip(ordered, ordered[1:])) > 1:
            return False
        other = {place: [] for place in PLACES}
        for row in rows:
            place = row.get('assigned_place')
            if row.get('role') != '值班' or row.get('status') == 'cancelled' or place not in other:
                continue
            signup_id = row.get('signup_id') or row.get('id')
            if signup_id is not None and int(signup_id) == sid:
                continue
            a = max(start, _wa6_minutes(row['start_time']))
            b = min(end, _wa6_minutes(row['end_time']))
            if a < b:
                other[place].append((a, b))

        def uncovered(candidate):
            return sum(b - a for place in PLACES
                       for a, b in _wa6_gaps(start, end, other[place] + [
                           (a, b) for a, b, location, _ in candidate if location == place]))

        return uncovered(ordered) < min(
            uncovered([(start, switch, morning, False), (switch, end, afternoon, False)])
            for morning, afternoon in (PLACES, PLACES[::-1]))

    exceptions = []
    for sid, segments in grouped.items():
        covered = [(a, b) for a, b, _, _ in segments]
        if (any(not start <= a < b <= end or place not in PLACES for a, b, place, _ in segments)
                or _wa6_gaps(start, end, covered)
                or sum(b - a for a, b in covered) != end - start):
            raise ValueError(f"22:00 全日值班报名 {sid} 有无效时间、地点、缺口或重叠；停止发布")
        if is_fixed_center(full_ids[sid]):
            if any(place != "活动中心" and not manual for _, _, place, manual in segments):
                raise ValueError(f"22:00 全日值班报名 {sid} 与固定活动中心冲突；保留已有安排，请负责人处理")
            continue
        if fits_four_four(segments):
            continue
        manual = [segment for segment in segments if segment[3]]
        automatic = [segment for segment in segments if not segment[3]]
        if not manual and improves_coverage(sid, automatic):
            continue
        if fits_four_four(manual) or not fits_four_four(automatic):
            raise ValueError(f"全日值班报名 {sid} 与强制 4＋4 冲突；"
                             "未符合两地覆盖或负责人锁定安排的例外条件，请负责人核对")
        exceptions.append(sid)
    return exceptions


def plan_2200_safe_duty_merge(signups, existing, proposed):
    """Pure/read-only planner: only adds proposed duty segments, clipped to gaps.

    Fail closed if theoretical rows cannot cover every valid duty signup.
    Existing rows of any role are never altered. No DB access here.
    """
    old_by_signup, new_by_signup = {}, {}
    for row in existing:
        if row.get('role') == '值班' and row.get('signup_id') is not None \
                and str(row.get('status') or 'assigned') != 'cancelled':
            old_by_signup.setdefault(int(row['signup_id']), []).append(row)
    for row in proposed:
        if row.get('role') == '值班' and row.get('signup_id') is not None:
            new_by_signup.setdefault(int(row['signup_id']), []).append(row)
    additions = []
    for signup in signups:
        if signup.get('role') != '值班' or signup.get('status') == 'cancelled':
            continue
        sid = int(signup['id'])
        start, end = _wa6_minutes(signup['start_time']), _wa6_minutes(signup['end_time'])
        old = [(_wa6_minutes(r['start_time']), _wa6_minutes(r['end_time']))
               for r in old_by_signup.get(sid, [])]
        pending = _wa6_gaps(start, end, old)
        candidates = sorted(new_by_signup.get(sid, []),
                            key=lambda r: _wa6_minutes(r['start_time']))
        # Preserve proposed shift boundaries and assigned places. Only clip.
        for row in candidates:
            a, b = _wa6_minutes(row['start_time']), _wa6_minutes(row['end_time'])
            if a >= b or not row.get('assigned_place'):
                raise RuntimeError(f'报名 {sid} 理论排班缺少有效时间/地点')
            for gap_a, gap_b in list(pending):
                x, y = max(a, gap_a), min(b, gap_b)
                if x >= y:
                    continue
                new_row = dict(row)
                new_row.update(signup_id=sid, volunteer_id=signup['volunteer_id'],
                               name=signup['name'], role='值班',
                               start_time=_wa6_time(x), end_time=_wa6_time(y))
                additions.append(new_row)
                pending = _wa6_gaps(start, end, old + [
                    (_wa6_minutes(r['start_time']), _wa6_minutes(r['end_time']))
                    for r in additions if int(r['signup_id']) == sid])
        if pending:
            raise RuntimeError(f'报名 {sid} 理论排班仍有缺漏: {pending}；停止写入')
    return additions


def merge_2200_duty_assignments_guarded(target_date, proposed_rows=None):
    """Opt-in PostgreSQL transaction for duty gaps ONLY. Not called by tick yet.

    Guarded by WA_2200_ALLOW_DB_WRITE=1. Uses day row lock, repeats all reads
    inside transaction and rolls back on incomplete coverage or any failure.
    """
    from datetime import date as _date
    target = _date.fromisoformat(str(target_date)).isoformat()
    if os.getenv('WA_2200_ALLOW_DB_WRITE', '').strip() != '1':
        raise RuntimeError('WA_2200_ALLOW_DB_WRITE 未开启；拒绝写入')
    if proposed_rows is None:
        _, _, proposed_rows, _, _ = calculate_schedule_for_date(target)
    with get_conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute('INSERT INTO schedule_day_flags (flag_date) VALUES (%s) '
                        'ON CONFLICT (flag_date) DO NOTHING', (target,))
            cur.execute('SELECT is_published FROM schedule_day_flags '
                        'WHERE flag_date=%s FOR UPDATE', (target,))
            state = cur.fetchone()
            if state and state['is_published']:
                raise RuntimeError('日期已发布；禁止22:00自动补排')
            cur.execute('SELECT id, volunteer_id, name, role, start_time, end_time, status '
                        'FROM volunteer_schedule_signups WHERE signup_date=%s '
                        "AND role='值班' AND coalesce(status,'pending') <> 'cancelled' "
                        'ORDER BY id FOR UPDATE', (target,))
            signups = cur.fetchall()
            cur.execute('SELECT signup_id, volunteer_id, name, role, start_time, '
                        'end_time, status FROM volunteer_schedule_assignments '
                        'WHERE assignment_date=%s FOR UPDATE', (target,))
            existing = cur.fetchall()
            additions = plan_2200_safe_duty_merge(signups, existing, proposed_rows)
            for row in additions:
                cur.execute("""INSERT INTO volunteer_schedule_assignments
                    (signup_id, volunteer_id, name, assignment_date, role,
                     shift_label, assigned_place, start_time, end_time,
                     status, remarks, created_at)
                    VALUES (%s,%s,%s,%s,'值班',%s,%s,%s,%s,'assigned',%s,now())""",
                    (row['signup_id'], row['volunteer_id'], row['name'], target,
                     row.get('shift_label'), row['assigned_place'],
                     row['start_time'], row['end_time'],
                     row.get('remarks') or row.get('备注')))
            # Re-read actual DB rows before committing; any gap rolls back.
            cur.execute('SELECT signup_id, volunteer_id, name, role, start_time, '
                        'end_time, status FROM volunteer_schedule_assignments '
                        'WHERE assignment_date=%s', (target,))
            after = cur.fetchall()
            plan_2200_safe_duty_merge(signups, after, [])
        conn.commit()
    return {'date': target, 'inserted': len(additions), 'status': 'merged'}


# 22:00 atomic duty merge + publish. Non-duty assignments are preserved;
# this function deliberately does not synthesize missing non-duty roles.
def merge_and_publish_2200_atomic(target_date, proposed_rows=None):
    from datetime import date as _date
    target = _date.fromisoformat(str(target_date)).isoformat()
    if os.getenv('WA_2200_ALLOW_DB_WRITE', '').strip() != '1':
        raise RuntimeError('22:00 DB write guard disabled')
    if proposed_rows is None:
        _, _, proposed_rows, _, _ = calculate_schedule_for_date(target)
    with get_conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute('INSERT INTO schedule_day_flags (flag_date) VALUES (%s) ON CONFLICT (flag_date) DO NOTHING', (target,))
            cur.execute('SELECT is_published FROM schedule_day_flags WHERE flag_date=%s FOR UPDATE', (target,))
            if cur.fetchone()['is_published']:
                return {'date': target, 'status': 'already_published', 'inserted': 0}
            cur.execute("""SELECT id, volunteer_id, name, role, start_time, end_time, status
                FROM volunteer_schedule_signups WHERE signup_date=%s AND role='值班'
                AND coalesce(status,'pending') <> 'cancelled' ORDER BY id FOR UPDATE""", (target,))
            signups = cur.fetchall()
            cur.execute('SELECT signup_id, volunteer_id, name, role, start_time, end_time, status FROM volunteer_schedule_assignments WHERE assignment_date=%s FOR UPDATE', (target,))
            existing = cur.fetchall()
            additions = plan_2200_safe_duty_merge(signups, existing, proposed_rows)
            for row in additions:
                cur.execute("""INSERT INTO volunteer_schedule_assignments
                    (signup_id, volunteer_id, name, assignment_date, role, shift_label,
                     assigned_place, start_time, end_time, status, remarks, created_at)
                    VALUES (%s,%s,%s,%s,'值班',%s,%s,%s,%s,'assigned',%s,now())""",
                    (row['signup_id'], row['volunteer_id'], row['name'], target,
                     row.get('shift_label'), row['assigned_place'], row['start_time'],
                     row['end_time'], row.get('remarks') or row.get('备注')))
            cur.execute("SELECT signup_id, volunteer_id, name, role, start_time, end_time, status FROM volunteer_schedule_assignments WHERE assignment_date=%s AND coalesce(status,'assigned') <> 'cancelled'", (target,))
            after = cur.fetchall()
            plan_2200_safe_duty_merge(signups, after, [])
            if not after:
                raise RuntimeError('22:00 no assignments: refusing to publish')
            cur.execute("""UPDATE volunteer_schedule_signups SET status='assigned'
                WHERE signup_date=%s AND role='值班' AND coalesce(status,'pending') <> 'cancelled'
                AND id = ANY(%s)""", (target, [r['id'] for r in signups]))
            cur.execute("""UPDATE schedule_day_flags SET is_published=true,
                published_at=now(), published_by='AUTO_2200', need_republish=false
                WHERE flag_date=%s AND coalesce(is_published,false)=false""", (target,))
            if cur.rowcount != 1:
                raise RuntimeError('22:00 publish state race; rolled back')
        conn.commit()
    return {'date': target, 'status': 'published', 'inserted': len(additions)}


def _capture_2200_baseline_in_transaction(cur, target):
    """首次快照与自动发布同事务提交；失败则自动发布整体回滚。"""
    import json
    from schedule.services.whatsapp_morning_summary import _assignments, _key
    cur.execute('SELECT pg_advisory_xact_lock(hashtext(%s), hashtext(%s))',
                ('gyt_morning_baseline', target))
    rows = _assignments(cur, target)
    cur.execute('''INSERT INTO whatsapp_morning_snapshots(target_date, baseline)
        VALUES (%s, %s::jsonb) ON CONFLICT(target_date) DO NOTHING''',
        (target, json.dumps([list(_key(r)) for r in rows], ensure_ascii=False)))

# 22:00 complete automatic scheduling, atomic with publishing.
# The calculation is shared with the admin "重新自动排班" button.
def publish_full_schedule_2200_atomic(target_date):
    from datetime import date as _date
    target = _date.fromisoformat(str(target_date)).isoformat()
    if os.getenv("WA_2200_ALLOW_DB_WRITE", "").strip() != "1":
        raise RuntimeError("22:00 写入保护未开启：仅允许在独立测试数据库验证后启用")
    # Compute before starting the transaction. Failure cannot modify DB.
    _, _, proposed, _, _ = calculate_schedule_for_date(target)
    rows = []
    for row in proposed:
        name = row.get('name') or row.get('姓名')
        role = row.get('role') or row.get('岗位')
        place = row.get('assigned_place')
        if not name or not role or not place:
            raise RuntimeError('22:00 排班有缺少姓名、岗位或地点的记录；停止发布')
        if role != '整理佛台' and (not row.get('start_time') or not row.get('end_time')):
            raise RuntimeError(f'22:00 排班 {name} ({role}) 缺少时间；停止发布')
        rows.append(row)
    if not rows:
        raise RuntimeError('22:00 无有效排班记录；停止发布')

    with get_conn() as check_conn:
        with check_conn.cursor() as check_cur:
            check_cur.execute('SELECT count(*) FROM volunteer_schedule_assignments WHERE assignment_date=%s', (target,))
            count_row = check_cur.fetchone()
            existing_count = next(iter(count_row.values())) if isinstance(count_row, dict) else count_row[0]
    if int(existing_count):
        return _publish_existing_2200_atomic(target, rows)

    with get_conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute('INSERT INTO schedule_day_flags (flag_date) VALUES (%s) ON CONFLICT (flag_date) DO NOTHING', (target,))
            cur.execute('SELECT is_published FROM schedule_day_flags WHERE flag_date=%s FOR UPDATE', (target,))
            state = cur.fetchone()
            if state and state['is_published']:
                return {'status': 'already_published', 'date': target, 'inserted': 0}
            # Fail closed if somebody has already made manual/partial assignments.
            # Do not silently erase administrator choices.
            cur.execute('SELECT count(*) AS n FROM volunteer_schedule_assignments WHERE assignment_date=%s', (target,))
            if int(cur.fetchone()['n']):
                raise RuntimeError('22:00 检测到已有排班；为保护人工安排，停止自动覆盖，请负责人检查')

            cur.execute('''SELECT id, volunteer_id, role, start_time, end_time FROM volunteer_schedule_signups
                WHERE signup_date=%s AND coalesce(status,'pending') <> 'cancelled' FOR UPDATE''', (target,))
            signups = cur.fetchall()
            by_signup = {}
            _validate_full_duty_before_publish(signups, rows)
            for row in rows:
                sid = row.get('signup_id') or row.get('id')
                if sid is not None:
                    by_signup.setdefault(str(int(sid)), []).append(row)
            for signup in signups:
                if signup['role'] not in ('值班', '卫生'):
                    continue
                related = by_signup.get(str(signup['id']), [])
                if not related:
                    raise RuntimeError(f"22:00 报名 {signup['id']} ({signup['role']}) 未安排，停止发布")
                if signup['role'] == '值班':
                    required_a, required_b = _wa6_minutes(signup['start_time']), _wa6_minutes(signup['end_time'])
                    intervals = sorted((_wa6_minutes(r['start_time']), _wa6_minutes(r['end_time'])) for r in related)
                    cursor = required_a
                    for a, z in intervals:
                        if a > cursor:
                            raise RuntimeError(f"22:00 值班报名 {signup['id']} 时间未完整覆盖")
                        cursor = max(cursor, z)
                    if cursor < required_b:
                        raise RuntimeError(f"22:00 值班报名 {signup['id']} 时间未完整覆盖")

            for row in rows:
                sid = row.get('signup_id') or row.get('id')
                cur.execute('''INSERT INTO volunteer_schedule_assignments
                    (signup_id,volunteer_id,name,assignment_date,role,shift_label,
                     assigned_place,start_time,end_time,status,remarks,created_at)
                    VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,'assigned',%s,now())''',
                    (sid,row.get('volunteer_id'),row.get('name') or row.get('姓名'),target,
                     row.get('role') or row.get('岗位'),row.get('shift_label'),
                     row['assigned_place'],row.get('start_time'),row.get('end_time'),
                     row.get('remarks') or row.get('备注')))
            cur.execute('''UPDATE volunteer_schedule_signups SET status='assigned'
                WHERE signup_date=%s AND coalesce(status,'pending') <> 'cancelled'
                AND id=ANY(%s)''', (target, [int(s['id']) for s in signups if str(int(s['id'])) in by_signup]))
            cur.execute('''UPDATE schedule_day_flags SET is_published=true,
                published_at=now(),published_by='AUTO_2200',need_republish=false
                WHERE flag_date=%s AND coalesce(is_published,false)=false''', (target,))
            if cur.rowcount != 1:
                raise RuntimeError('22:00 发布状态冲突，事务回滚')
            _capture_2200_baseline_in_transaction(cur, target)
        conn.commit()
    return {'status':'published','date':target,'inserted':len(rows)}


def _plan_meal_duty_gaps(target, signups, existing, additions):
    """Rescore only missing duty against the actual frozen meal-day roster."""
    from schedule.builders.duty_v2 import meal_activity_window_for_date, plan_for_date

    if not additions or meal_activity_window_for_date(target) is None:
        return additions
    duty = [row for row in existing if row['role'] == '值班' and row.get('status') != 'cancelled']
    cleaning = _v2_cleaning_rows(row for row in existing
                                 if row['role'] == '卫生' and row.get('status') != 'cancelled')
    history = load_place_history_cache(target_date=target)
    missing_ids = {int(row['signup_id']) for row in additions}
    replanned = []
    for signup in sorted(signups, key=lambda row: int(row['id'])):
        sid = int(signup['id'])
        if sid not in missing_ids:
            continue
        own = [row for row in duty if row.get('signup_id') == sid]
        preserved = [(_wa6_minutes(row['start_time']), _wa6_minutes(row['end_time']), row['assigned_place'])
                     for row in own]
        options = plan_for_date([dict(signup, signup_id=sid)], target_date=target, history=history,
                                cleaning=cleaning, existing=[row for row in duty if row not in own],
                                patch_mode=True, preserved=preserved)
        proposed = [dict(row, assigned_place=key[1:], shift_label=key[0]) for key, row in options]
        pending = plan_2200_safe_duty_merge([signup], own, proposed)
        replanned.extend(pending)
        duty.extend(pending)
    return replanned


# Existing, unpublished assignments: append missing signup coverage only.
# All existing assignments (including manual placements) are immutable.
def _cleaning_times(target, start, end):
    """Only fill missing cleaning endpoints; never reinterpret invalid duty times."""
    from datetime import date
    info = get_special_day_info(date.fromisoformat(str(target)[:10])) or {}
    defaults = ('6:00am', '8:00am') if info.get('template_type') in ('lunar_1_15', 'buddhist_festival') else ('8:00am', '10:00am')
    def missing(value):
        return value is None or str(value).strip().lower() in ('', 'nan', 'nat', '<na>')
    a = defaults[0] if missing(start) else start
    b = defaults[1] if missing(end) else end
    if _wa6_minutes(a) >= _wa6_minutes(b):
        raise ValueError('卫生开始时间必须早于结束时间')
    return a, b


def _repair_cleaning_times_locked(target, signups, existing, cur):
    """Repair only missing endpoints in active cleaning records, within caller transaction."""
    for row in signups:
        if row.get('role') != '卫生' or row.get('status') == 'cancelled':
            continue
        a, b = _cleaning_times(target, row.get('start_time'), row.get('end_time'))
        if (a, b) != (row.get('start_time'), row.get('end_time')):
            cur.execute('UPDATE volunteer_schedule_signups SET start_time=%s,end_time=%s WHERE id=%s', (a,b,row['id']))
            row.update(start_time=a,end_time=b)
    for row in existing:
        if row.get('role') != '卫生' or row.get('status') == 'cancelled':
            continue
        a, b = _cleaning_times(target, row.get('start_time'), row.get('end_time'))
        if (a,b) != (row.get('start_time'),row.get('end_time')):
            if row.get('locked_by_admin') or row.get('assignment_source') == 'admin':
                raise ValueError(f"卫生人工排班 {row['id']} 缺少时间，请负责人核对")
            cur.execute('UPDATE volunteer_schedule_assignments SET start_time=%s,end_time=%s WHERE id=%s', (a,b,row['id']))
            row.update(start_time=a,end_time=b)


def _plan_missing_cleaning(target, signups, existing, cursor):
    """Append only missing cleaning rows, preserving every existing assignment."""
    _repair_cleaning_times_locked(target, signups, existing, cursor)
    active = [r for r in existing if r.get('role') == '卫生' and r.get('status') != 'cancelled']
    occupied = {str(r.get('assigned_place') or '').replace('卫生', '') for r in active}
    occupied.intersection_update(_CLEAN_PLACES)
    missing = []
    for x in signups:
        if x.get('role') != '卫生' or x.get('status') == 'cancelled':
            continue
        own = [r for r in active if r.get('signup_id') == x['id']]
        if own:
            if _wa6_gaps(_wa6_minutes(x['start_time']), _wa6_minutes(x['end_time']),
                         [(_wa6_minutes(r['start_time']), _wa6_minutes(r['end_time'])) for r in own]):
                raise ValueError(f"卫生报名 {x['id']} 时间未完整覆盖，请负责人核对")
            continue
        missing.append(x)
    if not missing:
        return []
    chosen = _choose_fair_cleaning(missing, target, cursor=cursor,
                                  reserved={place: True for place in occupied})
    if len(chosen) != len(missing):
        raise ValueError("卫生补排没有足够的可用岗位，请负责人核对：" + ','.join(str(x['id']) for x in missing))
    return [dict(signup_id=x['id'], volunteer_id=x['volunteer_id'], name=x['name'],
                 role='卫生', shift_label='卫生', assigned_place=place+'卫生',
                 start_time=x['start_time'], end_time=x['end_time'], remarks='自动补排卫生')
            for x, place in chosen]


def repair_missing_cleaning_for_publish(target):
    with get_conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute("SELECT pg_advisory_xact_lock(hashtext(%s))", ('cleaning:'+str(target),))
            cur.execute("""SELECT id, volunteer_id, name, role, start_time, end_time, status
                FROM volunteer_schedule_signups WHERE signup_date=%s AND role='卫生'
                AND COALESCE(status,'pending') <> 'cancelled' ORDER BY created_at,id FOR UPDATE""", (target,))
            signups = cur.fetchall()
            cur.execute("""SELECT id, signup_id, role, assigned_place, start_time, end_time, status, assignment_source, locked_by_admin
                FROM volunteer_schedule_assignments WHERE assignment_date=%s AND role='卫生' FOR UPDATE""", (target,))
            additions = _plan_missing_cleaning(target, signups, cur.fetchall(), cur)
            for r in additions:
                cur.execute("""INSERT INTO volunteer_schedule_assignments
                    (signup_id,volunteer_id,name,assignment_date,role,shift_label,assigned_place,start_time,end_time,status,remarks,assignment_source,locked_by_admin)
                    VALUES (%s,%s,%s,%s,'卫生','卫生',%s,%s,%s,'assigned','自动补排卫生','system',false)""",
                    (r['signup_id'],r['volunteer_id'],r['name'],target,r['assigned_place'],r['start_time'],r['end_time']))
                cur.execute("UPDATE volunteer_schedule_signups SET status='assigned', assigned_place=%s WHERE id=%s", (r['assigned_place'],r['signup_id']))
        conn.commit()
    return len(additions)


def _publish_existing_2200_atomic(target, proposed_rows):
    with get_conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute('INSERT INTO schedule_day_flags (flag_date) VALUES (%s) ON CONFLICT (flag_date) DO NOTHING', (target,))
            cur.execute('SELECT is_published FROM schedule_day_flags WHERE flag_date=%s FOR UPDATE', (target,))
            if cur.fetchone()['is_published']:
                return {'status': 'already_published', 'date': target, 'inserted': 0}
            cur.execute("SELECT pg_advisory_xact_lock(hashtext(%s))", ("cleaning:" + str(target),))
            cur.execute("""SELECT id, volunteer_id, name, role, start_time, end_time, status
                FROM volunteer_schedule_signups WHERE signup_date=%s
                AND coalesce(status,'pending') <> 'cancelled' FOR UPDATE""", (target,))
            signups = cur.fetchall()
            cur.execute("""SELECT id, signup_id, volunteer_id, name, role, assigned_place, start_time, end_time, status,
                       assignment_source, locked_by_admin
                FROM volunteer_schedule_assignments WHERE assignment_date=%s FOR UPDATE""", (target,))
            existing = cur.fetchall()
            if not existing:
                raise RuntimeError('22:00 排班状态变化，请重试；不自动覆盖')
            additions = plan_2200_safe_duty_merge(signups, existing, proposed_rows)
            if additions:
                additions = _plan_meal_duty_gaps(target, signups, existing, additions)
            manual_exceptions = _validate_full_duty_before_publish(
                signups, existing + additions, existing=existing)
            additions.extend(_plan_missing_cleaning(target, signups, existing, cur))
            for row in additions:
                sid = row.get('signup_id') or row.get('id')
                cur.execute("""INSERT INTO volunteer_schedule_assignments
                    (signup_id, volunteer_id, name, assignment_date, role, shift_label,
                     assigned_place, start_time, end_time, status, remarks, created_at)
                    VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,'assigned',%s,now())""",
                    (sid, row.get('volunteer_id'), row.get('name') or row.get('姓名'),
                     target, row.get('role') or row.get('岗位'), row.get('shift_label'),
                     row['assigned_place'], row.get('start_time'), row.get('end_time'),
                     row.get('remarks') or row.get('备注')))
            cur.execute("""SELECT signup_id, volunteer_id, name, role, start_time, end_time, status
                FROM volunteer_schedule_assignments WHERE assignment_date=%s
                AND coalesce(status,'assigned') <> 'cancelled'""", (target,))
            after = cur.fetchall()
            plan_2200_safe_duty_merge(signups, after, [])  # No missing duty intervals.
            if not after:
                raise RuntimeError('22:00 无有效排班，拒绝发布')
            cur.execute("""UPDATE volunteer_schedule_signups SET status='assigned'
                WHERE signup_date=%s AND coalesce(status,'pending') <> 'cancelled'
                AND id=ANY(%s)""", (target, [int(r['id']) for r in signups
                    if r['role'] in ('值班', '卫生')]))
            cur.execute("""UPDATE schedule_day_flags SET is_published=true,
                published_at=now(), published_by='AUTO_2200', need_republish=false
                WHERE flag_date=%s AND coalesce(is_published,false)=false""", (target,))
            if cur.rowcount != 1:
                raise RuntimeError('22:00 发布状态冲突，事务回滚')
            _capture_2200_baseline_in_transaction(cur, target)
        conn.commit()
    for sid in manual_exceptions:
        logging.getLogger(__name__).warning(
            "22:00 %s 全日值班报名 %s：保留负责人手工安排，作为 4＋4 例外已发布", target, sid)
    return {'status': 'published_preserving_existing', 'date': target,
            'inserted': len(additions)}
