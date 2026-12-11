from datetime import datetime
from time import perf_counter
import logging
import os
from contextlib import contextmanager

from schedule.builders.time_utils import malaysia_today
from db import get_conn
from lunar_rules import get_special_day_info, get_next_day_remove_info
from schedule.services.assignment_service import (
    load_display_records,
    load_schedule_admin_dashboard_data,
)
from schedule.services.shortage_service import build_shortage_summary_for_admin
from schedule.services.supply_service import (
    load_supply_signups_for_date,
    load_upcoming_supply_signup_alerts,
)
from schedule.services.settings_service import get_schedule_settings

_logger = logging.getLogger(__name__)


def _timed(label, fn, *args, **kwargs):
    """Render: SCHEDULE_DASHBOARD_TIMING=1 时记录耗时。"""
    if os.environ.get("SCHEDULE_DASHBOARD_TIMING", "0") != "1":
        return fn(*args, **kwargs)
    started = perf_counter()
    try:
        return fn(*args, **kwargs)
    finally:
        _logger.warning("[schedule-dashboard] %s: %.3fs", label, perf_counter() - started)


@contextmanager
def _timed_connection():
    started = perf_counter()
    with get_conn() as conn:
        if os.environ.get("SCHEDULE_DASHBOARD_TIMING", "0") == "1":
            _logger.warning("[schedule-dashboard] get_shared_connection: %.3fs", perf_counter() - started)
        yield conn


def load_admin_dashboard_data(mode, override_date):
    selected_date = datetime.strptime(override_date, "%Y-%m-%d").date()
    special_day_info = _timed("get_special_day_info", get_special_day_info, selected_date)
    settings = _timed("get_schedule_settings", get_schedule_settings)

    def setting_is_on(key, default="false"):
        value = settings.get(key, default)
        return str(value).strip().lower() in {"1", "true", "yes", "on"}

    multi_day_signup_open = setting_is_on("multi_day_signup_open")
    meal_signup_open = setting_is_on("meal_signup_open")
    food_offering_open = setting_is_on("food_offering_open")

    template_text = {
        "normal": "平时值班模板",
        "lunar_1_15": "初一十五值班模板",
        "buddhist_festival": "佛诞大日子模板",
    }
    special_day_info["template_text"] = template_text.get(
        special_day_info["template_type"], special_day_info["template_type"]
    )
    remove_info = _timed("get_next_day_remove_info", get_next_day_remove_info, selected_date)

    try:
        supply_alert_days = int(settings.get("supply_alert_days", 7))
    except (ValueError, TypeError):
        supply_alert_days = 7

    # 同一个 Dashboard 请求共用一次数据库连接，避免重复借用及健康检查。
    # 所有读取仍直接查询数据库，不缓存报名、发布或排班数据。
    with _timed_connection() as conn:
        shortage_summary = _timed(
            "build_shortage_summary_for_admin",
            build_shortage_summary_for_admin,
            override_date,
            conn=conn,
        )
        supply_signups = _timed(
            "load_supply_signups_for_date",
            load_supply_signups_for_date,
            override_date,
            conn=conn,
        )
        supply_alerts = _timed(
            "load_upcoming_supply_signup_alerts",
            load_upcoming_supply_signup_alerts,
            days_ahead=supply_alert_days,
            conn=conn,
            start_date=selected_date,
        )
        pending_counts, day_summary, day_flags = _timed(
            "load_schedule_admin_dashboard_data",
            load_schedule_admin_dashboard_data,
            override_date,
            conn=conn,
        )

    published = bool(day_flags.get("is_published", False))
    republish_info = {
        "need_republish": bool(day_flags.get("need_republish", False)),
        "last_schedule_change": day_flags.get("last_schedule_change"),
    }

    today = malaysia_today()
    is_today_or_past = selected_date < today
    if today.month == 12:
        next_year, next_month = today.year + 1, 1
    else:
        next_year, next_month = today.year, today.month + 1

    display_records = _timed(
        "load_display_records",
        load_display_records,
        mode=mode,
        target_date=override_date if mode == "day" else None,
        year=next_year if mode == "prebook" else None,
        month=next_month if mode == "prebook" else None,
    )

    return {
        "special_day_info": special_day_info,
        "remove_info": remove_info,
        "shortage_summary": shortage_summary,
        "supply_signups": supply_signups,
        "supply_alerts": supply_alerts,
        "is_published": published,
        "republish_info": republish_info,
        "pending_counts": pending_counts,
        "day_summary": day_summary,
        "day_flags": day_flags,
        "is_today_or_past": is_today_or_past,
        "default_year": next_year,
        "default_month": next_month,
        "records": display_records,
        "multi_day_signup_open": multi_day_signup_open,
        "meal_signup_open": meal_signup_open,
        "food_offering_open": food_offering_open,
    }
