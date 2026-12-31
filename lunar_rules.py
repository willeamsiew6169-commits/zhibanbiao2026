# lunar_rules.py

from datetime import timedelta

try:
    from lunardate import LunarDate
except ImportError:
    LunarDate = None


LUNAR_MONTH_NAMES = {
    1: "正月", 2: "二月", 3: "三月", 4: "四月", 5: "五月", 6: "六月",
    7: "七月", 8: "八月", 9: "九月", 10: "十月", 11: "十一月", 12: "十二月"
}

LUNAR_DAY_NAMES = {
    1: "初一", 2: "初二", 3: "初三", 4: "初四", 5: "初五",
    6: "初六", 7: "初七", 8: "初八", 9: "初九", 10: "初十",
    11: "十一", 12: "十二", 13: "十三", 14: "十四", 15: "十五",
    16: "十六", 17: "十七", 18: "十八", 19: "十九", 20: "二十",
    21: "廿一", 22: "廿二", 23: "廿三", 24: "廿四", 25: "廿五",
    26: "廿六", 27: "廿七", 28: "廿八", 29: "廿九", 30: "三十"
}

SPECIAL_DAYS = {
    ("any", 1): {
        "name": "农历初一",
        "template_type": "lunar_1_15",
        "start_time": "06:00",
        "setup_shifu": True,
        "remove_next_day": False,
    },
    ("any", 15): {
        "name": "农历十五",
        "template_type": "lunar_1_15",
        "start_time": "06:00",
        "setup_shifu": True,
        "remove_next_day": False,
    },
    (2, 8): {
        "name": "释迦摩尼佛出家日",
        "template_type": "buddhist_festival",
        "start_time": "06:00",
        "setup_shifu": True,
        "remove_next_day": True,
    },
    (2, 15): {
        "name": "释迦摩尼佛涅槃日",
        "template_type": "buddhist_festival",
        "start_time": "06:00",
        "setup_shifu": True,
        "remove_next_day": True,
    },
    (2, 19): {
        "name": "观世音菩萨诞辰日",
        "template_type": "buddhist_festival",
        "start_time": "06:00",
        "setup_shifu": True,
        "remove_next_day": True,
    },
    (4, 8): {
        "name": "释迦摩尼佛诞辰日",
        "template_type": "buddhist_festival",
        "start_time": "06:00",
        "setup_shifu": True,
        "remove_next_day": True,
    },
    (6, 19): {
        "name": "观世音菩萨成道日",
        "template_type": "buddhist_festival",
        "start_time": "06:00",
        "setup_shifu": True,
        "remove_next_day": True,
    },
    (7, 13): {
        "name": "大势至菩萨圣诞",
        "template_type": "buddhist_festival",
        "start_time": "06:00",
        "setup_shifu": True,
        "remove_next_day": True,
    },
    (7, 30): {
        "name": "地藏王菩萨圣诞",
        "template_type": "buddhist_festival",
        "start_time": "06:00",
        "setup_shifu": True,
        "remove_next_day": True,
    },
    (8, 22): {
        "name": "燃灯古佛诞辰日",
        "template_type": "buddhist_festival",
        "start_time": "06:00",
        "setup_shifu": True,
        "remove_next_day": True,
    },
    (9, 19): {
        "name": "观世音菩萨出家日",
        "template_type": "buddhist_festival",
        "start_time": "06:00",
        "setup_shifu": True,
        "remove_next_day": True,
    },
    (10, 6): {
        "name": "恩师卢军宏涅槃日",
        "template_type": "buddhist_festival",
        "start_time": "06:00",
        "setup_shifu": True,
        "remove_next_day": True,
    },
    # 十一月十五设供台，连续供奉至阿弥陀佛圣诞日。
    (11, 15): {
        "name": "农历十五",
        "template_type": "lunar_1_15",
        "start_time": "06:00",
        "setup_shifu": True,
        "remove_next_day": False,
    },
    (11, 17): {
        "name": "阿弥陀佛圣诞日",
        "template_type": "buddhist_festival",
        "start_time": "06:00",
        "setup_shifu": False,
        "remove_next_day": True,
    },
    (12, 8): {
        "name": "释迦牟尼佛成道日",
        "template_type": "buddhist_festival",
        "start_time": "06:00",
        "setup_shifu": True,
        "remove_next_day": True,
    },
}


def solar_to_lunar(date_obj):
    if LunarDate is None:
        raise ImportError("请先安装 lunardate：python -m pip install lunardate")
    return LunarDate.fromSolarDate(date_obj.year, date_obj.month, date_obj.day)


def get_lunar_text(lunar_month, lunar_day):
    month_text = LUNAR_MONTH_NAMES.get(lunar_month, f"{lunar_month}月")
    day_text = LUNAR_DAY_NAMES.get(lunar_day, str(lunar_day))
    return f"农历{month_text}{day_text}"


def is_meal_festival_day(day):
    """仅初一十五、观音三大日、农历十月初六；闰月同样按农历月日判断。"""
    lunar = solar_to_lunar(day)
    return lunar.day in (1, 15) or (lunar.month, lunar.day) in {
        (2, 19), (6, 19), (9, 19), (10, 6)
    }


def get_special_day_info(date_obj):
    lunar = solar_to_lunar(date_obj)

    result = {
        "solar_date": date_obj.strftime("%Y-%m-%d"),
        "lunar_month": lunar.month,
        "lunar_day": lunar.day,
        "lunar_text": get_lunar_text(lunar.month, lunar.day),
        "is_special": False,
        "special_names": [],
        "template_type": "normal",
        "start_time": None,
        "setup_shifu": False,
        "remove_next_day": False,
    }

    result["template_text"] = {
        "normal": "平时值班模板",
        "lunar_1_15": "初一十五值班模板",
        "buddhist_festival": "佛诞大日子模板",
    }.get(
        result["template_type"],
        result["template_type"]
    )

    key_exact = (lunar.month, lunar.day)
    key_any = ("any", lunar.day)

    info = None
    if key_exact in SPECIAL_DAYS:
        info = SPECIAL_DAYS[key_exact]
    elif key_any in SPECIAL_DAYS:
        info = SPECIAL_DAYS[key_any]

    if (date_obj.month, date_obj.day) == (1, 1):
        lunar_name = info["name"] if info else None
        info = {
            "name": "元旦",
            "template_type": "buddhist_festival",
            "start_time": "06:00",
            "setup_shifu": True,
            "remove_next_day": True,
        }
    else:
        lunar_name = None

    # 东方台秘书处2026年12月通知：仅本月初一、十五翌日请下供台。
    if date_obj.strftime("%Y-%m-%d") in {"2027-01-08", "2027-01-22"} and info:
        info = dict(info, remove_next_day=True)

    if info:
        result["is_special"] = True
        result["special_names"] = [info["name"]] + ([lunar_name] if lunar_name else [])
        result["template_type"] = info["template_type"]
        result["start_time"] = info["start_time"]
        result["setup_shifu"] = info["setup_shifu"]
        result["remove_next_day"] = info["remove_next_day"]

    return result


def get_next_day_remove_info(date_obj):
    yesterday = date_obj - timedelta(days=1)
    info = get_special_day_info(yesterday)

    return {
        "need_remove_today_after_12": info["remove_next_day"],
        "remove_confirmed": False,
    }

# 经文须知独立于排班规则；依据2026年东方台月度通知及负责人确认。
# 清明、冬至日期：离线计算太阳视黄经15°、270°，马来西亚UTC+8。
# 超出表格年份不猜测节气日期；部署无需新增天文依赖。
_SCRIPTURE_TERMS = {2025: (4, 21), 2026: (5, 22), 2027: (5, 22), 2028: (4, 21), 2029: (4, 21), 2030: (5, 22), 2031: (5, 22), 2032: (4, 21), 2033: (4, 21), 2034: (5, 22), 2035: (5, 22), 2036: (4, 21), 2037: (4, 21), 2038: (5, 22), 2039: (5, 22), 2040: (4, 21), 2041: (4, 21), 2042: (4, 22), 2043: (5, 22), 2044: (4, 21), 2045: (4, 21), 2046: (4, 22), 2047: (5, 22), 2048: (4, 21), 2049: (4, 21), 2050: (4, 22)}
_SCRIPTURE_XFZ = {
    "A": "自己的几种小房子（自己要经者、流产孩子、梦见的亡人、自己名字房子要经者）加起来不超过49张；特殊情况可以最多69张；给其他人的小房子可以单独计算。",
    "B": "给亡人以及自己要经者的小房子分别不超过78张；给其他人的小房子单独计算。",
    "C": "给每个亡人的小房子和给自己的小房子，可以分别不超过49张。（注：自己的小房子包括：自己要经者、流产孩子、房子的要经者等，加起来总共不超过49张）",
    "D": "自己的几种小房子（自己要经者、流产孩子、梦见的亡人、自己名字房子要经者）加起来不超过49张；给其他人的小房子单独计算。",
    "E": "各种抬头各不超过21张。",
}
_SCRIPTURE_LUNAR = {
    (1,15): ("元宵节",27,"A"),
    (2,8): ("释迦牟尼佛出家日",49,"A"),
    (2,15): ("释迦牟尼佛涅槃日",49,"A"),
    (2,19): ("观世音菩萨诞辰日",49,"A"),
    (4,8): ("释迦牟尼佛诞辰日",49,"A"),
    (5,5): ("端午节",49,"D"),
    (6,19): ("观世音菩萨成道日",49,"A"),
    (7,13): ("大势至菩萨诞辰日",49,"A"),
    (7,15): ("中元节",21,"C"),
    (8,15): ("中秋节",49,"D"),
    (8,22): ("燃灯古佛诞辰日",49,"A"),
    (9,9): ("重阳节",63,"E"),
    (9,19): ("观世音菩萨出家日",49,"A"),
    (11,17): ("阿弥陀佛诞辰日",49,"A"),
    (12,8): ("释迦牟尼佛成道日",49,"A"),
}


def get_scripture_limits(target_date):
    """返回当天独立规则列表；重叠不合并、不叠加。普通日子返回空列表。"""
    lunar = solar_to_lunar(target_date)
    key = (lunar.month, lunar.day)
    leap = bool(getattr(lunar, "isLeapMonth", False))
    notices = []
    def add(name, lifo, xfz=None, source="东方台秘书处2026年月度通知"):
        if source == "东方台秘书处2026年月度通知" and (
            (name in {"元旦", "元旦期间"} and "2026-12-29" <= target_date.strftime("%Y-%m-%d") <= "2027-01-03")
            or (name == "释迦牟尼佛成道日" and target_date.strftime("%Y-%m-%d") == "2027-01-15")
        ):
            source = "东方台秘书处（2026年12月）"
        notices.append({"name": name, "lifo": lifo, "xfz": xfz, "source": source})
    def rule(name, count, code):
        lifo = {"元宵节": "27遍", "元旦": "27遍", "元旦期间": "21遍", "春节期间": "21遍", "除夕前一天": "21遍", "重阳节": "最多不超过63遍", "端午节": "当天最多可以念诵49遍", "中元节": "可以不超过21遍"}.get(name, f"当天可以不超过{count}遍")
        xfz = _SCRIPTURE_XFZ[code]
        if name == "重阳节":
            xfz = "不同的抬头烧送21张以内，比如给流产的孩子21张、某亡人21张、房子的要经者21张、自己的要经者21张等。"
        elif name == "端午节":
            xfz = "当天可以不超过49张［自己的小房子（自己要经者、流产孩子、梦见的亡人、自己名字房子要经者）加起来不超过49张；他人另算］。"
        add(name, lifo, xfz)
    md = (target_date.month, target_date.day)
    if md in {(12,29),(12,30),(12,31),(1,1),(1,2),(1,3)}:
        rule("元旦" if md == (1,1) else "元旦期间", 27 if md == (1,1) else 21, "E")
    terms = _SCRIPTURE_TERMS.get(target_date.year)
    if terms and md == (4,terms[0]):
        add("清明节", "最多49遍。祈求消除今世业障（以上遍数包括每日功课的和自存礼佛大忏悔文）。", "给每个亡人的小房子和给自己的小房子，可以分别不超过49张。（注：自己的小房子包括自己的要经者、自己流产的孩子、自己房子要经者等加起来不超过49张）")
    if terms and md == (12,terms[1]):
        rule("冬至",49,"C")
    if not leap:
        if key == (1,1):
            add("春节·年初一", "除夕与正月初一两天加起来87遍（可以从除夕就开始念诵，两天念完87遍）", "各种抬头的小房子总计69张以内。")
        elif key in {(1,2),(1,3)}:
            rule("春节期间",21,"E")
        elif lunar.month == 12 and lunar.day >= 27:
            for offset in (1,2):
                future = solar_to_lunar(target_date + timedelta(days=offset))
                if (future.month,future.day) == (1,1) and not getattr(future,"isLeapMonth",False):
                    if offset == 1:
                        add("除夕", "除夕与正月初一两天加起来87遍（可以从除夕就开始念诵，两天念完87遍）", _SCRIPTURE_XFZ["E"])
                    else:
                        rule("除夕前一天",21,"E")
                    break
        if key in _SCRIPTURE_LUNAR:
            rule(*_SCRIPTURE_LUNAR[key])
        if lunar.month == 7 and lunar.day in (29,30):
            tomorrow = solar_to_lunar(target_date + timedelta(days=1))
            if tomorrow.month == 8 and tomorrow.day == 1:
                rule("地藏王菩萨诞辰日",79,"B")
        if not notices and lunar.day in (1,15) and key != (7,1):
            add("农历初一" if lunar.day == 1 else "农历十五", "21遍", source="负责人确认")
    return notices
