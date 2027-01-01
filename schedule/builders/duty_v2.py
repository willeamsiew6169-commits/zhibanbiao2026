"""V2 值班地点规划：纯计算，无数据库写入。已发布的 rows 仅作为不可变覆盖参考。"""
from datetime import date

from lunar_rules import is_meal_festival_day
from schedule.builders.time_utils import parse_min, min_to_ampm

PLACES = ("观音堂", "活动中心")
BOUNDARIES = (600, 840)  # 绿/橙/黄班边界
FULL_DUTY = (600, 840, 1080)

MEAL_CENTER_IDS = frozenset({"STW-158", "CHE-228", "CHE-116", "CHE-184", "CHE-50"})
MEAL_HALL_TARGETS = {8: (3, 3), 13: (4, 4), 14: (4, 4)}
MEAL_ACTIVITY_WINDOW = (600, 840)
LUNCH_WINDOW = (660, 780)

def is_meal_center_day(target_date):
    """只在初一、十五、观音三大日及恩师涅槃日生效。"""
    if not target_date:
        return False
    return is_meal_festival_day(date.fromisoformat(str(target_date)[:10]))


def meal_activity_window_for_date(target_date):
    if target_date and is_meal_festival_day(date.fromisoformat(str(target_date)[:10])):
        return MEAL_ACTIVITY_WINDOW
    return None


def plan_for_date(people, *, target_date, **kwargs):
    return plan(people, target_date=target_date,
                meal_activity_window=meal_activity_window_for_date(target_date),
                prefer_single_hall=True, **kwargs)

def is_fixed_center(person, meal_center_day=False):
    return (_id(person) == "STW-152"
            or (meal_center_day and _id(person) in MEAL_CENTER_IDS
                and _start(person) is not None and _start(person) < 780
                and not is_full_duty(person)))


def shift_of(t):
    return "绿" if t < 600 else "橙" if t < 840 else "黄"


def _start(p):
    return parse_min(p.get("start_time") or p.get("开始时间"))


def _end(p):
    return parse_min(p.get("end_time") or p.get("结束时间"))


def is_full_duty(person):
    return (_start(person), _end(person)) == (FULL_DUTY[0], FULL_DUTY[2])


def _full_duty_options():
    start, change, end = FULL_DUTY
    hall, center = PLACES
    return [[(start, change, hall), (change, end, center)],
            [(start, change, center), (change, end, hall)]]


def _id(p):
    return str(p.get("volunteer_id") or p.get("编号") or "").strip().upper()


def _history_score(p, place, history):
    counts = history.get(_id(p), {}).get("counts", {})
    return counts.get(place, 0)


def _options(person, meal_center_day=False, patch_mode=False, flexible=False):
    s, e = _start(person), _end(person)
    if s is None or e is None or e <= s:
        return []
    fixed = "活动中心" if is_fixed_center(person, meal_center_day) else None
    if is_full_duty(person) and not fixed:
        return _full_duty_options()
    places = (fixed,) if fixed else PLACES
    opts = [[(s, e, place)] for place in places]
    # 非必要不拆；仅有实际换岗意义的切点。跨班界线在输出时单独切开。
    if not fixed and e - s >= 240:
        mid = (s + e) // 2
        cuts = set(BOUNDARIES)
        cuts.update(range(((s + 59) // 60) * 60, e, 60))
        cuts.add(mid)
        for cut in sorted(cuts):
            if cut == BOUNDARIES[1] and not (meal_center_day and _id(person) in MEAL_CENTER_IDS):
                if not s < cut < e:
                    continue
            elif cut - s < 60 or e - cut < 60:
                continue
            for place in PLACES:
                other = PLACES[1] if place == PLACES[0] else PLACES[0]
                opts.append([(s, cut, place), (cut, e, other)])
    # Keep designated special-day workers' existing short-shift behavior.
    elif not fixed and not (meal_center_day and _id(person) in MEAL_CENTER_IDS):
        afternoon_boundary = BOUNDARIES[1]
        if s < afternoon_boundary < e:
            hall, center = PLACES
            opts.extend([
                [(s, afternoon_boundary, hall), (afternoon_boundary, e, center)],
                [(s, afternoon_boundary, center), (afternoon_boundary, e, hall)],
            ])
    if flexible and not fixed and not (meal_center_day and _id(person) in MEAL_CENTER_IDS):
        # Half-hour grid, with at least 30 minutes on either side.
        for cut in range(((s + 59) // 30) * 30, e - 29, 30):
            if cut - s < 30:
                continue
            for first, second in (PLACES, PLACES[::-1]):
                option = [(s, cut, first), (cut, e, second)]
                if option not in opts:
                    opts.append(option)
    # A green-to-orange handover is also a normal shift boundary.
    if flexible and not fixed and not (meal_center_day and _id(person) in MEAL_CENTER_IDS):
        if s < 600 < e:
            for first, second in (PLACES, PLACES[::-1]):
                option = [(s, 600, first), (600, e, second)]
                if option not in opts:
                    opts.append(option)
                if e > 840:
                    opts.append([(s, 600, first), (600, 840, second), (840, e, first)])
    return opts


def _score(assignments, fixed, history, existing=(), cleaning=None, meal_center_day=False,
           patch_mode=False, meal_activity_window=None, prefer_single_hall=False,
           prioritize_lunch=False, flexible=False, busy_day=False):
    afternoon_patch = patch_mode and bool(assignments) and all(
        _start(person) >= 840 and _end(person) <= 1080
        for person, _ in assignments)
    all_segments = list(fixed)
    for _, segments in assignments:
        all_segments.extend(segments)
    edges = sorted({v for s,e,_ in all_segments for v in (s,e)})
    uncovered = 0
    imbalance = 0
    center_priority = 0
    lunch_shortfall = 0
    meal_staffing_penalty = 0
    ordinary_lunch_penalty = 0
    has_lunch_crowd = False
    single_hall_penalty = 0
    staffing_intervals = []
    # 10:00–16:00 同时有奇数位义工时，活动中心优先多一位。
    # 只对实际同时在岗的人数评分，不按整日报名人数。
    edges = sorted(set(edges) | {600, *LUNCH_WINDOW, 960} | ({840, 1080} if flexible or afternoon_patch else set()))
    for s,e in zip(edges, edges[1:]):
        if s >= e:
            continue
        counts = {place: 0 for place in PLACES}
        for a,b,place in all_segments:
            if a <= s and b >= e and place in counts:
                counts[place] += 1
        # 只评估有人报名的时间；无任何人报名时不影响地点决策
        total = sum(counts.values())
        staffing_intervals.append((s, e, total))
        if total:
            if prefer_single_hall and total == 1 and not counts[PLACES[0]]:
                single_hall_penalty += e - s
            uncovered += (e-s) * sum(n == 0 for n in counts.values())
            ordinary_lunch = not meal_activity_window and total >= 4 and LUNCH_WINDOW[0] <= s < LUNCH_WINDOW[1]
            if flexible and 840 <= s < 1080:
                # Actual simultaneous staffing: odd headcount favors center.
                desired_center = total // 2 if total == 1 else (total + 1) // 2
                imbalance += (e-s) * abs(desired_center - counts[PLACES[1]])
            elif not ordinary_lunch:
                imbalance += (e-s) * abs(counts[PLACES[0]] - counts[PLACES[1]])
            if meal_activity_window:
                meal_start, meal_end = meal_activity_window
                duration = max(0, min(e, meal_end) - max(s, meal_start))
                low, high = MEAL_HALL_TARGETS.get(total, (2, 3))
                hall = counts[PLACES[0]]
                meal_staffing_penalty += duration * max(0, low - hall, hall - high)
            if ordinary_lunch:
                has_lunch_crowd = True
                target = {4: 3, 6: 4}.get(total, (total + 1) // 2)
                ordinary_lunch_penalty += (e-s) * abs(target - counts[PLACES[1]])
            if 600 <= s < (1080 if flexible else 960):
                if total >= 3:
                    desired_center = (total + 1) // 2
                    shortfall = max(0, desired_center - counts["活动中心"])
                    center_priority += (e-s) * shortfall
                    lunch_shortfall += max(0, min(e, 780) - max(s, 660)) * shortfall
    # 方案 C：按班次、编号统计人数。跨地点者按该班服务时间比例分摊，
    # 避免为凑人数而额外拆班或把一人重复算作两人。
    from fractions import Fraction
    shift_people = {}
    def add_shift_person(identity, segments):
        for a, b, place in segments:
            for start, end, location in _split_shift([(a, b, place)]):
                minutes = shift_people.setdefault(shift_of(start), {}).setdefault(identity, dict.fromkeys(PLACES, 0))
                minutes[location] += end - start
    for i, row in enumerate(existing):
        a, b = _start(row), _end(row)
        place = row.get("assigned_place") or row.get("place")
        if a is not None and b is not None and b > a and place in PLACES:
            add_shift_person(_id(row) or ("existing", i), [(a, b, place)])
    for i, (person, segments) in enumerate(assignments):
        add_shift_person(_id(person) or ("new", i), segments)
    shift_imbalance = shift_center_penalty = 0
    for shift, persons in shift_people.items():
        center = sum(Fraction(v[PLACES[1]], sum(v.values())) for v in persons.values())
        total = len(persons)
        # 奇数允许相差一人；偶数力求相等。
        shift_imbalance += max(0, abs(total - 2 * center) - total % 2)
        if shift == "橙" and total >= 2:
            shift_center_penalty += max(0, (total + 1) // 2 - center) if total % 2 else 0
    history_penalty = sum(sum((b-a)*_history_score(person,place,history) for a,b,place in segs)
                          for person,segs in assignments)
    changes = sum(len(segs)-1 for _,segs in assignments)
    midpoint_penalty = sum(abs(segs[0][1] - (_start(person)+_end(person))//2)
                           for person,segs in assignments if len(segs)>1)
    rotation_penalty = 0
    if not fixed and len(assignments) == 2:
        (p1, seg1), (p2, seg2) = assignments
        if (_start(p1) == _start(p2) and _end(p1) == _end(p2)
                and _end(p1) - _start(p1) >= 240
                and not is_fixed_center(p1, meal_center_day) and not is_fixed_center(p2, meal_center_day)):
            rotation_penalty = sum(len(segs) == 1 for _, segs in assignments)
    # 同日轮替按编号汇总，已发布记录仅作为参考。
    by_id = {}
    active = {_id(person) for person, _ in assignments if not is_fixed_center(person, meal_center_day)} - {""}
    for row in existing:
        identity = _id(row)
        a,b = _start(row),_end(row)
        place = row.get("assigned_place") or row.get("place")
        if identity in active and a is not None and b is not None and b > a and place in PLACES:
            by_id.setdefault(identity, []).append((a,b,place))
    for person,segs in assignments:
        if _id(person) in active:
            by_id.setdefault(_id(person), []).extend(segs)
    clean_penalty = day_penalty = green_rotation_penalty = 0
    for identity,segs in by_id.items():
        before = {place: sum(max(0,min(b,840)-max(a,600)) for a,b,p in segs if p == place) for place in PLACES}
        after = {place: sum(max(0,b-max(a,840)) for a,b,p in segs if p == place) for place in PLACES}
        if sum(before.values()) and sum(after.values()):
            day_penalty += sum(before[p]*after[p] for p in PLACES) / (sum(before.values())*sum(after.values()))
        # Include separate signups and frozen published rows for the same ID.
        # Compare adjacent shifts, not individual signup records.
        green = {p: sum(max(0, min(b, 600)-a) for a,b,q in segs if q == p) for p in PLACES}
        if sum(green.values()) and sum(before.values()):
            green_rotation_penalty += sum(green[p]*before[p] for p in PLACES) / (sum(green.values())*sum(before.values()))
        clean_place = (cleaning or {}).get(identity)
        if clean_place in PLACES:
            clean_penalty += int(min(segs)[2] == clean_place)
    preference = ()
    if patch_mode:
        flexible_full = [(person, segs) for person, segs in assignments
                         if is_full_duty(person) and not is_fixed_center(person, meal_center_day)]
        if flexible_full:
            preference = (lunch_shortfall,)
    meal_full = [segs for person, segs in assignments
                 if meal_center_day and _id(person) in MEAL_CENTER_IDS and is_full_duty(person)]
    if meal_full:
        # 覆盖相同且符合 4＋4 时，指定义工优先上午活动中心。
        preference += (sum(segs[0][2] != "活动中心" for segs in meal_full),)
    # Compare lunch against the full day's balance, without moving an extra
    # volunteer within the morning solely to meet the lunch ratio.
    lunch_moves = sum(
        600 < segs[0][1] < 840
        for _, segs in assignments if len(segs) > 1)
    lunch_cost = ordinary_lunch_penalty
    if has_lunch_crowd:
        lunch_cost += (LUNCH_WINDOW[1] - LUNCH_WINDOW[0]) * lunch_moves
    cross_penalty = sum(
        not any(left[1] == 840 and left[2] != right[2]
                for left, right in zip(segs, segs[1:]))
        for person, segs in assignments
        if flexible and _start(person) <= 780 and _end(person) >= 900
        and not is_full_duty(person) and not is_fixed_center(person, meal_center_day)
        and not (meal_center_day and _id(person) in MEAL_CENTER_IDS)
    )
    staffing = imbalance + 2 * lunch_cost
    if flexible:
        short_moves = sum(
            1 for person, segs in assignments
            if not is_full_duty(person) and len(segs) > 1
            and any(b-a < 60 and (busy_day or any(
                x < b and y > a and n >= 4 for x,y,n in staffing_intervals))
                for a,b,_ in segs))
        # Coverage first; protect busy-day short segments, then actual staffing.
        # Cross-shift rotation is a tie-breaker, not a reason to leave a worse ratio.
        # Equal actual staffing must not reward unnecessary within-shift moves
        # merely to improve historical or aggregate fairness scores.
        within_shift_moves = sum(
            1 for _, segs in assignments
            for left, right in zip(segs, segs[1:])
            if left[2] != right[2] and left[1] not in BOUNDARIES)
        staffing = (short_moves, staffing, cross_penalty, within_shift_moves, green_rotation_penalty)
    return (uncovered, *preference, single_hall_penalty, meal_staffing_penalty,
            lunch_cost if fixed or prioritize_lunch else 0, staffing, shift_imbalance,
            shift_center_penalty, center_priority, clean_penalty, day_penalty,
            rotation_penalty, history_penalty, changes, midpoint_penalty)


def _split_shift(segments):
    for a,b,place in segments:
        cuts = [a] + [x for x in BOUNDARIES if a < x < b] + [b]
        for s,e in zip(cuts,cuts[1:]):
            yield s,e,place


def _improve_full_duty_coverage(chosen, score, meal_center_day, fixed=(), preserved=(),
                                patch_mode=False):
    """Only relax 14:00 handover for strictly better coverage; never move existing rows."""
    start, switch, end = FULL_DUTY
    standard = _full_duty_options() + [
        [(start, switch, place), (switch, end, place)] for place in PLACES
    ]
    eligible = [i for i, (person, _) in enumerate(chosen)
                if is_full_duty(person) and not is_fixed_center(person, meal_center_day)]

    def compatible(option):
        return all(place == old_place or max(a, x) >= min(b, y)
                   for a, b, place in option for x, y, old_place in preserved)

    def replace(index, option):
        return chosen[:index] + [(chosen[index][0], option)] + chosen[index + 1:]

    def candidates(index):
        cuts = {point for a, b, _ in fixed for point in (a, b)}
        cuts.update(point for i, (_, segments) in enumerate(chosen) if i != index
                    for a, b, _ in segments for point in (a, b))
        cuts.update(point for a, b, _ in chosen[index][1] for point in (a, b))
        cuts.update(point for a, b, _ in preserved for point in (a, b))
        return [[(start, cut, morning), (cut, end, afternoon)]
                for cut in sorted(cuts) if start < cut < end and cut != switch
                for morning, afternoon in (PLACES, PLACES[::-1])]

    def standard_rank(index, option):
        value = score(replace(index, option), prioritize_lunch=True)
        # Coverage and lone-volunteer hall priority are genuine exceptions.
        # Otherwise a standard 14:00 handover outranks staffing/fairness scores.
        # Derive the preference count exactly as _score does (not from mode alone).
        preference_count = int(bool(patch_mode and eligible)) + int(any(
            meal_center_day and _id(person) in MEAL_CENTER_IDS and is_full_duty(person)
            for person, _ in chosen))
        single_hall = value[1 + preference_count]
        return (value[0], single_hall, option not in _full_duty_options(), value)


    for _ in eligible:
        changed = False
        for index in eligible:
            standard_options = [option for option in standard if compatible(option)]
            if not standard_options:
                continue
            best_standard = min(standard_options, key=lambda option: standard_rank(index, option))
            standard_score = score(replace(index, best_standard))
            better_coverage = [
                option for option in candidates(index)
                if compatible(option) and score(replace(index, option))[0] < standard_score[0]
            ]
            if better_coverage:
                best = min(
                    better_coverage,
                    key=lambda option: (
                        score(replace(index, option)),
                        abs(option[0][1] - switch),
                    ),
                )
            else:
                best = best_standard
            if chosen[index][1] != best:
                chosen = replace(index, best)
                changed = True
        if not changed:
            break
    return chosen


def plan(people, existing=(), history=None, cleaning=None, target_date=None, *,
         patch_mode=False, preserved=(), meal_activity_window=None, prefer_single_hall=False):
    """只安排 people，existing 作为不可变覆盖参考。

    meal_activity_window 为已确认膳食活动的起止时间，以午夜后的分钟数表示。
    """
    history = history or {}
    # Date-aware production calls use flexible short-shift options. Legacy
    # undated calls retain their original behavior.
    flexible = bool(target_date)
    meal_center_day = is_meal_center_day(target_date)
    day = date.fromisoformat(str(target_date)[:10]) if target_date else None
    busy_day = bool(day and (day.weekday() >= 5 or meal_center_day or (day.month, day.day) == (1, 1)))
    existing = list(existing)
    fixed = []
    for row in existing:
        s,e = _start(row),_end(row)
        place = row.get("assigned_place") or row.get("place")
        if s is not None and e is not None and e > s and place in PLACES:
            fixed.append((s,e,place))
    def options_for(person):
        options = _options(person, meal_center_day, patch_mode, flexible)
        if (patch_mode and flexible and not is_full_duty(person)
                and not is_fixed_center(person, meal_center_day)
                and not (meal_center_day and _id(person) in MEAL_CENTER_IDS)):
            # Published shifts can have non-grid boundaries; consider actual gaps.
            start, end = _start(person), _end(person)
            if start is not None and end is not None:
                for cut in sorted({t for a,b,_ in fixed for t in (a,b)}):
                    if start + 30 <= cut <= end - 30:
                        for first, second in (PLACES, PLACES[::-1]):
                            option = [(start,cut,first),(cut,end,second)]
                            if option not in options:
                                options.append(option)
        if preserved:
            # 单笔补排只允许新增缺口，优先选择与本报名已有地点相容的方案。
            compatible = [segments for segments in options
                          if all(place == old_place or max(a, x) >= min(b, y)
                                 for a, b, place in segments for x, y, old_place in preserved)]
            if compatible:
                return compatible
            if is_full_duty(person) and not is_fixed_center(person, meal_center_day):
                start, switch, end = FULL_DUTY
                alternatives = [[(start, end, place)] for place in PLACES]
                cuts = {point for a, b, _ in preserved for point in (a, b)}
                alternatives += [[(start, cut, morning), (cut, end, afternoon)]
                                 for cut in sorted(cuts) if start < cut < end and cut != switch
                                 for morning, afternoon in (PLACES, PLACES[::-1])]
                compatible = [segments for segments in alternatives
                              if all(place == old_place or max(a, x) >= min(b, y)
                                     for a, b, place in segments for x, y, old_place in preserved)]
                if compatible:
                    return compatible
            return options
        return options

    def score(assignments, prioritize_lunch=False):
        return _score(assignments, fixed, history, existing, cleaning, meal_center_day,
                      patch_mode, meal_activity_window, prefer_single_hall, prioritize_lunch, flexible, busy_day)

    people = [p for p in people if options_for(p)]
    # 先安排时间覆盖较长的人，确保少人日的基本覆盖。
    people.sort(key=lambda p: (_start(p), -(_end(p)-_start(p)), _id(p), str(p.get("name") or "")))
    chosen = []
    for p in people:
        options = options_for(p)
        best = min(options, key=lambda segs: score(chosen+[(p,segs)]))
        chosen.append((p,best))
    # 未发布完整排班可反复改善，补排时 existing 永远不变。
    for _ in range(5):
        improved = False
        for i,(p,current) in enumerate(chosen):
            options = options_for(p)
            best = min(options, key=lambda segs: score(chosen[:i]+[(p,segs)]+chosen[i+1:]))
            if score(chosen[:i]+[(p,best)]+chosen[i+1:]) < score(chosen):
                chosen[i] = (p,best)
                improved = True
        if not improved:
            break
    # 联合改善：单人调整可能暂时制造空岗，无法完成公平交换。
    # 限制轮数，避免大日子无限搜索。
    for _ in range(3):
        improved = False
        for i in range(len(chosen)):
            for j in range(i+1,len(chosen)):
                p1,s1 = chosen[i]
                p2,s2 = chosen[j]
                current_score = score(chosen)
                best = None
                for a in options_for(p1):
                    for b in options_for(p2):
                        candidate = list(chosen)
                        candidate[i],candidate[j] = (p1,a),(p2,b)
                        candidate_score = score(candidate)
                        if candidate_score < current_score:
                            current_score,best = candidate_score,candidate
                if best is not None:
                    chosen = best
                    improved = True
        if not improved:
            break
    # 两位相同时段必须联合选择，单人逐个优化会卡在局部最优。
    if len(chosen) == 2 and not fixed:
        p1, _ = chosen[0]
        p2, _ = chosen[1]
        best_pair = min(((a,b) for a in options_for(p1) for b in options_for(p2)),
                        key=lambda pair: score([(p1,pair[0]),(p2,pair[1])]))
        chosen = [(p1,best_pair[0]), (p2,best_pair[1])]
    chosen = _improve_full_duty_coverage(chosen, score, meal_center_day, fixed, preserved,
                                         patch_mode)
    result = []
    for person,segments in chosen:
        for s,e,place in _split_shift(segments):
            item = dict(person)
            item.update(start_time=min_to_ampm(s),end_time=min_to_ampm(e),
                        开始时间=min_to_ampm(s),结束时间=min_to_ampm(e),
                        role="值班",岗位="值班")
            result.append((shift_of(s)+place,item))
            if target_date:
                print(f"[duty-v2-plan] date={target_date} mode={'patch' if patch_mode else 'full'} "
                      f"signup={person.get('signup_id', person.get('id', '-'))} "
                      f"volunteer={_id(person)} shift={shift_of(s)} "
                      f"{min_to_ampm(s)}–{min_to_ampm(e)} {place} "
                      f"handover={len({p for _,_,p in segments})>1}", flush=True)
    return result
