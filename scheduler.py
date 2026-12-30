"""Daily zoning scheduler for CHT stores.

Pipeline per day:
1. Schedule 15-min Huddle ('H') blocks (pre-open morning start; 11:00 AM on Mon-Wed including 10am
   starters; 12:00 PM & 2:00 PM on Thu-Sun) for floor staff.
2. Schedule staggered 40-min (3-slot, 2:00-3:30 into shift) and 10-min (1-slot) breaks.
3. Schedule 15-min AD slots every 3 hours using HB staff (shifting past H if needed).
4. Schedule hourly 1-hour blocks of RM, R, GR, and FR respecting eligibility (RM rotated evenly
   among PT MSA, FT MSA, and SV; equal CAS/PT Grade SA Register distribution with max 1-hour
   consecutive R; CAS priority on GR/FR; SV fallback for R only), allowing a 15-min CS extension
   across 11:00/12:00/14:00 Huddles followed by a 45-min post-Huddle handoff.
5. Fill remaining working slots with home department for non-CAS staff ('CAS' for casual staff).
"""
from __future__ import annotations

from collections import defaultdict
from typing import Dict, List, Optional, Tuple

from config import (
    AD_ELIGIBLE_DEPTS,
    DAYS,
    EXCLUDED_CS_DEPTS,
    EXCLUDED_CS_GRADES,
    FR_ELIGIBLE_DEPTS,
    GR_ELIGIBLE_CONTRACTS,
    SV_GRADE,
    DayConfig,
    default_day_configs,
)
from models import CoverageWarning, DaySchedule, Employee, Shift, WeekRoster, slot_to_str

CS_TASKS = ("R", "FR", "GR", "RM")


def _is_cs_excluded(emp: Employee) -> bool:
    return emp.grade_upper in EXCLUDED_CS_GRADES or emp.dept_upper in EXCLUDED_CS_DEPTS


def _is_rm_eligible(emp: Employee) -> bool:
    """RM eligible: only PT with MSA role, FT with MSA role, and SV (excluding SM/ASM/ADMIN)."""
    if emp.is_casual or _is_cs_excluded(emp):
        return False
    return (
        (emp.grade_upper == "MSA" and (emp.is_part_time or emp.is_full_time))
        or emp.grade_upper == SV_GRADE
    )


def _is_eligible_for_task(emp: Employee, task: str, allow_sv_fallback: bool = False) -> bool:
    if _is_cs_excluded(emp):
        return False
    if task == "RM":
        return _is_rm_eligible(emp)
    if emp.grade_upper == SV_GRADE:
        return task == "R" and allow_sv_fallback
    if task == "FR":
        return emp.is_casual or emp.dept_upper in FR_ELIGIBLE_DEPTS
    if task == "GR":
        if emp.grade_upper == "MSA" and (emp.is_part_time or emp.is_full_time):
            return False
        return emp.is_casual or emp.contract_upper in GR_ELIGIBLE_CONTRACTS
    if task == "R":
        return True
    return False


def _break_plan(shift: Shift) -> Tuple[int, int]:
    """Return (num_40_breaks, num_10_breaks) per Info sheet rules."""
    hrs = shift.duration_hours
    if hrs < 4.0:
        return (0, 0)
    if hrs <= 5.0:
        return (0, 1)
    if hrs < 7.0:
        return (1, 0)
    if hrs < 10.0:
        return (1, 1)
    return (2, 0)


# 40-min break window: start no earlier than 2:00 and no later than 3:30 after shift start
BREAK40_EARLIEST_OFFSET = 8   # 2h00 in 15-min slots
BREAK40_LATEST_OFFSET = 14    # 3h30 in 15-min slots


def _candidate_40_starts(shift: Shift, is_second_of_two: bool = False, first_start: Optional[int] = None) -> List[int]:
    """Return valid starting slots for a 3-slot (40-min) break within shift.

    The (first) 40-min break starts between 2:00 and 3:30 after shift start. For 10h+ shifts the
    second 40-min break follows at least 2h45 after the first and finishes 1h45 before shift end.
    """
    start, end = shift.start_slot, shift.end_slot
    dur = shift.duration_slots

    if is_second_of_two:
        lo = max((first_start or start) + 11, start + 22)
        hi = end - 7
    else:
        lo = start + BREAK40_EARLIEST_OFFSET
        # Break must finish with at least 1h of shift remaining
        hi = min(start + BREAK40_LATEST_OFFSET, end - 7)

    if hi < lo:
        mid = max(start + 2, min(end - 5, start + dur // 2 - 1))
        return [max(lo, mid)] if lo + 3 <= end else [mid]
    return list(range(lo, hi + 1))


def _candidate_10_starts(shift: Shift, meal_slots: List[int]) -> List[int]:
    """Return valid starting slots for a 1-slot (10-min) break (1:15-2:15 before end on 7h+ shifts)."""
    start, end = shift.start_slot, shift.end_slot
    hrs = shift.duration_hours

    if hrs <= 5.0:
        # Midpoint or 10-15 min before midpoint
        mid = start + shift.duration_slots // 2
        cands = [mid - 1, mid]
    elif hrs >= 9.0:
        # 1:30 to 2:15 before end (includes :00 and :45 hour boundaries)
        cands = [end - 9, end - 8, end - 7, end - 6]
    else:
        # 7.0 to <9.0 hr shift: 1:15 to 2:00 before end (includes :00 and :45 hour boundaries)
        cands = [end - 8, end - 7, end - 6, end - 5]

    meal_set = set(meal_slots)
    valid = [s for s in cands if start < s < end and s not in meal_set]
    if not valid:
        # Fallback: any free slot near the end
        valid = [s for s in range(max(start + 1, end - 9), end - 1) if s not in meal_set]
    return valid


def _huddle_slot_for_shift(day_name: str, shift: Shift) -> Optional[int]:
    """Return the 15-min Huddle ('H') slot for a shift, or None if excluded / no huddle.

    Rules:
    - ADMIN excluded; all floor staff (CAS, PT, FT, MSA, SV, SM/ASM) get 1 arrival Huddle.
    - Morning pre-open starts (< 10:00 AM, e.g. 8:30 weekday / 9:00 weekend): first 15 min of shift.
    - Mon-Wed (11:00 AM midday huddle):
        * 10:00 AM - 11:00 AM starters (10:00, 10:30, 11:00) join the 11:00 AM huddle (slot 44).
        * 11:15 AM - 2:00 PM starters (if any) join the 2:00 PM huddle (slot 56).
    - Thu-Sun (12:00 PM & 2:00 PM huddles):
        * 10:00 AM store-open starters skip Huddle.
        * 10:15 AM - 12:00 PM starters (10:30, 11:00, 11:30, 12:00) join the 12:00 PM huddle (slot 48).
        * 12:15 PM - 2:00 PM starters (13:00, 13:30, 14:00) join the 2:00 PM huddle (slot 56).
    - Starters after 2:00 PM: no Huddle.
    """
    if shift.employee.dept_upper == "ADMIN":
        return None
    s = shift.start_slot
    if s < 40:
        return s
    if day_name in ("Mon", "Tue", "Wed"):
        if 40 <= s <= 44:
            return 44 if shift.is_working(44) else None
        if 45 <= s <= 56:
            return 56 if shift.is_working(56) else None
        return None

    # Thu-Sun
    if s == 40:
        return None
    if 41 <= s <= 48:
        return 48 if shift.is_working(48) else None
    if 49 <= s <= 56:
        return 56 if shift.is_working(56) else None
    return None


def schedule_huddle(day_schedule: DaySchedule) -> None:
    """Assign 15-min Huddle ('H') blocks before breaks, AD, and customer service tasks."""
    for sh in day_schedule.shifts:
        h_slot = _huddle_slot_for_shift(day_schedule.day_name, sh)
        if h_slot is not None and sh.is_free(h_slot):
            sh.assignments[h_slot] = "H"


def schedule_breaks(day_schedule: DaySchedule, day_config: DayConfig) -> None:
    """Place staggered 40-min (3-slot) and 10-min (1-slot) breaks for all working staff."""
    ad_slot_set = {h * 4 for h in day_config.ad_hours}
    total_40_at: Dict[int, int] = defaultdict(int)
    huddle_at: Dict[int, int] = defaultdict(int)
    dept_40_at: Dict[Tuple[str, int], int] = defaultdict(int)
    cas_40_at: Dict[int, int] = defaultdict(int)
    total_10_at: Dict[int, int] = defaultdict(int)

    # Count working vs off-floor (in Huddle or on break) across HB, RM, GR, FR, and total CS-eligible staff
    hb_working_at: Dict[int, int] = defaultdict(int)
    rm_working_at: Dict[int, int] = defaultdict(int)
    rm_break_at: Dict[int, int] = defaultdict(int)
    gr_working_at: Dict[int, int] = defaultdict(int)
    gr_off_at: Dict[int, int] = defaultdict(int)
    fr_working_at: Dict[int, int] = defaultdict(int)
    fr_off_at: Dict[int, int] = defaultdict(int)
    cs_working_at: Dict[int, int] = defaultdict(int)
    cs_off_at: Dict[int, int] = defaultdict(int)
    working_at: Dict[int, int] = defaultdict(int)
    for sh in day_schedule.shifts:
        is_rm = _is_rm_eligible(sh.employee)
        is_gr = _is_eligible_for_task(sh.employee, "GR", allow_sv_fallback=False)
        is_fr = _is_eligible_for_task(sh.employee, "FR", allow_sv_fallback=False)
        is_cs_any = not _is_cs_excluded(sh.employee) and sh.employee.grade_upper != SV_GRADE
        for s in sh.working_slots:
            working_at[s] += 1
            if is_rm:
                rm_working_at[s] += 1
            if is_gr:
                gr_working_at[s] += 1
            if is_fr:
                fr_working_at[s] += 1
            if is_cs_any:
                cs_working_at[s] += 1
        if sh.employee.dept_upper in AD_ELIGIBLE_DEPTS:
            for s in sh.working_slots:
                hb_working_at[s] += 1
        for s, task in sh.assignments.items():
            if task == "H":
                huddle_at[s] += 1
                dept_40_at[(sh.employee.dept_upper, s)] += 1
                if is_rm:
                    rm_break_at[s] += 1
                if is_gr:
                    gr_off_at[s] += 1
                if is_fr:
                    fr_off_at[s] += 1
                if is_cs_any:
                    cs_off_at[s] += 1

    def total_hourly_need(slot: int) -> int:
        h = slot // 4
        return (
            day_config.register_targets.get(h, 0)
            + day_config.gr_targets.get(h, 0)
            + day_config.fr_targets.get(h, 0)
        )

    # Place 40-min breaks first. Most constrained (narrowest window) first, HB and RM-eligible before
    # others so AD and hourly RM coverage stay protected, then by shift start.
    ordered_shifts = sorted(
        day_schedule.shifts,
        key=lambda sh: (
            len(_candidate_40_starts(sh)),
            0
            if sh.employee.dept_upper in AD_ELIGIBLE_DEPTS
            else (1 if _is_rm_eligible(sh.employee) else (2 if sh.employee.is_casual else 3)),
            sh.start_slot,
            sh.end_slot,
            sh.employee.first_name.lower(),
        ),
    )

    meal_slots_by_emp: Dict[int, List[int]] = defaultdict(list)

    for sh in ordered_shifts:
        n40, _ = _break_plan(sh)
        emp = sh.employee
        first_start: Optional[int] = None

        for idx in range(n40):
            raw_cands = _candidate_40_starts(sh, is_second_of_two=(idx == 1), first_start=first_start)
            cands = [s0 for s0 in raw_cands if sh.is_free_range([s0, s0 + 1, s0 + 2])]
            if not cands:
                # Fallback outside 2:00-3:30 only if Huddle blocked every slot in a very short shift
                cands = [
                    s0
                    for s0 in range(sh.start_slot + 1, sh.end_slot - 3)
                    if sh.is_free_range([s0, s0 + 1, s0 + 2])
                ]
            if not cands:
                continue

            is_rm_emp = _is_rm_eligible(emp)
            is_gr_emp = _is_eligible_for_task(emp, "GR", allow_sv_fallback=False)
            is_fr_emp = _is_eligible_for_task(emp, "FR", allow_sv_fallback=False)
            is_cs_emp = not _is_cs_excluded(emp) and emp.grade_upper != SV_GRADE

            def score_40(s0: int) -> Tuple:
                slots = [s0, s0 + 1, s0 + 2]
                # 1. Avoid blocking AD, RM, GR, FR, or total CS+RM floor headcount (especially during 11:00/12:00/14:00 Huddles)
                ad_conflict = 0
                if emp.dept_upper in AD_ELIGIBLE_DEPTS:
                    for s in slots:
                        if s in ad_slot_set:
                            # Heavy penalty if this would leave 0 HB staff free at an AD slot
                            hb_on_break = dept_40_at[("HB", s)]
                            if hb_working_at[s] - hb_on_break <= 1:
                                ad_conflict += 10
                            else:
                                ad_conflict += 1
                rm_conflict = 0
                if is_rm_emp:
                    for s in slots:
                        rm_tgt = day_config.rm_targets.get(s // 4, 0)
                        if rm_tgt > 0:
                            if rm_working_at[s] - rm_break_at[s] <= rm_tgt:
                                rm_conflict += 10
                            elif rm_break_at[s] > 0:
                                rm_conflict += 1
                gr_conflict = 0
                for s in slots:
                    if is_gr_emp:
                        gr_tgt = day_config.gr_targets.get(s // 4, 0)
                        if gr_tgt > 0 and gr_working_at[s] - gr_off_at[s] <= gr_tgt:
                            gr_conflict += 10
                    if is_fr_emp:
                        fr_tgt = day_config.fr_targets.get(s // 4, 0)
                        if fr_tgt > 0 and fr_working_at[s] - fr_off_at[s] <= fr_tgt:
                            gr_conflict += 10
                    if is_cs_emp:
                        tot_need = total_hourly_need(s)
                        huddle_buf = 1 if huddle_at[s] > 0 else 0
                        if tot_need > 0 and cs_working_at[s] - cs_off_at[s] <= tot_need + huddle_buf:
                            gr_conflict += 10
                # 2. Spread breaks evenly: minimise peak number of staff on a 40-min break at once
                peak_concurrent = max(total_40_at[s] for s in slots)
                # 3. ...relative to how many staff are on the floor (counting Huddle staff as already off-floor)
                peak_ratio = max(
                    (total_40_at[s] + huddle_at[s] + 1) / max(working_at[s], 1) for s in slots
                )
                # 4. Minimise overlapping breaks within same department / among CAS
                same_group_overlap = (
                    sum(cas_40_at[s] for s in slots)
                    if emp.is_casual
                    else sum(dept_40_at[(emp.dept_upper, s)] for s in slots)
                )
                sum_concurrent = sum(total_40_at[s] for s in slots)
                # 5. Prefer staying inside a single clock hour (:00..:45 or :15..:00)
                crosses_hour = 0 if (s0 % 4 in (0, 1)) else 1
                # 6. Gentle tie-break near middle of the 2:00-3:30 window
                mid_cand = cands[len(cands) // 2]
                dist_from_mid = abs(s0 - mid_cand)
                return (
                    ad_conflict,
                    rm_conflict,
                    gr_conflict,
                    peak_concurrent,
                    round(peak_ratio, 3),
                    same_group_overlap,
                    sum_concurrent,
                    crosses_hour,
                    dist_from_mid,
                )

            best_s0 = min(cands, key=score_40)
            first_start = best_s0
            for s in (best_s0, best_s0 + 1, best_s0 + 2):
                sh.assignments[s] = "40"
                meal_slots_by_emp[emp.emp_id].append(s)
                total_40_at[s] += 1
                dept_40_at[(emp.dept_upper, s)] += 1
                if emp.is_casual:
                    cas_40_at[s] += 1
                if is_rm_emp:
                    rm_break_at[s] += 1
                if is_gr_emp:
                    gr_off_at[s] += 1
                if is_fr_emp:
                    fr_off_at[s] += 1
                if is_cs_emp:
                    cs_off_at[s] += 1

    # Now place 10-min breaks
    for sh in ordered_shifts:
        _, n10 = _break_plan(sh)
        if n10 == 0:
            continue
        emp = sh.employee
        is_rm_emp = _is_rm_eligible(emp)
        is_gr_emp = _is_eligible_for_task(emp, "GR", allow_sv_fallback=False)
        is_fr_emp = _is_eligible_for_task(emp, "FR", allow_sv_fallback=False)
        is_cs_emp = not _is_cs_excluded(emp) and emp.grade_upper != SV_GRADE
        occupied = list(meal_slots_by_emp[emp.emp_id]) + list(sh.assignments.keys())
        cands = [s for s in _candidate_10_starts(sh, occupied) if sh.is_free(s)]
        if not cands:
            continue

        def score_10(s: int) -> Tuple[int, int, int, int, int, int, int]:
            ad_conflict = 1 if (emp.dept_upper in AD_ELIGIBLE_DEPTS and s in ad_slot_set) else 0
            rm_tgt = day_config.rm_targets.get(s // 4, 0)
            rm_conflict = (
                10
                if (is_rm_emp and rm_tgt > 0 and rm_working_at[s] - rm_break_at[s] <= rm_tgt)
                else (1 if (is_rm_emp and rm_tgt > 0 and rm_break_at[s] > 0) else 0)
            )
            gr_tgt = day_config.gr_targets.get(s // 4, 0)
            fr_tgt = day_config.fr_targets.get(s // 4, 0)
            tot_need = total_hourly_need(s)
            gr_conflict = 0
            if is_gr_emp and gr_tgt > 0 and gr_working_at[s] - gr_off_at[s] <= gr_tgt:
                gr_conflict += 10
            if is_fr_emp and fr_tgt > 0 and fr_working_at[s] - fr_off_at[s] <= fr_tgt:
                gr_conflict += 10
            if is_cs_emp and tot_need > 0 and cs_working_at[s] - cs_off_at[s] <= tot_need:
                gr_conflict += 10
            # Keep 10-min breaks on :00 or :45 hour edges for ALL staff (whenever floor coverage allows)
            # so a 10-min break never slices the middle (:15 or :30) of an R, GR, FR, or RM block.
            edge_pref = 0 if (s % 4 in (0, 3)) else 1
            overlap = total_10_at[s] + total_40_at[s] + huddle_at[s]
            return (ad_conflict, rm_conflict, gr_conflict, edge_pref, overlap, s)

        best_s = min(cands, key=score_10)
        sh.assignments[best_s] = "10"
        total_10_at[best_s] += 1
        if is_rm_emp:
            rm_break_at[best_s] += 1
        if is_gr_emp:
            gr_off_at[best_s] += 1
        if is_fr_emp:
            fr_off_at[best_s] += 1
        if is_cs_emp:
            cs_off_at[best_s] += 1


def schedule_ad(day_schedule: DaySchedule, day_config: DayConfig) -> None:
    """Assign 15-min AD slots every 3 hours to available HB staff."""
    ad_counts: Dict[int, int] = defaultdict(int)

    for ad_hour in day_config.ad_hours:
        target_slot = ad_hour * 4
        # Try exact :00 slot first; if all HB staff are on break at :00, try :15/:30/:45
        placed = False
        for offset in (0, 1, 2, 3):
            slot = target_slot + offset
            candidates = [
                sh
                for sh in day_schedule.shifts
                if sh.employee.dept_upper in AD_ELIGIBLE_DEPTS and sh.is_free(slot)
            ]
            if candidates:
                chosen = min(
                    candidates,
                    key=lambda sh: (
                        ad_counts[sh.employee.emp_id],
                        sh.start_slot,
                        sh.employee.first_name.lower(),
                    ),
                )
                chosen.assignments[slot] = "AD"
                ad_counts[chosen.employee.emp_id] += 1
                placed = True
                break

        if not placed:
            day_schedule.warnings.append(
                CoverageWarning(
                    day=day_schedule.day_name,
                    slot=target_slot,
                    task="AD",
                    target=1,
                    actual=0,
                    message=f"{day_schedule.day_name} {slot_to_str(target_slot)}: No HB staff available for AD",
                )
            )


def _is_primary_register_pool(emp: Employee) -> bool:
    """Primary Register pool: Casual and Part-Time staff with Grade SA (equally)."""
    if _is_cs_excluded(emp):
        return False
    return emp.grade_upper == "SA" and (emp.is_casual or emp.is_part_time)


def _would_exceed_consecutive_slots(
    shift: Shift,
    task: str,
    new_slots: List[int],
    max_slots: int = 4,
) -> bool:
    """Return True if assigning `task` to `new_slots` creates > `max_slots` contiguous slots of `task`."""
    assigned = {s for s, t in shift.assignments.items() if t == task} | set(new_slots)
    for s in new_slots:
        lo = s
        while (lo - 1) in assigned:
            lo -= 1
        hi = s
        while (hi + 1) in assigned:
            hi += 1
        if (hi - lo + 1) > max_slots:
            return True
    return False


def _prev_hour_tasks(shift: Shift, hour: int) -> set[str]:
    prev_start = (hour - 1) * 4
    return {
        shift.assignments[s]
        for s in range(prev_start, prev_start + 4)
        if s in shift.assignments
    }


def _trailing_task_run_before(shift: Shift, slot: int) -> Tuple[Optional[str], int]:
    """Return (task_at_prev_slot, contiguous_run_length_ending_at_slot_minus_1)."""
    prev_task = shift.assignments.get(slot - 1)
    if prev_task not in CS_TASKS:
        return None, 0
    length = 1
    cur = slot - 2
    while shift.assignments.get(cur) == prev_task:
        length += 1
        cur -= 1
    return prev_task, length


def _target_for_task(day_config: DayConfig, task: str, hour: int) -> int:
    if task == "RM":
        return day_config.rm_targets.get(hour, 0)
    if task == "R":
        return day_config.register_targets.get(hour, 0)
    if task == "GR":
        return day_config.gr_targets.get(hour, 0)
    if task == "FR":
        return day_config.fr_targets.get(hour, 0)
    return 0


def _cs_slots_so_far(shift: Shift) -> int:
    return sum(1 for v in shift.assignments.values() if v in CS_TASKS)


def _task_slots_so_far(shift: Shift, task: str) -> int:
    return sum(1 for v in shift.assignments.values() if v == task)


def schedule_customer_service(day_schedule: DaySchedule, day_config: DayConfig) -> None:
    """Assign hourly RM, R, GR, and FR blocks respecting eligibility, even rotation, and consecutive limits."""
    for hour in day_config.trading_hours:
        hour_slots = [hour * 4 + offset for offset in range(4)]

        # Order: RM (PT MSA / FT MSA / SV, 1/hr rotated evenly) -> R (equal CAS & PT Grade SA, max 1h consecutive)
        #        -> GR (CAS or PT non-MSA only) -> FR (CAS or M/L/ACC).
        # Per-slot scarcity checks stop an earlier task from taking the last person eligible for a later task.
        task_targets = [
            ("RM", day_config.rm_targets.get(hour, 0)),
            ("R", day_config.register_targets.get(hour, 0)),
            ("GR", day_config.gr_targets.get(hour, 0)),
            ("FR", day_config.fr_targets.get(hour, 0)),
        ]

        # Track how many non-CAS staff per dept are free across a slot range (for dept-preservation tie-breaking)
        def free_dept_count(dept: str, slots: List[int]) -> int:
            return sum(
                1
                for sh in day_schedule.shifts
                if not sh.employee.is_casual
                and sh.employee.dept_upper == dept
                and sh.is_free_range(slots)
            )

        # Per-slot free headcount eligible for any of the given tasks (used to protect later tasks this hour)
        def free_eligible_at_slot(task_names: Tuple[str, ...], slot: int) -> int:
            return sum(
                1
                for sh in day_schedule.shifts
                if any(_is_eligible_for_task(sh.employee, t, allow_sv_fallback=False) for t in task_names)
                and sh.is_free(slot)
            )

        for t_idx, (task, target) in enumerate(task_targets):
            if target <= 0:
                continue

            later_needs = [(t, tgt) for t, tgt in task_targets[t_idx + 1 :] if tgt > 0]
            next_task_tgt = _target_for_task(day_config, task, hour + 1)

            # Pass A: Assign full 1-hour (4-slot) contiguous blocks (also continues any 1-slot :45 forward link up to 5 slots = 75m)
            assigned_full = 0
            while assigned_full < target:
                chosen = _pick_best_candidate(
                    day_schedule=day_schedule,
                    task=task,
                    hour=hour,
                    slots=hour_slots,
                    free_dept_count_fn=free_dept_count,
                    free_eligible_at_slot_fn=free_eligible_at_slot,
                    later_needs=later_needs,
                    allow_sv_fallback=False,
                    forbid_starve_fr=True,
                    forbid_exceed_r=(task in ("R", "RM")),
                    forbid_isolated_15m=True,
                    next_task_target=next_task_tgt,
                )
                if chosen is None and task == "R":
                    chosen = _pick_best_candidate(
                        day_schedule=day_schedule,
                        task=task,
                        hour=hour,
                        slots=hour_slots,
                        free_dept_count_fn=free_dept_count,
                        free_eligible_at_slot_fn=free_eligible_at_slot,
                        later_needs=later_needs,
                        allow_sv_fallback=True,
                        forbid_starve_fr=True,
                        forbid_exceed_r=True,
                        forbid_isolated_15m=True,
                        next_task_target=next_task_tgt,
                    )
                if chosen is None:
                    break
                for s in hour_slots:
                    chosen.assignments[s] = task
                assigned_full += 1

            # Pass B: Fill remaining slots preferring 45m-75m attached blocks (15m backward extension + 45m remainder,
            # or 45m :00-:45 + forward-attached :45 into next hour), falling back to 30m + 30m splits before ever
            # allowing an isolated 15m block.
            def can_forward_attach_45(exclude_shift: Optional[Shift] = None) -> bool:
                if next_task_tgt <= 0:
                    return False
                fwd_slots = [hour_slots[3], (hour + 1) * 4, (hour + 1) * 4 + 1, (hour + 1) * 4 + 2]
                return any(
                    sh is not exclude_shift
                    and _is_eligible_for_task(sh.employee, task, allow_sv_fallback=False)
                    and sh.is_free_range(fwd_slots)
                    for sh in day_schedule.shifts
                )

            def has_45m_post_slot_partner(exclude_shift: Optional[Shift] = None) -> bool:
                rem_slots = hour_slots[1:4]
                return any(
                    sh is not exclude_shift
                    and _is_eligible_for_task(sh.employee, task, allow_sv_fallback=(task == "R"))
                    and sh.is_free_range(rem_slots)
                    for sh in day_schedule.shifts
                )

            # Tuple: (allow_sv, no_starve_fr, no_exceed_r, one_slot_ext_only, forbid_isolated_15m)
            if task == "R":
                relax_stages = [
                    (False, True, True, True, True),
                    (False, True, True, False, True),
                    (True, True, True, False, True),
                    (False, False, True, True, True),
                    (False, False, True, False, True),
                    (False, False, False, False, True),
                    (True, False, False, False, True),
                    (False, False, False, False, False),
                    (True, False, False, False, False),
                ]
            elif task == "RM":
                relax_stages = [
                    (False, True, True, True, True),
                    (False, True, True, False, True),
                    (False, False, True, True, True),
                    (False, False, True, False, True),
                    (False, True, False, False, True),
                    (False, False, False, False, True),
                    (False, False, False, False, False),
                ]
            else:
                # GR and FR: prefer 15m attached extension + 45m remainder first, then >=30m attached/split blocks
                relax_stages = [
                    (False, True, True, True, True),
                    (False, True, True, False, True),
                    (False, False, True, True, True),
                    (False, False, True, False, True),
                    (False, True, False, False, True),
                    (False, False, False, False, True),
                    (False, False, False, False, False),
                ]

            for idx, s in enumerate(hour_slots):
                while day_schedule.count_task(s, task) < target:
                    best_run: Optional[Tuple[Shift, List[int]]] = None
                    for allow_sv, no_starve_fr, no_exceed_r, one_slot_ext, no_iso_15m in relax_stages:
                        if one_slot_ext and idx not in (0, 3):
                            continue
                        if one_slot_ext:
                            run_lengths = [1]
                        elif idx == 0:
                            # Only allow 45m (:00-:45) at idx=0 if :45 is already covered or can forward-attach into next hour;
                            # otherwise prefer 30m + 30m over leaving an unattachable 15m orphan at :45!
                            allow_45_at_0 = (
                                day_schedule.count_task(hour_slots[3], task) >= target
                                or can_forward_attach_45()
                                or not no_iso_15m
                            )
                            run_lengths = [4, 3, 2, 1] if allow_45_at_0 else [4, 2, 1]
                        else:
                            # At idx=1 or idx=2, don't stop 1 slot short of :45 if :45 cannot forward-attach into next hour
                            allow_leave_45 = (
                                day_schedule.count_task(hour_slots[3], task) >= target
                                or can_forward_attach_45()
                                or not no_iso_15m
                            )
                            full_rem = 4 - idx
                            if allow_leave_45:
                                run_lengths = list(range(full_rem, 0, -1))
                            else:
                                run_lengths = [r for r in range(full_rem, 0, -1) if idx + r != 3]

                        for run_len in run_lengths:
                            sub_slots = hour_slots[idx : idx + run_len]
                            # Only include slots that still need coverage
                            if any(day_schedule.count_task(x, task) >= target for x in sub_slots):
                                continue
                            cand = _pick_best_candidate(
                                day_schedule=day_schedule,
                                task=task,
                                hour=hour,
                                slots=sub_slots,
                                free_dept_count_fn=free_dept_count,
                                free_eligible_at_slot_fn=free_eligible_at_slot,
                                later_needs=later_needs,
                                allow_sv_fallback=allow_sv,
                                forbid_starve_fr=no_starve_fr,
                                forbid_exceed_r=no_exceed_r,
                                allow_huddle_15m_extension=one_slot_ext,
                                forbid_isolated_15m=no_iso_15m,
                                next_task_target=next_task_tgt,
                            )
                            if cand is not None:
                                # If taking a 15m backward extension at :00, verify someone else can cover :15-:00 (45m)
                                if one_slot_ext and idx == 0 and no_iso_15m and not has_45m_post_slot_partner(cand):
                                    continue
                                # If taking 45m (:00-:45) at :00, verify :45 won't be stranded on nobody
                                if (
                                    not one_slot_ext
                                    and idx == 0
                                    and run_len == 3
                                    and no_iso_15m
                                    and day_schedule.count_task(hour_slots[3], task) < target
                                    and not can_forward_attach_45(cand)
                                ):
                                    continue
                                best_run = (cand, sub_slots)
                                break
                        if best_run is not None:
                            break

                    if best_run is None:
                        actual = day_schedule.count_task(s, task)
                        day_schedule.warnings.append(
                            CoverageWarning(
                                day=day_schedule.day_name,
                                slot=s,
                                task=task,
                                target=target,
                                actual=actual,
                                message=(
                                    f"{day_schedule.day_name} {slot_to_str(s)}: "
                                    f"{task} short ({actual}/{target})"
                                ),
                            )
                        )
                        break

                    cand, sub_slots = best_run
                    for x in sub_slots:
                        cand.assignments[x] = task


def _pick_best_candidate(
    day_schedule: DaySchedule,
    task: str,
    hour: int,
    slots: List[int],
    free_dept_count_fn,
    free_eligible_at_slot_fn,
    later_needs: List[Tuple[str, int]],
    allow_sv_fallback: bool,
    forbid_starve_fr: bool = False,
    forbid_exceed_r: bool = False,
    allow_huddle_15m_extension: bool = False,
    forbid_isolated_15m: bool = False,
    next_task_target: int = 0,
) -> Optional[Shift]:
    """Select the best eligible free employee for `task` across `slots`."""
    candidates = [
        sh
        for sh in day_schedule.shifts
        if _is_eligible_for_task(sh.employee, task, allow_sv_fallback=allow_sv_fallback)
        and sh.is_free_range(slots)
    ]
    if not candidates:
        return None

    hour_start_slot = hour * 4
    full_hour_slots = [hour_start_slot + q for q in range(4)]
    next_hour_start = (hour + 1) * 4
    next_hour_slots = [next_hour_start + q for q in range(4)]

    # For each later task this hour, count how many staff can cover :00 WITHOUT creating an isolated 15m block
    # (either free for >=30m [:00, :15] or already doing that task at :45 of the previous hour).
    def valid_non_iso_00_for_task(t_name: str, exclude_sh: Optional[Shift] = None) -> int:
        return sum(
            1
            for s in day_schedule.shifts
            if s is not exclude_sh
            and _is_eligible_for_task(s.employee, t_name, allow_sv_fallback=False)
            and s.is_free(hour_start_slot)
            and (s.is_free(hour_start_slot + 1) or s.assignments.get(hour_start_slot - 1) == t_name)
        )

    # If store is open next hour, check whether any later task lacks >=30m [:00, :15] free candidates next hour
    # (e.g. Wed 11:00 Huddle where all 3 CAS are in H and only PT staff can bridge 10:00->11:15).
    later_next_30m_free: Dict[str, int] = {}
    later_bridge_pool_this_hour: Dict[str, int] = {}
    if next_task_target > 0 and later_needs:
        for lt, _ in later_needs:
            later_next_30m_free[lt] = sum(
                1
                for s in day_schedule.shifts
                if _is_eligible_for_task(s.employee, lt, allow_sv_fallback=False)
                and s.is_free(next_hour_start)
                and s.is_free(next_hour_start + 1)
            )
            later_bridge_pool_this_hour[lt] = sum(
                1
                for s in day_schedule.shifts
                if _is_eligible_for_task(s.employee, lt, allow_sv_fallback=False)
                and s.is_free_range(full_hour_slots)
                and s.is_free(next_hour_start)
            )

    # Check if next hour lacks >=30m [:00, :15] candidates for `task` (e.g. 11:00 Huddle on Mon-Wed),
    # in which case this hour should pick someone free at next_hour_start so they can extend 15m (:00-:15)!
    next_hour_30m_free = (
        sum(
            1
            for s in day_schedule.shifts
            if _is_eligible_for_task(s.employee, task, allow_sv_fallback=False)
            and s.is_free(next_hour_start)
            and s.is_free(next_hour_start + 1)
        )
        if next_task_target > 0
        else 999
    )
    free_rm_full_next = (
        sum(
            1
            for sh in day_schedule.shifts
            if _is_eligible_for_task(sh.employee, "RM", allow_sv_fallback=False)
            and sh.is_free_range(next_hour_slots)
        )
        if (task == "RM" and next_task_target > 0)
        else 999
    )

    # Total Register slots assigned today to CAS SA vs PT SA so the two groups split R equally
    cas_r_total = sum(
        _task_slots_so_far(s, "R")
        for s in day_schedule.shifts
        if s.employee.is_casual and _is_primary_register_pool(s.employee)
    )
    pt_r_total = sum(
        _task_slots_so_far(s, "R")
        for s in day_schedule.shifts
        if not s.employee.is_casual and _is_primary_register_pool(s.employee)
    )

    scored: List[Tuple[Tuple, Shift]] = []
    for sh in candidates:
        emp = sh.employee
        prev_tasks = _prev_hour_tasks(sh, hour)
        did_same_prev = task in prev_tasks
        did_any_cs_prev = any(t in CS_TASKS for t in prev_tasks)

        prev_adj_task, prev_adj_len = _trailing_task_run_before(sh, slots[0])
        continues_short_same = prev_adj_task == task and 0 < prev_adj_len < 3
        continues_short_other_later = (
            prev_adj_task is not None
            and prev_adj_task != task
            and 0 < prev_adj_len < 3
            and any(lt == prev_adj_task for lt, _ in later_needs)
        )
        # Protect later tasks at :00 so an earlier task doesn't take the last person capable of covering
        # `lt` at :00 without an isolated 15m sliver (either >=30m free [:00,:15] or `lt`'s :45 incumbent),
        # AND if `lt` in `hour + 1` has 0 >=30m [:00,:15] candidates (e.g. Wed 11:00 Huddle), don't let `RM`/`R`
        # in `hour` consume ALL `lt`-eligible people who are free across `full_hour_slots + [next_hour_start]`!
        bridges_later_task_at_00 = False
        if later_needs:
            for lt, lt_tgt in later_needs:
                if _is_eligible_for_task(emp, lt, allow_sv_fallback=False):
                    if sh.is_free(hour_start_slot) and valid_non_iso_00_for_task(lt, exclude_sh=sh) < lt_tgt:
                        bridges_later_task_at_00 = True
                        break
                    if (
                        next_task_target > 0
                        and later_next_30m_free.get(lt, 999) == 0
                        and sh.is_free_range(full_hour_slots)
                        and sh.is_free(next_hour_start)
                        and later_bridge_pool_this_hour.get(lt, 999) <= 1
                    ):
                        bridges_later_task_at_00 = True
                        break

        # Disallow isolated 15-min slivers across ALL CS tasks (RM, R, GR, FR)
        if (forbid_isolated_15m or allow_huddle_15m_extension) and len(slots) == 1:
            s0 = slots[0]
            attaches_back = sh.assignments.get(s0 - 1) == task
            attaches_fwd = sh.assignments.get(s0 + 1) == task or (
                s0 == hour * 4 + 3
                and next_task_target > 0
                and sh.is_free_range([s0 + 1, s0 + 2, s0 + 3])
            )
            if allow_huddle_15m_extension:
                # 1-slot extension stage specifically attaches backward at :00 or forward at :45
                if s0 == hour * 4 and not attaches_back:
                    continue
                if s0 == hour * 4 + 3 and not (attaches_back or attaches_fwd):
                    continue
            elif forbid_isolated_15m and not (attaches_back or attaches_fwd):
                continue

        # Protect later tasks this hour (GR / FR) and anyone bridging/continuing a later task across :00
        starves_fr = 1 if (continues_short_other_later or bridges_later_task_at_00) else 0
        if not starves_fr and later_needs:
            later_tasks = tuple(t for t, _ in later_needs)
            later_total = sum(tgt for _, tgt in later_needs)
            for later_task, later_tgt in later_needs:
                if _is_eligible_for_task(emp, later_task, allow_sv_fallback=False) and any(
                    free_eligible_at_slot_fn((later_task,), x) <= later_tgt for x in slots
                ):
                    starves_fr = 1
                    break
            if (
                not starves_fr
                and len(later_tasks) > 1
                and any(_is_eligible_for_task(emp, t, allow_sv_fallback=False) for t in later_tasks)
                and any(free_eligible_at_slot_fn(later_tasks, x) <= later_total for x in slots)
            ):
                starves_fr = 1
        if forbid_starve_fr and starves_fr:
            continue

        task_load = _task_slots_so_far(sh, task)
        total_cs = _cs_slots_so_far(sh)
        dept_scarcity = 0 if emp.is_casual else (1 if free_dept_count_fn(emp.dept_upper, slots) <= 1 else 0)

        max_consec_allowed = 5 if (allow_huddle_15m_extension or continues_short_same) else 4
        continue_bonus = 0 if continues_short_same else 1

        # Only treat `did_same_prev` as back-to-back consecutive when `slots` actually starts at `:00`
        # (touching the previous hour) or `_would_exceed_consecutive_slots` detects true contiguity.
        touches_prev_hour_same = slots[0] == hour_start_slot and sh.assignments.get(hour_start_slot - 1) == task

        # When filling a mid-hour sub-block (slots[0] > hour_start_slot, e.g. :15-:00 after Huddle/10-break),
        # prefer someone who was actually busy at slots[0]-1 rather than carving a 15m hole at :00 on a free person!
        leaves_15m_hole_at_00 = (
            1
            if (slots[0] == hour_start_slot + 1 and sh.is_free(hour_start_slot))
            else 0
        )

        if task == "R":
            # Register rules:
            # 1. Avoid > 1 hour (4 slots) of R consecutively, or up to 5 slots (1h15m) when attaching a 15-min break/huddle edge
            exceeds_1h_r = (
                1
                if (
                    _would_exceed_consecutive_slots(sh, "R", slots, max_slots=max_consec_allowed)
                    or (touches_prev_hour_same and not (allow_huddle_15m_extension or continues_short_same))
                )
                else 0
            )
            if forbid_exceed_r and exceeds_1h_r:
                continue

            # 2. Equal priority between Casual (Grade SA) and Part-Time (Grade SA) -> tier 0
            #    Fallback to FT SA / MSA -> tier 1, SV last resort -> tier 2
            if _is_primary_register_pool(emp):
                tier = 0
            elif emp.grade_upper == SV_GRADE:
                tier = 2
            else:
                tier = 1

            # 3. Continue any <45m forward link first, avoid stranding a :00 15m hole, then balance R load
            group_r_load = cas_r_total if emp.is_casual else (pt_r_total if tier == 0 else 0)
            sc = (
                exceeds_1h_r,
                starves_fr,
                continue_bonus,
                leaves_15m_hole_at_00,
                tier,
                task_load,
                group_r_load,
                sh.end_slot,
                dept_scarcity,
                emp.emp_id,
            )
        elif task == "RM":
            # RM rules:
            # 1. Rotate evenly across all eligible staff (PT MSA, FT MSA, SV) by `task_load` (RM slots today)
            # 2. Avoid > 1 hour (4 slots) of consecutive RM (or 5 slots = 1h15m when attaching a 15-min break/huddle edge)
            # 3. Look 1 hour ahead: if only 1 person is free for the full next hour, save them for next hour
            exceeds_1h_rm = (
                1
                if (
                    _would_exceed_consecutive_slots(sh, "RM", slots, max_slots=max_consec_allowed)
                    or (touches_prev_hour_same and not (allow_huddle_15m_extension or continues_short_same))
                )
                else 0
            )
            if forbid_exceed_r and exceeds_1h_rm:
                continue

            free_full_next = sh.is_free_range(next_hour_slots) if next_task_target > 0 else False
            starves_next_rm = 1 if (next_task_target > 0 and free_full_next and free_rm_full_next <= next_task_target) else 0
            busy_next_pref = 0 if not free_full_next else 1

            sc = (
                exceeds_1h_rm,
                starves_fr,
                continue_bonus,
                starves_next_rm,
                task_load,
                busy_next_pref,
                total_cs,
                sh.end_slot,
                dept_scarcity,
                emp.emp_id,
            )
        else:
            # GR and FR rules: CAS prioritized first (tier 0), regular eligible PT/FT (tier 1),
            # keeping blocks attached (45m-75m) rather than scattering 15m slivers.
            exceeds_5_slots = 1 if _would_exceed_consecutive_slots(sh, task, slots, max_slots=max_consec_allowed) else 0
            if forbid_exceed_r and exceeds_5_slots:
                continue

            tier = 0 if emp.is_casual else 1
            if allow_huddle_15m_extension or continues_short_same:
                repeat_penalty = 0
                consec_cs_penalty = 0
            elif emp.is_casual:
                repeat_penalty = 1 if did_same_prev else 0
                consec_cs_penalty = 0
            else:
                repeat_penalty = 10 if did_same_prev else 0
                consec_cs_penalty = 2 if did_any_cs_prev else 0

            # If next hour has < next_task_target people free for [:00, :15] (e.g. 11:00 Huddle),
            # prefer picking someone this hour who IS free at next_hour_start so they can extend 15m (:00-:15),
            # and among two same-tier candidates, gently prefer someone whose break starts at :15 next hour!
            needs_next_bridge = next_task_target > 0 and next_hour_30m_free < next_task_target
            can_bridge_next = 0 if (not needs_next_bridge or sh.is_free(next_hour_start)) else 1
            goes_on_break_at_next_15 = (
                0
                if (next_task_target > 0 and sh.is_free(next_hour_start) and not sh.is_free(next_hour_start + 1))
                else 1
            )

            sc = (
                starves_fr,
                continue_bonus,
                leaves_15m_hole_at_00,
                can_bridge_next,
                tier,
                repeat_penalty,
                consec_cs_penalty,
                goes_on_break_at_next_15,
                total_cs,
                task_load,
                dept_scarcity,
                sh.end_slot,
                emp.first_name.lower(),
            )
        scored.append((sc, sh))

    if not scored:
        return None
    return min(scored, key=lambda pair: pair[0])[1]


def fill_departments(day_schedule: DaySchedule) -> None:
    """Fill remaining working slots with home dept for non-CAS staff; 'CAS' (white) for casual staff."""
    for sh in day_schedule.shifts:
        dept = "CAS" if sh.employee.is_casual else sh.employee.dept_upper
        for s in sh.working_slots:
            if s not in sh.assignments:
                sh.assignments[s] = dept


def schedule_day(day_schedule: DaySchedule, day_config: DayConfig) -> DaySchedule:
    """Run the full 4-stage zoning pipeline for a single day."""
    # Reset any previous assignments/warnings
    day_schedule.warnings.clear()
    for sh in day_schedule.shifts:
        sh.assignments.clear()

    # Clip shifts to the day's zoning end (e.g. Fri-Sun staff leave at 20:00 after a 19:00 close)
    if day_config.zoning_end_hour is not None:
        cutoff = day_config.zoning_end_hour * 4
        for sh in day_schedule.shifts:
            sh.end_slot = min(sh.end_slot, cutoff)
        day_schedule.shifts = [sh for sh in day_schedule.shifts if sh.end_slot > sh.start_slot]

    schedule_huddle(day_schedule)
    schedule_breaks(day_schedule, day_config)
    schedule_ad(day_schedule, day_config)
    schedule_customer_service(day_schedule, day_config)
    fill_departments(day_schedule)
    return day_schedule


def schedule_week(
    roster: WeekRoster,
    day_configs: Optional[Dict[str, DayConfig]] = None,
) -> WeekRoster:
    """Run the zoning pipeline across all 7 days (Mon..Sun)."""
    configs = day_configs if day_configs is not None else default_day_configs()
    for day_name in DAYS:
        if day_name in roster.days and day_name in configs:
            schedule_day(roster.days[day_name], configs[day_name])
    return roster

