"""Automated test suite for CHT Roster Zoning Generator."""
from __future__ import annotations

from pathlib import Path
from typing import Optional

import openpyxl
import pytest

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
from exporter import export_roster_workbook
from models import DaySchedule, Employee, Shift, parse_shift_string, time_to_slot
from parser import parse_roster_workbook
from scheduler import _is_primary_register_pool, _is_rm_eligible, schedule_breaks, schedule_day, schedule_week

WEEK51_PATH = Path("/Users/duckie/Downloads/CHT DEC Week 51Roster.xlsx")


def _max_consecutive_task_slots(shift: Shift, task: str) -> int:
    slots = sorted(s for s, t in shift.assignments.items() if t == task)
    if not slots:
        return 0
    best = cur = 1
    for a, b in zip(slots, slots[1:]):
        if b == a + 1:
            cur += 1
            best = max(best, cur)
        else:
            cur = 1
    return best


def _min_consecutive_task_slots(shift: Shift, task: str) -> Optional[int]:
    slots = sorted(s for s, t in shift.assignments.items() if t == task)
    if not slots:
        return None
    runs = []
    cur = 1
    for a, b in zip(slots, slots[1:]):
        if b == a + 1:
            cur += 1
        else:
            runs.append(cur)
            cur = 1
    runs.append(cur)
    return min(runs)


def test_parse_shift_string():
    assert parse_shift_string("08:30a - 04:30p") == (time_to_slot(8, 30), time_to_slot(16, 30))
    assert parse_shift_string("02:00p - 10:00p") == (time_to_slot(14, 0), time_to_slot(22, 0))
    assert parse_shift_string("12:00p - 08:00p") == (time_to_slot(12, 0), time_to_slot(20, 0))
    assert parse_shift_string("") is None


def test_break_rules_info_sheet():
    cfg = default_day_configs()["Mon"]
    test_cases = [
        (3.5, 0, 0),   # < 4h
        (4.5, 0, 1),   # 4 to 5h: 1 x 10
        (5.0, 0, 1),   # 5h: 1 x 10
        (6.5, 3, 0),   # >5 to <7h: 1 x 40 (3 slots)
        (8.0, 3, 1),   # 7 to <10h: 1 x 40 + 1 x 10
        (9.0, 3, 1),   # 9h: 1 x 40 + 1 x 10
        (10.0, 6, 0),  # 10+h: 2 x 40 (6 slots)
    ]
    for idx, (hrs, expected_40_slots, expected_10_slots) in enumerate(test_cases):
        emp = Employee(
            emp_id=100 + idx,
            first_name=f"Emp{idx}",
            last_name="Test",
            department="L",
            contract_type="FT",
            grade="SA",
        )
        start = time_to_slot(9, 0)
        end = start + int(hrs * 4)
        ds = DaySchedule(day_name="Mon", date_label="Mon", shifts=[Shift(emp, start, end)])
        schedule_breaks(ds, cfg)
        vals = list(ds.shifts[0].assignments.values())
        assert vals.count("40") == expected_40_slots, f"Failed 40-min break for {hrs}h shift"
        assert vals.count("10") == expected_10_slots, f"Failed 10-min break for {hrs}h shift"


def test_register_equal_cas_pt_sa_and_max_1h_consecutive():
    """Register is split equally among CAS SA and PT SA and avoids >1h (4 slots) consecutively."""
    cfg = DayConfig(
        open_hour=10,
        close_hour=14,
        register_targets={10: 1, 11: 1, 12: 1, 13: 1},
        fr_targets={10: 0, 11: 0, 12: 0, 13: 0},
        gr_targets={10: 0, 11: 0, 12: 0, 13: 0},
        ad_hours=[],
    )
    cas1 = Employee(1, "CasOne", "T", "CAS", "CAS", "SA")
    cas2 = Employee(2, "CasTwo", "T", "CAS", "CAS", "SA")
    pt1 = Employee(3, "PtOne", "T", "HW", "PT", "SA")
    pt2 = Employee(4, "PtTwo", "T", "STAT", "PT", "SA")
    ft1 = Employee(5, "FtFallback", "T", "L", "FT", "SA")

    # 3.75h shift -> 0 breaks, pure 4-hour trading window test (10:00..13:45 = 3.75h? Use 10:00..14:00 = 4.0h -> 1x10 break, or 10:00..13:45)
    # Using two overlapping pairs of 3.5h shifts so no breaks interfere:
    shifts = [
        Shift(cas1, time_to_slot(10, 0), time_to_slot(13, 30)),
        Shift(pt1, time_to_slot(10, 0), time_to_slot(13, 30)),
        Shift(cas2, time_to_slot(10, 30), time_to_slot(14, 0)),
        Shift(pt2, time_to_slot(10, 30), time_to_slot(14, 0)),
        Shift(ft1, time_to_slot(10, 0), time_to_slot(13, 30)),
    ]
    ds = DaySchedule(day_name="Thu", date_label="Thu", shifts=shifts)
    schedule_day(ds, cfg)

    cas_r = sum(1 for sh in shifts if sh.employee.is_casual for v in sh.assignments.values() if v == "R")
    pt_r = sum(1 for sh in shifts if sh.employee.is_part_time for v in sh.assignments.values() if v == "R")
    ft_r = sum(1 for sh in shifts if sh.employee.is_full_time for v in sh.assignments.values() if v == "R")

    assert cas_r == 8, f"Expected 2.0h (8 slots) of R for CAS SA, got {cas_r}"
    assert pt_r == 8, f"Expected 2.0h (8 slots) of R for PT SA, got {pt_r}"
    assert ft_r == 0, f"FT SA should not be used when CAS/PT SA are available, got {ft_r}"
    for sh in shifts:
        assert _max_consecutive_task_slots(sh, "R") <= 4


def test_rm_eligibility_and_even_rotation():
    """RM is assigned 1/hr only to PT MSA, FT MSA, and SV (never CAS, PT SA, FT SA, or SM/ASM/ADMIN)."""
    cfg = DayConfig(
        open_hour=10,
        close_hour=13,
        register_targets={10: 0, 11: 0, 12: 0},
        fr_targets={10: 0, 11: 0, 12: 0},
        gr_targets={10: 0, 11: 0, 12: 0},
        rm_targets={10: 1, 11: 1, 12: 1},
        ad_hours=[],
    )
    cas_sa = Employee(1, "CasSa", "T", "CAS", "CAS", "SA")
    pt_sa = Employee(2, "PtSa", "T", "HW", "PT", "SA")
    ft_sa = Employee(3, "FtSa", "T", "STO", "FT", "SA")
    sm_ft = Employee(4, "StoreMgr", "T", "SM", "FT", "SM")
    pt_msa = Employee(5, "PtMsa", "T", "FAB", "PT", "MSA")
    ft_msa = Employee(6, "FtMsa", "T", "M", "FT", "MSA")
    ft_sv = Employee(7, "FtSv", "T", "L", "FT", "SV")

    # 3.0h shifts -> 0 breaks
    shifts = [
        Shift(emp, time_to_slot(10, 0), time_to_slot(13, 0))
        for emp in (cas_sa, pt_sa, ft_sa, sm_ft, pt_msa, ft_msa, ft_sv)
    ]
    ds = DaySchedule(day_name="Thu", date_label="Thu", shifts=shifts)
    schedule_day(ds, cfg)

    rm_by_name = {
        sh.employee.first_name: sum(1 for v in sh.assignments.values() if v == "RM")
        for sh in shifts
    }
    assert rm_by_name["CasSa"] == 0
    assert rm_by_name["PtSa"] == 0
    assert rm_by_name["FtSa"] == 0
    assert rm_by_name["StoreMgr"] == 0
    assert rm_by_name["PtMsa"] == 4
    assert rm_by_name["FtMsa"] == 4
    assert rm_by_name["FtSv"] == 4


def test_huddle_rules_and_15min_cs_extension():
    """Verify Huddle ('H') timing rules, ADMIN exclusion, and 15-min CS extension + 45-min post-Huddle handoff."""
    cfg = DayConfig(
        open_hour=11,
        close_hour=15,
        register_targets={11: 1, 12: 1, 13: 0, 14: 0},
        fr_targets={11: 0, 12: 0, 13: 0, 14: 0},
        gr_targets={11: 0, 12: 0, 13: 0, 14: 0},
        rm_targets={11: 0, 12: 0, 13: 0, 14: 0},
        ad_hours=[14],
    )
    morning_cas = Employee(1, "MorningCas", "T", "CAS", "CAS", "SA")
    admin_emp = Employee(2, "AdminEmp", "T", "ADMIN", "PT", "SA")
    open_10 = Employee(3, "Open10", "T", "L", "FT", "SA")
    start_11 = Employee(4, "Start11Pt", "T", "HW", "PT", "SA")
    start_13 = Employee(5, "Start13Sm", "T", "SM", "FT", "SM")
    start_14_hb = Employee(6, "Start14Hb", "T", "HB", "PT", "SA")
    start_15 = Employee(7, "Start15Late", "T", "F", "PT", "SA")

    # Use <4h shifts where we want 0 breaks so we isolate the exact 11:00->12:00 Huddle R handoff
    shifts = [
        Shift(morning_cas, time_to_slot(9, 15), time_to_slot(13, 0)),   # 3.75h -> H at 09:15, R 11:00-12:15 (5 slots)
        Shift(admin_emp, time_to_slot(8, 30), time_to_slot(12, 0)),     # ADMIN -> no H
        Shift(open_10, time_to_slot(10, 0), time_to_slot(11, 0)),       # 10:00 -> no H
        Shift(start_11, time_to_slot(11, 15), time_to_slot(15, 0)),     # 11:15 -> H at 12:00, R 12:15-13:00 (3 slots)
        Shift(start_13, time_to_slot(13, 0), time_to_slot(16, 30)),     # 13:00 -> H at 14:00
        Shift(start_14_hb, time_to_slot(14, 0), time_to_slot(17, 30)),  # 14:00 HB -> H at 14:00, AD shifts to 14:15
        Shift(start_15, time_to_slot(15, 0), time_to_slot(18, 30)),     # 15:00 (>2pm) -> no H
    ]
    ds = DaySchedule(day_name="Thu", date_label="Thu", shifts=shifts)
    schedule_day(ds, cfg)

    by_name = {sh.employee.first_name: sh for sh in ds.shifts}
    assert by_name["MorningCas"].assignments[time_to_slot(9, 15)] == "H"
    assert "H" not in by_name["AdminEmp"].assignments.values()
    assert "H" not in by_name["Open10"].assignments.values()
    assert by_name["Start11Pt"].assignments[time_to_slot(12, 0)] == "H"
    assert by_name["Start13Sm"].assignments[time_to_slot(14, 0)] == "H"
    assert by_name["Start14Hb"].assignments[time_to_slot(14, 0)] == "H"
    assert by_name["Start14Hb"].assignments[time_to_slot(14, 15)] == "AD"
    assert "H" not in by_name["Start15Late"].assignments.values()

    # Verify 15-min R extension across 12:00-12:15 Huddle + 45-min post-Huddle handoff (12:15-13:00)
    assert ds.warnings == []
    for s in range(time_to_slot(11, 0), time_to_slot(12, 15)):
        assert by_name["MorningCas"].assignments[s] == "R"
    for s in range(time_to_slot(12, 15), time_to_slot(13, 0)):
        assert by_name["Start11Pt"].assignments[s] == "R"


def test_sanitized_template_no_pii_and_two_sheet_export(tmp_path: Path):
    """Ensure templates/cht_template.xlsx has no leftover employee PII and exports cleanly from a 2-sheet input."""
    from exporter import TEMPLATE_PATH

    tpl_wb = openpyxl.load_workbook(TEMPLATE_PATH, data_only=False)
    ws_pr = tpl_wb["paste report"]
    ws_tm = tpl_wb["Team"]
    # Rows 9+ of paste report and rows 4+ of Team must be completely empty in the committed template
    for r in range(9, ws_pr.max_row + 1):
        assert all(ws_pr.cell(r, c).value in (None, "") for c in range(1, 12)), f"PII in template paste report row {r}"
    for r in range(4, ws_tm.max_row + 1):
        assert all(ws_tm.cell(r, c).value in (None, "") for c in range(1, 8)), f"PII in template Team row {r}"
    tpl_wb.close()

    # Build a synthetic 2-sheet input workbook (only 'paste report' and 'Team') and verify full export
    in_wb = openpyxl.Workbook()
    pr = in_wb.active
    pr.title = "paste report"
    pr.append(
        [
            "Employee Id",
            "First Name",
            "Last Name",
            "Employee Status",
            "Schedule          Mon Jan 05",
            "Schedule          Tue Jan 06",
            "Schedule          Wed Jan 07",
            "Schedule          Thu Jan 08",
            "Schedule          Fri Jan 09",
            "Schedule          Sat Jan 10",
            "Schedule          Sun Jan 11",
        ]
    )
    pr.append([9001, "Alice", "Test", "Active", "08:30a - 04:30p", "", "", "", "", "", ""])
    pr.append([9002, "Bob", "Test", "Active", "10:00a - 06:00p", "", "", "", "", "", ""])

    tm = in_wb.create_sheet("Team")
    tm.append(["", "Employee Id", "First Name", "Last Name", "Department", "Contract type", "Grade"])
    tm.append(["", 9001, "Alice", "Test", "HB", "FT", "SV"])
    tm.append(["", 9002, "Bob", "Test", "CAS", "CAS", "SA"])

    in_xlsx = tmp_path / "synthetic_input.xlsx"
    in_wb.save(in_xlsx)
    in_wb.close()

    roster = parse_roster_workbook(in_xlsx)
    schedule_week(roster)
    out_xlsx = tmp_path / "synthetic_zoned.xlsx"
    export_roster_workbook(roster, out_xlsx, source_path=in_xlsx)
    assert out_xlsx.exists()

    out_wb = openpyxl.load_workbook(out_xlsx, data_only=False)
    for expected in ["paste report", "Info", "Team", "Weekly", *DAYS, "MH control"]:
        assert expected in out_wb.sheetnames
    out_wb.close()

    # Verify PT MSA and FT MSA are excluded from GR even when no other PT/CAS is free
    gr_shifts = [
        Shift(Employee(201, "PtMsa", "T", "M", "PT", "MSA"), time_to_slot(10, 0), time_to_slot(14, 0)),
        Shift(Employee(202, "FtMsa", "T", "L", "FT", "MSA"), time_to_slot(10, 0), time_to_slot(14, 0)),
        Shift(Employee(203, "PtSa", "T", "HB", "PT", "SA"), time_to_slot(10, 0), time_to_slot(14, 0)),
    ]
    gr_cfg = DayConfig(
        open_hour=10,
        close_hour=14,
        register_targets={},
        fr_targets={},
        gr_targets={10: 1, 11: 1, 12: 1, 13: 1},
        rm_targets={},
        ad_hours=[],
    )
    gr_ds = DaySchedule(day_name="Mon", date_label="Mon", shifts=gr_shifts)
    schedule_day(gr_ds, gr_cfg)
    by_name = {sh.employee.first_name: sh for sh in gr_ds.shifts}
    assert "GR" not in by_name["PtMsa"].assignments.values()
    assert "GR" not in by_name["FtMsa"].assignments.values()
    assert "GR" in by_name["PtSa"].assignments.values()

    # Also verify Mon-Wed 11:00 AM Huddle rule (10:00-11:00 starters join 11:00 AM huddle)
    mon_shifts = [
        Shift(Employee(11, "Mon830", "T", "L", "FT", "SA"), time_to_slot(8, 30), time_to_slot(12, 0)),
        Shift(Employee(12, "Mon1000", "T", "CAS", "CAS", "SA"), time_to_slot(10, 0), time_to_slot(13, 30)),
        Shift(Employee(13, "Mon1100", "T", "HB", "PT", "SA"), time_to_slot(11, 0), time_to_slot(14, 30)),
    ]
    mon_cfg = DayConfig(open_hour=10, close_hour=13, ad_hours=[11])
    mon_ds = DaySchedule(day_name="Mon", date_label="Mon", shifts=mon_shifts)
    schedule_day(mon_ds, mon_cfg)
    mon_by_name = {sh.employee.first_name: sh for sh in mon_ds.shifts}
    assert mon_by_name["Mon830"].assignments[time_to_slot(8, 30)] == "H"
    assert mon_by_name["Mon1000"].assignments[time_to_slot(11, 0)] == "H"
    assert mon_by_name["Mon1100"].assignments[time_to_slot(11, 0)] == "H"
    assert mon_by_name["Mon1100"].assignments[time_to_slot(11, 15)] == "AD"


@pytest.mark.skipif(not WEEK51_PATH.exists(), reason="Week 51 sample Excel not found")
def test_week51_full_constraints_and_export(tmp_path: Path):
    configs = default_day_configs()
    roster = parse_roster_workbook(WEEK51_PATH)

    assert len(roster.employees) >= 45
    assert set(roster.days.keys()) == set(DAYS)

    schedule_week(roster, configs)

    for day_name in DAYS:
        ds = roster.days[day_name]
        cfg = configs[day_name]
        assert len(ds.shifts) > 0, f"No shifts parsed for {day_name}"

        # 40-min break (first one) starts between 2:00 and 3:30 after shift start, and breaks are spread out
        from collections import Counter

        on_40 = Counter()
        for sh in ds.shifts:
            b40 = sorted(s for s, t in sh.assignments.items() if t == "40")
            on_40.update(b40)
            if b40 and sh.duration_slots >= 7 * 4 - 8:  # normal-length shifts
                offset = b40[0] - sh.start_slot
                assert 8 <= offset <= 14, (
                    f"{sh.employee.first_name} {day_name}: 40-min break starts {offset / 4}h after shift start"
                )
        assert max(on_40.values(), default=0) <= 4, f"Too many concurrent 40-min breaks on {day_name}"

        # Fri-Sun: zoning ends at 20:00 (store closes 19:00, staff leave 20:00)
        if day_name in ("Fri", "Sat", "Sun"):
            assert cfg.zoning_end_hour == 20
            assert all(sh.end_slot <= 20 * 4 for sh in ds.shifts)
            assert all(s < 20 * 4 for sh in ds.shifts for s in sh.assignments)

        for sh in ds.shifts:
            emp = sh.employee
            for slot, task in sh.assignments.items():
                assert sh.is_working(slot), f"Assigned outside shift for {emp.first_name} on {day_name}"

                # Rule 1: CAS staff are never assigned to a floor department (idle slots show 'CAS')
                if emp.is_casual:
                    assert task in {"R", "FR", "GR", "40", "10", "H", "CAS"}, (
                        f"CAS {emp.first_name} got non-CS/break task {task!r} on {day_name}"
                    )

                # Rule 2: FR only from M, L, ACC, or CAS (and never excluded/SV)
                if task == "FR":
                    assert emp.grade_upper not in EXCLUDED_CS_GRADES
                    assert emp.dept_upper not in EXCLUDED_CS_DEPTS
                    assert emp.grade_upper != SV_GRADE
                    assert emp.is_casual or emp.dept_upper in FR_ELIGIBLE_DEPTS

                # Rule 3: GR only from PT (excluding MSA) or CAS (and never FT, MSA PT/FT, SV, SM, ASM, ADMIN)
                if task == "GR":
                    assert emp.grade_upper not in EXCLUDED_CS_GRADES
                    assert emp.dept_upper not in EXCLUDED_CS_DEPTS
                    assert emp.grade_upper != SV_GRADE
                    assert not (emp.grade_upper == "MSA" and (emp.is_part_time or emp.is_full_time)), (
                        f"PT/FT MSA {emp.first_name} ({emp.contract_upper}/{emp.grade_upper}) got GR on {day_name}"
                    )
                    assert emp.is_casual or emp.contract_upper in GR_ELIGIBLE_CONTRACTS

                # Rule 4: R never assigned to SM, ASM, or ADMIN
                if task == "R":
                    assert emp.grade_upper not in EXCLUDED_CS_GRADES
                    assert emp.dept_upper not in EXCLUDED_CS_DEPTS

                # Rule 5: AD only assigned to HB staff
                if task == "AD":
                    assert emp.dept_upper in AD_ELIGIBLE_DEPTS

                # Rule 5b: RM only assigned to PT with MSA role, FT with MSA role, or SV (excluding SM/ASM/ADMIN)
                if task == "RM":
                    assert not emp.is_casual
                    assert emp.grade_upper not in EXCLUDED_CS_GRADES
                    assert emp.dept_upper not in EXCLUDED_CS_DEPTS
                    assert (
                        (emp.grade_upper == "MSA" and (emp.is_part_time or emp.is_full_time))
                        or emp.grade_upper == SV_GRADE
                    ), f"Ineligible employee {emp.first_name} ({emp.contract_upper}/{emp.grade_upper}) got RM on {day_name}"

            # Rule 1b: Huddle ('H') timing (Mon-Wed: 11:00 AM incl. 10am starters; Thu-Sun: 12:00 PM & 2:00 PM, skip 10am)
            h_slots = [s for s, t in sh.assignments.items() if t == "H"]
            if emp.dept_upper == "ADMIN" or sh.start_slot > time_to_slot(14, 0):
                assert h_slots == [], f"Unexpected Huddle for {emp.first_name} on {day_name}: {h_slots}"
            elif sh.start_slot < time_to_slot(10, 0):
                assert h_slots == [sh.start_slot], f"Expected morning H at start for {emp.first_name} on {day_name}"
            elif day_name in ("Mon", "Tue", "Wed"):
                if time_to_slot(10, 0) <= sh.start_slot <= time_to_slot(11, 0):
                    assert h_slots == [time_to_slot(11, 0)], f"Expected 11:00 H for {emp.first_name} on {day_name}"
                elif time_to_slot(11, 15) <= sh.start_slot <= time_to_slot(14, 0):
                    assert h_slots == [time_to_slot(14, 0)], f"Expected 14:00 H for {emp.first_name} on {day_name}"
            else:
                if sh.start_slot == time_to_slot(10, 0):
                    assert h_slots == [], f"Expected 10:00 starter {emp.first_name} to skip H on {day_name}"
                elif time_to_slot(10, 15) <= sh.start_slot <= time_to_slot(12, 0):
                    assert h_slots == [time_to_slot(12, 0)], f"Expected 12:00 H for {emp.first_name} on {day_name}"
                elif time_to_slot(12, 15) <= sh.start_slot <= time_to_slot(14, 0):
                    assert h_slots == [time_to_slot(14, 0)], f"Expected 14:00 H for {emp.first_name} on {day_name}"

            # Rule 6: No employee exceeds 1 consecutive hour (4 slots) of R, or 5 slots (1h15m) if bridging a Huddle
            max_consec_r = _max_consecutive_task_slots(sh, "R")
            assert max_consec_r <= 5, (
                f"{emp.first_name} on {day_name} assigned {max_consec_r} consecutive R slots (> 1h15m)"
            )
            # Rule 6b: No isolated 15-minute (1-slot) blocks on ANY customer service / floor task (RM, R, GR, FR)
            for cs_task in ("RM", "R", "GR", "FR"):
                min_consec_cs = _min_consecutive_task_slots(sh, cs_task)
                if min_consec_cs is not None:
                    assert min_consec_cs >= 2, (
                        f"{emp.first_name} on {day_name} assigned an isolated 15-min {cs_task} block"
                    )

        # Rule 7: Register is shared equally per head between CAS SA and PT SA on every day
        r_hrs = {"CAS": [], "PT": []}
        for sh in ds.shifts:
            if _is_primary_register_pool(sh.employee):
                hrs = sum(1 for v in sh.assignments.values() if v == "R") / 4.0
                r_hrs["CAS" if sh.employee.is_casual else "PT"].append(hrs)
        if r_hrs["CAS"] and r_hrs["PT"]:
            cas_avg = sum(r_hrs["CAS"]) / len(r_hrs["CAS"])
            pt_avg = sum(r_hrs["PT"]) / len(r_hrs["PT"])
            assert abs(cas_avg - pt_avg) <= 1.0, (
                f"Imbalanced R per head on {day_name}: CAS SA avg={cas_avg:.2f}h vs PT SA avg={pt_avg:.2f}h"
            )
        # R, FR, and GR have zero shortfalls on Week 51; RM warnings only occur when 0 MSA/SV staff are rostered (Sat 18:00)
        for w in ds.warnings:
            if w.task == "RM":
                rm_rostered = sum(1 for sh in ds.shifts if _is_rm_eligible(sh.employee) and sh.is_working(w.slot))
                assert rm_rostered == 0, f"Unexpected RM shortfall when {rm_rostered} MSA/SV rostered: {w}"
            else:
                assert w.task == "AD", f"Unexpected CS shortfall warning on {day_name}: {w}"

        # Verify all trading-hour R, FR, GR targets are met (or explicitly warned)
        warned_keys = {(w.slot, w.task) for w in ds.warnings}
        for h in cfg.trading_hours:
            for q in range(4):
                s = h * 4 + q
                for task, tgt in [
                    ("R", cfg.register_targets.get(h, 0)),
                    ("FR", cfg.fr_targets.get(h, 0)),
                    ("GR", cfg.gr_targets.get(h, 0)),
                    ("RM", cfg.rm_targets.get(h, 0)),
                ]:
                    actual = ds.count_task(s, task)
                    if actual < tgt:
                        assert (s, task) in warned_keys, (
                            f"Unwarned shortfall on {day_name} slot {s} {task}: {actual}/{tgt}"
                        )

    # Export and verify Excel output structure, template fidelity, and live formulas
    out_xlsx = tmp_path / "week51_zoned.xlsx"
    export_roster_workbook(roster, out_xlsx, source_path=WEEK51_PATH)
    assert out_xlsx.exists()

    wb = openpyxl.load_workbook(out_xlsx, data_only=False)
    for expected_sheet in ["paste report", "Info", "Team", "Weekly", *DAYS, "MH control"]:
        assert expected_sheet in wb.sheetnames

    # Verify Weekly row 7 SUM covers rows 11..99
    ws_weekly = wb["Weekly"]
    assert ws_weekly["J7"].value == "=SUM(J11:J99)"

    # Verify Mon sheet preserves exact Week 51 template legend, hidden cols/rows, and formulas
    ws_mon = wb["Mon"]
    assert ws_mon["S2"].value == "Place by the following priority ->"
    assert ws_mon.column_dimensions["B"].hidden is True
    assert ws_mon.row_dimensions[12].hidden is True
    assert str(ws_mon["U7"].value).startswith("=COUNTIFS(")
    assert str(ws_mon["U8"].value).startswith("=COUNTIF(")
    assert str(ws_mon["U10"].value).startswith("=COUNTIF(")
    # Break cells must be numeric integers so ISTEXT() in Total HC excludes breaks
    found_int_break = any(
        isinstance(ws_mon.cell(r, c).value, int) and ws_mon.cell(r, c).value in (40, 10)
        for r in range(20, 60, 2)
        for c in range(15, 55)
    )
    assert found_int_break, "Expected numeric 40/10 break cells for Total HC ISTEXT formula"
    # Idle casual slots must reference the casual employee's own Dept cell ($E{row}) on a white theme fill
    cas_emp_ids = {str(e.emp_id) for e in roster.employees if e.is_casual}
    wb_val = openpyxl.load_workbook(WEEK51_PATH, data_only=True)
    weekly_ids = {
        f"=Weekly!B{r}": str(wb_val["Weekly"].cell(r, 2).value)
        for r in range(11, 110)
        if wb_val["Weekly"].cell(r, 2).value is not None
    }
    wb_val.close()

    cas_formula_cells = []
    for r in range(20, 193, 2):
        if ws_mon.row_dimensions[r].hidden:
            continue
        if weekly_ids.get(str(ws_mon.cell(r, 2).value)) in cas_emp_ids:
            for c in range(9, 81):
                val = str(ws_mon.cell(r, c).value or "")
                if f",$E{r}," in val:
                    cas_formula_cells.append(ws_mon.cell(r, c))
    assert cas_formula_cells, "Expected idle casual slots to reference $E{row} Dept cell"
    assert all(
        cell.fill.fgColor.type == "rgb" and cell.fill.fgColor.rgb == "FFFFFFFF"
        for cell in cas_formula_cells
    )
    # RM cells must match original Week 51 RM formatting (solid FFFFE1FF fill, Arial 8pt)
    rm_cells = [
        ws_mon.cell(r, c)
        for r in range(20, 193, 2)
        for c in range(9, 81)
        if ws_mon.cell(r, c).value == "RM"
    ]
    assert len(rm_cells) == 8 * 4, f"Expected 32 RM slots (1/hr x 8 trading hours) on Mon, got {len(rm_cells)}"
    assert all(cell.fill.fgColor.rgb == "FFFFE1FF" for cell in rm_cells)
    assert all(cell.font.name == "Arial" and cell.font.size == 8 for cell in rm_cells)
    # H cells must be locked to explicit RGB hex (FF156082 fill, white FFFFFFFF Arial 8pt font)
    h_cells = [
        ws_mon.cell(r, c)
        for r in range(20, 193, 2)
        for c in range(9, 81)
        if ws_mon.cell(r, c).value == "H"
    ]
    assert len(h_cells) == 19, f"Expected 19 Huddle cells on Mon (10 morning + 9 at 11:00), got {len(h_cells)}"
    assert all(cell.fill.fgColor.type == "rgb" and cell.fill.fgColor.rgb == "FF156082" for cell in h_cells)
    assert all(
        cell.font.name == "Arial" and cell.font.size == 8 and cell.font.color.rgb == "FFFFFFFF"
        for cell in h_cells
    )
    # Every department/CAS formula cell AND Conditional Formatting rule across ALL 7 days must use explicit RGB hex
    for d in DAYS:
        ws_d = wb[d]
        for r in range(20, 193, 2):
            if ws_d.row_dimensions[r].hidden:
                continue
            for c in range(9, 81):
                v = str(ws_d.cell(r, c).value or "")
                if v.startswith("=IF("):
                    fg = ws_d.cell(r, c).fill.fgColor
                    assert fg.type == "rgb" and fg.rgb == "FFFFFFFF", (
                        f"Non-RGB white base fill on {d} r={r} c={c}: type={fg.type} rgb={fg.rgb}"
                    )
        for cf in ws_d.conditional_formatting:
            for rule in cf.rules:
                if rule.dxf and rule.dxf.fill and rule.formula:
                    if rule.formula[0] in ('"L"', '"M"', '"Acc"', '"Stat"', '"HB"', '"HK"', '"HW"', '"Fab"', '"Sto"', '"F"'):
                        assert rule.dxf.fill.bgColor.type == "rgb", (
                            f"Theme color still left in {d} CF rule {rule.formula}: {vars(rule.dxf.fill.bgColor)}"
                        )
    wb.close()


def test_explicit_rm_and_zone_colors_when_input_lacks_rm_chip_or_uses_old_theme(tmp_path: Path):
    """Even if an uploaded 12-sheet workbook lacks the RM legend chip, has dark H, or uses an older theme,
    exported RM (#FFE1FF), H (#156082), CS tasks, and all 10 department zones stay locked to Week 51 RGB hex."""
    from openpyxl.styles import PatternFill
    from exporter import TEMPLATE_PATH

    wb_in = openpyxl.load_workbook(TEMPLATE_PATH, data_only=False)
    # Simulate an older workbook: swap theme XML colors, delete RM from AX3, paint H black in AT3
    if wb_in.loaded_theme:
        wb_in.loaded_theme = wb_in.loaded_theme.replace(b"4EA72E", b"FF00FF").replace(b"156082", b"111111")
    ws_mon_in = wb_in["Mon"]
    ws_mon_in["AX3"].value = None
    ws_mon_in["AX3"].fill = PatternFill("solid", fgColor="FFFFFFFF")
    ws_mon_in["AT3"].fill = PatternFill("solid", fgColor="FF000000")

    # Populate minimal paste report + Team for Mon so RM, H, R, FR, GR all appear
    ws_paste = wb_in["paste report"]
    ws_paste.cell(8, 1, "Employee Id")
    ws_paste.cell(8, 2, "First Name")
    ws_paste.cell(8, 3, "Last Name")
    ws_paste.cell(8, 4, "Employment Status")
    ws_paste.cell(8, 5, "Schedule          Mon Dec 14")
    ws_team = wb_in["Team"]
    staff = [
        (9001, "Alice", "FT", "SV", "SV", "08:30a - 05:00p"),
        (9002, "Bob", "PT", "M", "MSA", "10:00a - 06:00p"),
        (9003, "Cara", "CAS", "CAS", "SA", "10:00a - 06:00p"),
        (9004, "Dan", "PT", "L", "SA", "10:00a - 06:00p"),
        (9005, "Eve", "CAS", "CAS", "SA", "10:00a - 06:00p"),
        (9006, "Fay", "FT", "HB", "SA", "10:00a - 06:00p"),
    ]
    for idx, (eid, name, ctype, dept, grade, shift_str) in enumerate(staff):
        pr = 9 + idx
        ws_paste.cell(pr, 1, eid)
        ws_paste.cell(pr, 2, name)
        ws_paste.cell(pr, 3, "Test")
        ws_paste.cell(pr, 4, "Active")
        ws_paste.cell(pr, 5, shift_str)
        tr = 4 + idx
        ws_team.cell(tr, 2, eid)
        ws_team.cell(tr, 3, name)
        ws_team.cell(tr, 4, "Test")
        ws_team.cell(tr, 5, dept)
        ws_team.cell(tr, 6, ctype)
        ws_team.cell(tr, 7, grade)

    in_xlsx = tmp_path / "old_theme_no_rm.xlsx"
    out_xlsx = tmp_path / "locked_out.xlsx"
    wb_in.save(in_xlsx)
    wb_in.close()

    roster = parse_roster_workbook(in_xlsx)
    schedule_week(roster)
    export_roster_workbook(roster, out_xlsx, source_path=in_xlsx)

    wb_out = openpyxl.load_workbook(out_xlsx, data_only=False)
    ws_mon = wb_out["Mon"]

    # RM legend chip restored at AX3 and every RM grid cell is explicit #FFE1FF
    assert ws_mon["AX3"].value == "RM"
    assert ws_mon["AX3"].fill.fgColor.rgb == "FFFFE1FF"
    rm_cells = [
        ws_mon.cell(r, c)
        for r in range(20, 40, 2)
        for c in range(9, 70)
        if ws_mon.cell(r, c).value == "RM"
    ]
    assert rm_cells, "Expected RM cells on Mon"
    assert all(c.fill.fgColor.type == "rgb" and c.fill.fgColor.rgb == "FFFFE1FF" for c in rm_cells)

    # H cells are explicit #156082 with white font (not black from old AT3)
    h_cells = [
        ws_mon.cell(r, c)
        for r in range(20, 40, 2)
        for c in range(9, 70)
        if ws_mon.cell(r, c).value == "H"
    ]
    assert h_cells
    assert all(c.fill.fgColor.rgb == "FF156082" and c.font.color.rgb == "FFFFFFFF" for c in h_cells)
    wb_out.close()

