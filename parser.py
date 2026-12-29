"""Parser for reading 'paste report', 'Team', and optional 'Weekly' metadata from Excel."""
from __future__ import annotations

import re
from pathlib import Path
from typing import Dict, List, Optional, Tuple, Union

import openpyxl

from config import DAYS, DEFAULT_SALES_RATIO
from models import DaySchedule, Employee, Shift, WeekRoster, parse_shift_string


def _clean_str(value: object) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _parse_emp_id(value: object) -> Optional[int]:
    if value is None:
        return None
    if isinstance(value, (int, float)):
        if value == 0:
            return None
        return int(value)
    s = str(value).strip()
    if s.isdigit():
        return int(s)
    return None


def _extract_date_label(header_val: object, fallback_day: str) -> str:
    """Convert 'Schedule          Mon Dec 14' -> 'Mon Dec 14'."""
    text = _clean_str(header_val)
    if not text:
        return fallback_day
    cleaned = re.sub(r"^Schedule\s+", "", text, flags=re.IGNORECASE).strip()
    return cleaned or fallback_day


def _find_header_row(ws, target_text: str = "Employee Id", max_rows: int = 20) -> int:
    for r in range(1, min(ws.max_row, max_rows) + 1):
        for c in range(1, min(ws.max_column, 6) + 1):
            val = _clean_str(ws.cell(r, c).value)
            if val.lower() == target_text.lower():
                return r
    raise ValueError(f"Could not find header {target_text!r} in sheet {ws.title!r}")


def _read_team_sheet(wb: openpyxl.Workbook) -> Dict[int, Tuple[str, str, str]]:
    """Return mapping emp_id -> (department, contract_type, grade)."""
    if "Team" not in wb.sheetnames:
        raise ValueError("Input workbook is missing required 'Team' sheet.")
    ws = wb["Team"]
    header_row = _find_header_row(ws, "Employee Id")

    # Locate columns by header name
    col_map: Dict[str, int] = {}
    for c in range(1, ws.max_column + 1):
        h = _clean_str(ws.cell(header_row, c).value).lower()
        if h:
            col_map[h] = c

    id_col = col_map.get("employee id", 2)
    dept_col = col_map.get("department", 5)
    contract_col = col_map.get("contract type", 6)
    grade_col = col_map.get("grade", 7)

    team_lookup: Dict[int, Tuple[str, str, str]] = {}
    for r in range(header_row + 1, ws.max_row + 1):
        emp_id = _parse_emp_id(ws.cell(r, id_col).value)
        if emp_id is None:
            continue
        dept = _clean_str(ws.cell(r, dept_col).value).upper() or "CAS"
        contract = _clean_str(ws.cell(r, contract_col).value).upper() or "CAS"
        grade = _clean_str(ws.cell(r, grade_col).value).upper() or "SA"
        team_lookup[emp_id] = (dept, contract, grade)

    return team_lookup


def _read_optional_weekly_metadata(
    wb: openpyxl.Workbook,
) -> Tuple[Dict[str, Optional[float]], Dict[str, str]]:
    """Read optional Sales Target (row 8) and Daily objectives (row 3) from 'Weekly'."""
    sales_targets: Dict[str, Optional[float]] = {d: None for d in DAYS}
    objectives: Dict[str, str] = {d: "" for d in DAYS}
    if "Weekly" not in wb.sheetnames:
        return sales_targets, objectives

    ws = wb["Weekly"]
    # In Week 51 Weekly sheet: Mon=H(8), Tue=K(11), Wed=N(14), Thu=Q(17), Fri=T(20), Sat=W(23), Sun=Z(26)
    day_cols = [8, 11, 14, 17, 20, 23, 26]
    for day, col in zip(DAYS, day_cols):
        obj_val = ws.cell(3, col).value
        if obj_val is not None:
            objectives[day] = _clean_str(obj_val)
        tgt_val = ws.cell(8, col).value
        if isinstance(tgt_val, (int, float)):
            sales_targets[day] = float(tgt_val)

    return sales_targets, objectives


def parse_roster_workbook(file_path: Union[str, Path]) -> WeekRoster:
    """Parse 'paste report' and 'Team' from an input Excel workbook."""
    path = Path(file_path)
    wb = openpyxl.load_workbook(path, data_only=True)

    if "paste report" not in wb.sheetnames:
        raise ValueError("Input workbook is missing required 'paste report' sheet.")

    team_lookup = _read_team_sheet(wb)
    sales_targets, objectives = _read_optional_weekly_metadata(wb)

    ws = wb["paste report"]
    header_row = _find_header_row(ws, "Employee Id")

    # Identify columns in paste report (A=Employee Id, B=First Name, C=Last Name, E..K=Mon..Sun)
    col_map: Dict[str, int] = {}
    for c in range(1, ws.max_column + 1):
        h = _clean_str(ws.cell(header_row, c).value).lower()
        if h and h not in col_map:
            col_map[h] = c

    id_col = col_map.get("employee id", 1)
    first_col = col_map.get("first name", 2)
    last_col = col_map.get("last name", 3)

    # Locate the 7 schedule columns (columns starting with 'Schedule' or default E..K = 5..11)
    schedule_cols: List[int] = []
    for c in range(1, ws.max_column + 1):
        h = _clean_str(ws.cell(header_row, c).value)
        if h.lower().startswith("schedule"):
            schedule_cols.append(c)
    if len(schedule_cols) != 7:
        schedule_cols = list(range(5, 12))

    days: Dict[str, DaySchedule] = {}
    for day_name, col_idx in zip(DAYS, schedule_cols):
        date_label = _extract_date_label(ws.cell(header_row, col_idx).value, day_name)
        days[day_name] = DaySchedule(
            day_name=day_name,
            date_label=date_label,
            shifts=[],
            warnings=[],
            sales_target=sales_targets.get(day_name),
            daily_objective=objectives.get(day_name, ""),
            sales_ratio=dict(DEFAULT_SALES_RATIO.get(day_name, {})),
        )

    employees: List[Employee] = []
    seen_ids: set[int] = set()

    for r in range(header_row + 1, ws.max_row + 1):
        raw_id = ws.cell(r, id_col).value
        if _clean_str(raw_id).lower().startswith("total"):
            break
        emp_id = _parse_emp_id(raw_id)
        if emp_id is None:
            continue
        if emp_id in seen_ids:
            continue
        seen_ids.add(emp_id)

        first_name = _clean_str(ws.cell(r, first_col).value)
        last_name = _clean_str(ws.cell(r, last_col).value)
        dept, contract, grade = team_lookup.get(emp_id, ("CAS", "CAS", "SA"))

        emp = Employee(
            emp_id=emp_id,
            first_name=first_name,
            last_name=last_name,
            department=dept,
            contract_type=contract,
            grade=grade,
            paste_row_index=r,
        )
        employees.append(emp)

        for day_name, col_idx in zip(DAYS, schedule_cols):
            shift_val = ws.cell(r, col_idx).value
            parsed = parse_shift_string(str(shift_val)) if shift_val is not None else None
            if parsed is not None:
                start_slot, end_slot = parsed
                days[day_name].shifts.append(
                    Shift(employee=emp, start_slot=start_slot, end_slot=end_slot)
                )

    # Sort daily shifts by Start ascending, then Finish ascending, then First Name
    for day_schedule in days.values():
        day_schedule.shifts.sort(
            key=lambda sh: (sh.start_slot, sh.end_slot, sh.employee.first_name.lower())
        )

    wb.close()
    return WeekRoster(employees=employees, days=days, source_path=str(path))

