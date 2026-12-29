"""Data models and 15-minute time-slot utilities for the CHT Roster Generator."""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import time
from typing import Dict, List, Optional, Tuple


def time_to_slot(hour: int, minute: int = 0) -> int:
    """Convert (hour, minute) to a 15-minute slot index (0..96)."""
    return (hour * 60 + minute) // 15


def slot_to_hm(slot: int) -> Tuple[int, int]:
    """Convert a 15-minute slot index to (hour, minute)."""
    total_minutes = slot * 15
    return total_minutes // 60, total_minutes % 60


def slot_to_time(slot: int) -> time:
    """Convert a 15-minute slot index to a datetime.time object."""
    h, m = slot_to_hm(slot)
    return time(hour=h % 24, minute=m)


def slot_to_str(slot: int) -> str:
    """Format a 15-minute slot index as HH:MM (24-hour)."""
    h, m = slot_to_hm(slot)
    return f"{h:02d}:{m:02d}"


def slot_to_ampm(slot: int) -> str:
    """Format a 15-minute slot index as H:MM AM/PM."""
    h, m = slot_to_hm(slot)
    suffix = "AM" if h < 12 else "PM"
    h12 = h % 12
    if h12 == 0:
        h12 = 12
    return f"{h12}:{m:02d} {suffix}"


_TIME_PART_RE = re.compile(
    r"^\s*(\d{1,2}):(\d{2})\s*([ap]m?|[AP]M?)?\s*$"
)


def parse_time_token(token: str) -> int:
    """Parse a time token like '08:30a', '04:30p', '8:30 AM', or '16:30' into a slot."""
    m = _TIME_PART_RE.match(token.strip())
    if not m:
        raise ValueError(f"Unrecognized time token: {token!r}")
    hour = int(m.group(1))
    minute = int(m.group(2))
    meridiem = (m.group(3) or "").lower()
    if meridiem.startswith("p") and hour != 12:
        hour += 12
    elif meridiem.startswith("a") and hour == 12:
        hour = 0
    return time_to_slot(hour, minute)


def parse_shift_string(shift_str: str) -> Optional[Tuple[int, int]]:
    """Parse a shift string like '08:30a - 04:30p' into (start_slot, end_slot)."""
    if not shift_str or not str(shift_str).strip():
        return None
    text = str(shift_str).strip()
    if "-" not in text:
        return None
    parts = text.split("-", 1)
    start_slot = parse_time_token(parts[0])
    end_slot = parse_time_token(parts[1])
    if end_slot <= start_slot:
        raise ValueError(f"Shift end must be after start: {shift_str!r}")
    return start_slot, end_slot


@dataclass
class Employee:
    """An employee row from 'paste report' enriched with 'Team' metadata."""

    emp_id: int
    first_name: str
    last_name: str
    department: str
    contract_type: str
    grade: str
    paste_row_index: int = 0

    @property
    def is_casual(self) -> bool:
        return self.contract_type.upper() == "CAS" or self.department.upper() == "CAS"

    @property
    def is_part_time(self) -> bool:
        return self.contract_type.upper() == "PT"

    @property
    def is_full_time(self) -> bool:
        return self.contract_type.upper() == "FT"

    @property
    def dept_upper(self) -> str:
        return self.department.strip().upper()

    @property
    def grade_upper(self) -> str:
        return self.grade.strip().upper()

    @property
    def contract_upper(self) -> str:
        return self.contract_type.strip().upper()


@dataclass
class Shift:
    """One employee's scheduled shift and 15-minute slot assignments for a day."""

    employee: Employee
    start_slot: int
    end_slot: int
    assignments: Dict[int, str] = field(default_factory=dict)

    @property
    def duration_slots(self) -> int:
        return self.end_slot - self.start_slot

    @property
    def duration_hours(self) -> float:
        return self.duration_slots * 0.25

    @property
    def working_slots(self) -> List[int]:
        return list(range(self.start_slot, self.end_slot))

    def is_working(self, slot: int) -> bool:
        return self.start_slot <= slot < self.end_slot

    def is_free(self, slot: int) -> bool:
        return self.is_working(slot) and slot not in self.assignments

    def is_free_range(self, slots: List[int]) -> bool:
        return all(self.is_free(s) for s in slots)


@dataclass
class CoverageWarning:
    """Warning emitted when a target task cannot be fully staffed."""

    day: str
    slot: int
    task: str
    target: int
    actual: int
    message: str


@dataclass
class DaySchedule:
    """Complete generated zoning schedule for one day of the week."""

    day_name: str
    date_label: str
    shifts: List[Shift] = field(default_factory=list)
    warnings: List[CoverageWarning] = field(default_factory=list)
    sales_target: Optional[float] = None
    daily_objective: str = ""
    sales_ratio: Dict[int, float] = field(default_factory=dict)

    def count_task(self, slot: int, task: str) -> int:
        return sum(1 for sh in self.shifts if sh.assignments.get(slot) == task)


@dataclass
class WeekRoster:
    """Parsed and/or scheduled weekly roster across Mon..Sun."""

    employees: List[Employee]
    days: Dict[str, DaySchedule]
    source_path: Optional[str] = None

