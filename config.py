"""Configuration for CHT Roster Zoning Generator.

Contains normal store trading hours, hourly Register (R), Fitting Room (FR),
and Greeter (GR) targets, AD schedule, eligibility rules, and Week 51 color fills.
"""
from __future__ import annotations

from copy import deepcopy
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Set

DAYS: List[str] = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]

# Roles / departments excluded from customer service (R, FR, GR)
EXCLUDED_CS_GRADES: Set[str] = {"SM", "ASM"}
EXCLUDED_CS_DEPTS: Set[str] = {"SM", "ASM", "ADMIN"}
SV_GRADE: str = "SV"

# Task-specific eligibility
FR_ELIGIBLE_DEPTS: Set[str] = {"M", "L", "ACC"}
GR_ELIGIBLE_CONTRACTS: Set[str] = {"PT", "CAS"}
AD_ELIGIBLE_DEPTS: Set[str] = {"HB"}

# Visual / Excel colors matching CHT DEC Week 51Roster.xlsx (RGB hex without #)
TASK_COLORS: Dict[str, str] = {
    # Breaks
    "40": "A6A6A6",
    "15": "A6A6A6",
    "10": "A6A6A6",
    # Customer focus
    "R": "C04F15",
    "SC": "C04F15",
    "FR": "FFC000",
    "RUN": "FFFF00",
    "GR": "F6C6AD",
    "SFIC": "FFFFC000"[-6:],
    # Special / HB, Floor Management & Team tasks
    "AD": "FFFF00",
    "RM": "FFE1FF",
    "H": "156082",
    # Departments / Zoning
    "L": "8ED973",
    "M": "B4E5A2",
    "ACC": "D9F2D0",
    "STAT": "61CBF4",
    "HB": "46B1E1",
    "HK": "4E95D9",
    "HW": "A6CAEC",
    "FAB": "DCEAF7",
    "STO": "CAEEFB",
    "F": "FBE3D6",
    "BOH": "D1D1D1",
    "ADMIN": "D9F2D0",
    "SM": "FFF8C1",
    "ASM": "FFF8C1",
    "SV": "FFE1FF",
    "CAS": "FFFFFF",
}

# Tasks that look better with white bold text on dark fill
DARK_FILL_TASKS: Set[str] = {"R", "SC", "H"}

# Default sales ratio curves per hour (from Week 51 Mon/Thu/Sat patterns)
DEFAULT_SALES_RATIO: Dict[str, Dict[int, float]] = {
    "Mon": {10: 0.03, 11: 0.09, 12: 0.11, 13: 0.13, 14: 0.12, 15: 0.15, 16: 0.13, 17: 0.12},
    "Tue": {10: 0.03, 11: 0.09, 12: 0.11, 13: 0.13, 14: 0.12, 15: 0.15, 16: 0.13, 17: 0.12},
    "Wed": {10: 0.03, 11: 0.09, 12: 0.11, 13: 0.13, 14: 0.12, 15: 0.15, 16: 0.13, 17: 0.12},
    "Thu": {10: 0.03, 11: 0.05, 12: 0.08, 13: 0.08, 14: 0.11, 15: 0.12, 16: 0.12, 17: 0.13, 18: 0.14, 19: 0.08, 20: 0.06},
    "Fri": {10: 0.04, 11: 0.08, 12: 0.11, 13: 0.12, 14: 0.13, 15: 0.14, 16: 0.14, 17: 0.13, 18: 0.11},
    "Sat": {10: 0.05, 11: 0.09, 12: 0.12, 13: 0.14, 14: 0.14, 15: 0.14, 16: 0.13, 17: 0.11, 18: 0.08},
    "Sun": {10: 0.05, 11: 0.09, 12: 0.12, 13: 0.14, 14: 0.14, 15: 0.14, 16: 0.13, 17: 0.11, 18: 0.08},
}


@dataclass
class DayConfig:
    """Operating hours and hourly task targets for a single day of the week."""

    open_hour: int
    close_hour: int
    register_targets: Dict[int, int] = field(default_factory=dict)
    fr_targets: Dict[int, int] = field(default_factory=dict)
    gr_targets: Dict[int, int] = field(default_factory=dict)
    rm_targets: Dict[int, int] = field(default_factory=dict)
    ad_hours: List[int] = field(default_factory=list)
    # Optional hour at which zoning ends (staff leave). Shifts are clipped to end no later than this.
    zoning_end_hour: Optional[int] = None

    @property
    def trading_hours(self) -> List[int]:
        return list(range(self.open_hour, self.close_hour))


def _uniform(open_hour: int, close_hour: int, value: int) -> Dict[int, int]:
    return {h: value for h in range(open_hour, close_hour)}


def default_day_configs() -> Dict[str, DayConfig]:
    """Return a fresh copy of the approved CHT daily configs."""
    configs: Dict[str, DayConfig] = {
        "Mon": DayConfig(
            open_hour=10,
            close_hour=18,
            register_targets={10: 1, 11: 2, 12: 2, 13: 2, 14: 2, 15: 2, 16: 2, 17: 2},
            fr_targets=_uniform(10, 18, 1),
            gr_targets=_uniform(10, 18, 1),
            rm_targets=_uniform(10, 18, 1),
            ad_hours=[11, 14, 17],
        ),
        "Tue": DayConfig(
            open_hour=10,
            close_hour=18,
            register_targets={10: 1, 11: 2, 12: 2, 13: 2, 14: 2, 15: 2, 16: 2, 17: 2},
            fr_targets=_uniform(10, 18, 1),
            gr_targets=_uniform(10, 18, 1),
            rm_targets=_uniform(10, 18, 1),
            ad_hours=[11, 14, 17],
        ),
        "Wed": DayConfig(
            open_hour=10,
            close_hour=18,
            register_targets={10: 1, 11: 2, 12: 2, 13: 2, 14: 2, 15: 2, 16: 2, 17: 2},
            fr_targets=_uniform(10, 18, 1),
            gr_targets=_uniform(10, 18, 1),
            rm_targets=_uniform(10, 18, 1),
            ad_hours=[11, 14, 17],
        ),
        "Thu": DayConfig(
            open_hour=10,
            close_hour=21,
            register_targets={
                10: 1, 11: 2, 12: 2, 13: 2, 14: 2, 15: 2,
                16: 2, 17: 2, 18: 2, 19: 2, 20: 2,
            },
            fr_targets=_uniform(10, 21, 1),
            gr_targets=_uniform(10, 21, 1),
            rm_targets=_uniform(10, 21, 1),
            ad_hours=[11, 14, 17, 20],
        ),
        "Fri": DayConfig(
            open_hour=10,
            close_hour=19,
            register_targets={
                10: 1, 11: 1, 12: 2, 13: 2, 14: 2, 15: 3, 16: 3, 17: 2, 18: 2,
            },
            fr_targets=_uniform(10, 19, 1),
            gr_targets=_uniform(10, 19, 1),
            rm_targets=_uniform(10, 19, 1),
            ad_hours=[11, 14, 17],
            zoning_end_hour=20,
        ),
        "Sat": DayConfig(
            open_hour=10,
            close_hour=19,
            register_targets={
                10: 1, 11: 1, 12: 2, 13: 3, 14: 3, 15: 3, 16: 3, 17: 3, 18: 2,
            },
            fr_targets={
                10: 1, 11: 1, 12: 1, 13: 2, 14: 2, 15: 2, 16: 2, 17: 2, 18: 1,
            },
            gr_targets=_uniform(10, 19, 1),
            rm_targets=_uniform(10, 19, 1),
            ad_hours=[11, 14, 17],
            zoning_end_hour=20,
        ),
        "Sun": DayConfig(
            open_hour=10,
            close_hour=19,
            register_targets={
                10: 1, 11: 1, 12: 2, 13: 3, 14: 3, 15: 3, 16: 3, 17: 3, 18: 2,
            },
            fr_targets={
                10: 1, 11: 1, 12: 1, 13: 2, 14: 2, 15: 2, 16: 2, 17: 2, 18: 1,
            },
            gr_targets=_uniform(10, 19, 1),
            rm_targets=_uniform(10, 19, 1),
            ad_hours=[11, 14, 17],
            zoning_end_hour=20,
        ),
    }
    return deepcopy(configs)


def get_task_color(task: str) -> str:
    """Lookup Excel hex fill color (6-char RGB) for a task or department code."""
    if not task:
        return "FFFFFF"
    key = task.strip().upper()
    return TASK_COLORS.get(key, "FFFFFF")

