"""Template-preserving Excel exporter matching CHT DEC Week 51Roster.xlsx 1:1.

Loads the input workbook itself (when it contains all 12 roster sheets) or falls back
to the bundled `templates/cht_template.xlsx`, preserving the exact Excel theme,
Arial / Aptos Narrow fonts, dotted/thin hour-boundary borders, Row 2-3 priority legend,
Conditional Formatting color scales & department fills, hidden columns/rows, and
live Excel formulas.
"""
from __future__ import annotations

import colorsys
from copy import copy
from dataclasses import dataclass
from datetime import time
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

import openpyxl
from openpyxl.formatting.formatting import ConditionalFormatting
from openpyxl.formatting.rule import Rule
from openpyxl.styles import Font, PatternFill
from openpyxl.styles.colors import Color
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.dimensions import ColumnDimension

from config import DAYS
from models import DaySchedule, Employee, Shift, WeekRoster, time_to_slot

TEMPLATE_PATH = Path(__file__).parent / "templates" / "cht_template.xlsx"
REQUIRED_TEMPLATE_SHEETS = {"paste report", "Info", "Team", "Weekly", *DAYS, "MH control"}

# Leader First Name highlight fill (matches Mon-Wed C20 pink highlight)
_LEADER_NAME_FILL = PatternFill("solid", fgColor="FFFFE1FF", bgColor="FFFFE1FF")
_PRISTINE_WHITE_FILL = PatternFill("solid", fgColor="FFFFFFFF", bgColor="FFFFFFFF")

# Canonical explicit Week 51 task/break styles (guaranteed even if an uploaded workbook lacks RM or uses different colors)
_CANONICAL_TASK_STYLES: Dict[str, Tuple[Font, PatternFill]] = {
    "RM": (
        Font(name="Arial", size=8, bold=False, color="FF000000"),
        PatternFill("solid", fgColor="FFFFE1FF", bgColor="FFFFE1FF"),
    ),
    "H": (
        Font(name="Arial", size=8, bold=False, color="FFFFFFFF"),
        PatternFill("solid", fgColor="FF156082", bgColor="FF156082"),
    ),
    "R": (
        Font(name="Arial", size=8, bold=False, color="FF000000"),
        PatternFill("solid", fgColor="FFC04F15", bgColor="FFC04F15"),
    ),
    "FR": (
        Font(name="Arial", size=8, bold=False, color="FF000000"),
        PatternFill("solid", fgColor="FFFFC000", bgColor="FFFFC000"),
    ),
    "GR": (
        Font(name="Arial", size=8, bold=False, color="FF000000"),
        PatternFill("solid", fgColor="FFF6C6AD", bgColor="FFF6C6AD"),
    ),
    "AD": (
        Font(name="Arial", size=8, bold=False, color="FFFF0000"),
        PatternFill("solid", fgColor="FFFFFF00", bgColor="FFFFFF00"),
    ),
    "RUN": (
        Font(name="Arial", size=8, bold=False, color="FFFF0000"),
        PatternFill("solid", fgColor="FFFFFF00", bgColor="FFFFFF00"),
    ),
    "40": (
        Font(name="Arial", size=8, bold=False, color="FF000000"),
        PatternFill("solid", fgColor="FFA6A6A6", bgColor="FFA6A6A6"),
    ),
    "15": (
        Font(name="Arial", size=8, bold=False, color="FF000000"),
        PatternFill("solid", fgColor="FFA6A6A6", bgColor="FFA6A6A6"),
    ),
    "10": (
        Font(name="Arial", size=8, bold=False, color="FF000000"),
        PatternFill("solid", fgColor="FFA6A6A6", bgColor="FFA6A6A6"),
    ),
}

# Canonical explicit Week 51 department ARGB fills (used for both Conditional Formatting & Row 3 legend chips)
_CANONICAL_DEPT_UPPER_ARGB: Dict[str, str] = {
    "L": "FF8ED973",
    "M": "FFB4E5A2",
    "ACC": "FFD9F2D0",
    "STAT": "FF61CBF4",
    "HB": "FF46B1E1",
    "HK": "FF4E95D9",
    "HW": "FFA6CAEC",
    "FAB": "FFDCEAF7",
    "STO": "FFCAEEFB",
    "F": "FFFBE3D6",
}

# Canonical Microsoft 365 Office (2023+) theme base colors (OOXML theme indices 0..9)
# Used to lock all zone Conditional Formatting and legend/task fills to explicit ARGB hex
# so colors never shift when opened or uploaded from workbooks with a different Excel theme.
_OFFICE_2023_THEME_HEX: Dict[int, str] = {
    0: "FFFFFF",  # lt1 (white)
    1: "000000",  # dk1 (black)
    2: "E8E8E8",  # lt2 (light grey)
    3: "0E2841",  # dk2 (dark navy)
    4: "156082",  # accent1 (teal-blue: H, HB)
    5: "E97132",  # accent2 (orange: R, GR, F)
    6: "196B24",  # accent3 (dark green)
    7: "0F9ED5",  # accent4 (sky blue: Stat, Sto)
    8: "A02B93",  # accent5 (magenta)
    9: "4EA72E",  # accent6 (green: L, M, Acc)
}


def _apply_excel_tint(hex6: str, tint: float) -> str:
    """Apply Excel's OOXML HLS tint formula to a 6-digit RGB hex string, returning 8-digit ARGB."""
    r = int(hex6[0:2], 16) / 255.0
    g = int(hex6[2:4], 16) / 255.0
    b = int(hex6[4:6], 16) / 255.0
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    if tint < 0:
        l = l * (1.0 + tint)
    elif tint > 0:
        l = l * (1.0 - tint) + tint
    l = max(0.0, min(1.0, l))
    nr, ng, nb = colorsys.hls_to_rgb(h, l, s)
    return f"FF{int(round(nr * 255)):02X}{int(round(ng * 255)):02X}{int(round(nb * 255)):02X}"


def _resolve_color_to_argb(color: Optional[Color]) -> Optional[str]:
    """Convert an openpyxl theme or tinted RGB Color into an explicit 8-digit ARGB hex string."""
    if color is None:
        return None
    tint = float(getattr(color, "tint", 0.0) or 0.0)
    if color.type == "theme":
        base_hex = _OFFICE_2023_THEME_HEX.get(int(color.theme))
        if base_hex is None:
            return None
        return _apply_excel_tint(base_hex, tint)
    if color.type == "rgb" and isinstance(color.rgb, str) and len(color.rgb) in (6, 8):
        if color.rgb == "00000000":
            return None
        hex6 = color.rgb[-6:]
        return _apply_excel_tint(hex6, tint) if tint != 0.0 else f"FF{hex6.upper()}"
    return None


def _lock_fill_to_rgb(fill: Optional[PatternFill]) -> Optional[PatternFill]:
    if fill is None or not fill.fill_type:
        return fill
    new_fill = copy(fill)
    argb = _resolve_color_to_argb(new_fill.fgColor)
    if argb is not None:
        new_fill.fgColor = Color(rgb=argb)
        new_fill.bgColor = Color(rgb=argb)
    return new_fill


def _lock_font_to_rgb(font: Any) -> Any:
    if font is None:
        return font
    new_font = copy(font)
    if new_font.color is not None:
        argb = _resolve_color_to_argb(new_font.color)
        if argb is not None:
            new_font.color = Color(rgb=argb)
    return new_font


@dataclass
class _CellStyleSnapshot:
    font: Any
    fill: Any
    border: Any
    alignment: Any
    number_format: str


def _snapshot_cell_style(cell) -> _CellStyleSnapshot:
    return _CellStyleSnapshot(
        font=copy(cell.font),
        fill=copy(cell.fill),
        border=copy(cell.border),
        alignment=copy(cell.alignment),
        number_format=cell.number_format,
    )


def _apply_snapshot(cell, snap: _CellStyleSnapshot) -> None:
    cell.font = copy(snap.font)
    cell.fill = copy(snap.fill)
    cell.border = copy(snap.border)
    cell.alignment = copy(snap.alignment)
    cell.number_format = snap.number_format


def _find_emp_id_row(ws, max_rows: int = 20) -> Optional[int]:
    for r in range(1, min(ws.max_row, max_rows) + 1):
        for c in range(1, min(ws.max_column, 6) + 1):
            val = ws.cell(r, c).value
            if val is not None and str(val).strip().lower() == "employee id":
                return r
    return None


def _copy_values_into_sheet(src_ws, dst_ws, expected_header_row: Optional[int] = None) -> int:
    """Copy raw values from src_ws into dst_ws, aligning Employee Id header to expected_header_row."""
    row_offset = 0
    if expected_header_row is not None:
        src_hdr = _find_emp_id_row(src_ws)
        if src_hdr is not None:
            row_offset = expected_header_row - src_hdr

    merged_followers = set()
    for rng in dst_ws.merged_cells.ranges:
        for r in range(rng.min_row, rng.max_row + 1):
            for c in range(rng.min_col, rng.max_col + 1):
                if not (r == rng.min_row and c == rng.min_col):
                    merged_followers.add((r, c))

    start_clear_row = expected_header_row if expected_header_row is not None else 1
    max_dst_r = max(dst_ws.max_row, src_ws.max_row + max(row_offset, 0))
    max_c = max(src_ws.max_column, dst_ws.max_column)
    for r in range(start_clear_row, max_dst_r + 1):
        for c in range(1, max_c + 1):
            if (r, c) not in merged_followers:
                dst_ws.cell(r, c).value = None

    start_src_r = (expected_header_row - row_offset) if (expected_header_row is not None and row_offset > 0) else 1
    for sr in range(max(1, start_src_r), src_ws.max_row + 1):
        dr = sr + row_offset
        if dr < 1:
            continue
        for c in range(1, src_ws.max_column + 1):
            if (dr, c) not in merged_followers:
                dst_ws.cell(dr, c).value = src_ws.cell(sr, c).value
    return row_offset


def _fix_weekly_formulas(ws) -> None:
    """Fix the original Weekly row 4-7 SUM/SUMIF ranges so all rows 11..99 are counted."""
    hrs_cols = ["J", "M", "P", "S", "V", "Y", "AB"]
    for col in hrs_cols:
        ws[f"{col}4"].value = f'=SUMIF($E$11:$E$99,"FT",{col}11:{col}99)'
        ws[f"{col}5"].value = f'=SUMIF($E$11:$E$99,"PT",{col}11:{col}99)'
        ws[f"{col}6"].value = f'=SUMIF($E$11:$E$99,"Cas",{col}11:{col}99)'
        ws[f"{col}7"].value = f"=SUM({col}11:{col}99)"


def _discover_time_columns(ws) -> Dict[int, int]:
    """Map worksheet column index (>= 9) -> 15-minute slot index using Row 5 (hour) & Row 6 (minute).

    Also normalizes Row 12 Excel time values (fixing the original 22:29/22:44 template glitch)
    and ensures Row 12 stays hidden.
    """
    col_to_slot: Dict[int, int] = {}
    current_hour: Optional[int] = None
    for c in range(9, ws.max_column + 1):
        h_val = ws.cell(5, c).value
        if isinstance(h_val, (int, float)):
            current_hour = int(h_val)
        m_val = ws.cell(6, c).value
        if m_val is None or current_hour is None:
            continue
        try:
            minute = int(str(m_val).strip())
        except ValueError:
            continue

        slot = time_to_slot(current_hour, minute)
        col_to_slot[c] = slot

        # Ensure Row 12 has exact Excel time for formula comparisons
        if current_hour < 24:
            ws.cell(12, c).value = time(hour=current_hour, minute=minute)
        else:
            # 24:00+ represented as >= 23:59 so <$H20 works cleanly
            ws.cell(12, c).value = time(hour=23, minute=59, second=59)

    ws.row_dimensions[12].hidden = True
    return col_to_slot


def _extract_legend_styles(ws) -> Dict[str, Tuple[Any, Any]]:
    """Lock Row 2-3 legend chips to explicit Week 51 RGB hex and return guaranteed task chip styles."""
    for r_leg in (2, 3):
        for c in range(14, ws.max_column + 1):
            lc = ws.cell(r_leg, c)
            if lc.fill and lc.fill.fill_type:
                lc.fill = _lock_fill_to_rgb(lc.fill)
            if lc.font:
                lc.font = _lock_font_to_rgb(lc.font)

    styles: Dict[str, Tuple[Any, Any]] = {}
    for c in range(14, ws.max_column + 1):
        val = ws.cell(3, c).value
        if val is None:
            continue
        key = str(val).strip().upper()
        if not key:
            continue
        cell = ws.cell(3, c)
        # Override Row 3 legend chips with canonical Week 51 RGB fills/fonts so older templates match too
        if key in _CANONICAL_TASK_STYLES:
            fnt, fl = _CANONICAL_TASK_STYLES[key]
            cell.font = copy(fnt)
            cell.fill = copy(fl)
        elif key in _CANONICAL_DEPT_UPPER_ARGB:
            argb = _CANONICAL_DEPT_UPPER_ARGB[key]
            cell.fill = PatternFill("solid", fgColor=argb, bgColor=argb)
        if key not in styles:
            styles[key] = (copy(cell.font), copy(cell.fill))

    # If an older uploaded workbook had no RM chip at AX3 (and AX3 is empty), populate AX3 in the legend
    ax3 = ws.cell(3, 50)
    if ax3.value is None and str(ws.cell(3, 49).value or "").strip().upper() == "ADMIN":
        ax3.value = "RM"
        ax3.font = copy(_CANONICAL_TASK_STYLES["RM"][0])
        ax3.fill = copy(_CANONICAL_TASK_STYLES["RM"][1])
        ax3.alignment = copy(ws.cell(3, 49).alignment)
        ax3.border = copy(ws.cell(3, 49).border)

    # Always enforce canonical Week 51 styles for RM, H, R, FR, GR, AD, 40, 10 regardless of source legend
    for key, (fnt, fl) in _CANONICAL_TASK_STYLES.items():
        styles[key] = (copy(fnt), copy(fl))
    return styles


def _is_pristine_white_fill(fill: Optional[PatternFill]) -> bool:
    if not fill or not fill.fgColor:
        return False
    fg = fill.fgColor
    tint = float(getattr(fg, "tint", 0.0) or 0.0)
    if tint != 0.0:
        return False
    if fg.type == "theme" and fg.theme == 0:
        return True
    if fg.type == "rgb" and isinstance(fg.rgb, str) and fg.rgb.upper() == "FFFFFFFF":
        return True
    return False


def _find_virgin_row_pair(ws, time_cols: List[int]) -> int:
    """Find a completely untouched even employee row (20..192) across ALL time columns."""
    for r in range(20, 193, 2):
        is_white_name = _is_pristine_white_fill(ws.cell(r, 3).fill)
        all_clean_if_formulas = all(
            str(ws.cell(r, c).value or "").startswith("=IF(")
            and _is_pristine_white_fill(ws.cell(r, c).fill)
            for c in time_cols
        )
        if is_white_name and all_clean_if_formulas:
            return r
    # Fallback to last template row pair
    return 190


def _lock_cf_rule_to_rgb(rule: Any) -> Any:
    """Convert any theme colors in a Conditional Formatting Rule's dxf to explicit ARGB hex."""
    rule_copy = copy(rule)
    if rule_copy.dxf is not None:
        dxf_copy = copy(rule_copy.dxf)
        if dxf_copy.fill is not None:
            fl_copy = copy(dxf_copy.fill)
            bg_argb = _resolve_color_to_argb(fl_copy.bgColor)
            fg_argb = _resolve_color_to_argb(fl_copy.fgColor)
            if bg_argb is not None:
                fl_copy.bgColor = Color(rgb=bg_argb)
            if fg_argb is not None:
                fl_copy.fgColor = Color(rgb=fg_argb)
            dxf_copy.fill = fl_copy
        if dxf_copy.font is not None:
            dxf_copy.font = _lock_font_to_rgb(dxf_copy.font)
        rule_copy.dxf = dxf_copy
    return rule_copy


def _consolidate_conditional_formatting(ws, last_time_col: int) -> None:
    """Keep header CFs intact and consolidate department CFs onto I20:{last_col}193 with explicit RGB hex."""
    last_ltr = get_column_letter(last_time_col)
    header_cfs: List[Tuple[str, Any]] = []
    dept_rules_by_key: Dict[Tuple[str, Optional[str], str], Any] = {}

    # Canonical Week 51 department -> explicit ARGB mapping (guaranteed even if an uploaded file lost CF rules)
    canonical_dept_argb: Dict[str, str] = {
        '"L"': "FF8ED973",
        '"M"': "FFB4E5A2",
        '"Acc"': "FFD9F2D0",
        '"Stat"': "FF61CBF4",
        '"HB"': "FF46B1E1",
        '"HK"': "FF4E95D9",
        '"HW"': "FFA6CAEC",
        '"Fab"': "FFDCEAF7",
        '"Sto"': "FFCAEEFB",
        '"F"': "FFFBE3D6",
    }

    for cf in list(ws.conditional_formatting):
        touches_header = any(rng.min_row < 20 for rng in cf.sqref.ranges)
        if touches_header:
            sq = str(cf.sqref)
            for r in cf.rules:
                header_cfs.append((sq, _lock_cf_rule_to_rgb(r)))
        else:
            for r in cf.rules:
                if r.type == "containsBlanks":
                    key = ("containsBlanks", None, "")
                else:
                    first_formula = r.formula[0] if r.formula else ""
                    key = (r.type or "", r.operator, first_formula)
                if key not in dept_rules_by_key:
                    rule_copy = _lock_cf_rule_to_rgb(r)
                    if rule_copy.type == "containsBlanks":
                        rule_copy.formula = ["LEN(TRIM(I20))=0"]
                        if rule_copy.dxf and rule_copy.dxf.fill:
                            rule_copy.dxf.fill.bgColor = Color(rgb="FFF2F2F2")
                    elif key[2] in canonical_dept_argb and rule_copy.dxf and rule_copy.dxf.fill:
                        rule_copy.dxf.fill.bgColor = Color(rgb=canonical_dept_argb[key[2]])
                    dept_rules_by_key[key] = rule_copy

    # Guarantee all 10 canonical department rules + blank off-shift rule exist even if omitted in input file
    for dept_formula, argb in canonical_dept_argb.items():
        key = ("cellIs", "equal", dept_formula)
        if key not in dept_rules_by_key:
            dept_rules_by_key[key] = Rule(
                type="cellIs",
                operator="equal",
                formula=[dept_formula],
                dxf=DifferentialStyle(fill=PatternFill(bgColor=Color(rgb=argb))),
            )
    blank_key = ("containsBlanks", None, "")
    if blank_key not in dept_rules_by_key:
        dept_rules_by_key[blank_key] = Rule(
            type="containsBlanks",
            formula=["LEN(TRIM(I20))=0"],
            dxf=DifferentialStyle(fill=PatternFill(bgColor=Color(rgb="FFF2F2F2"))),
        )

    ws.conditional_formatting._cf_rules.clear()
    for sq, rule in header_cfs:
        ws.conditional_formatting.add(sq, rule)

    target_range = f"I20:{last_ltr}193"
    for rule in dept_rules_by_key.values():
        ws.conditional_formatting.add(target_range, rule)


def _configure_hidden_columns(
    ws,
    col_to_slot: Dict[int, int],
    day_sched: DaySchedule,
) -> None:
    """Hide Column B (ID) and time columns outside the day's active shift window."""
    if day_sched.shifts:
        min_slot = min(sh.start_slot for sh in day_sched.shifts)
        max_slot = max(sh.end_slot for sh in day_sched.shifts)
    else:
        min_slot = time_to_slot(8, 30)
        max_slot = time_to_slot(19, 0)

    # Preserve non-time column dimensions (A..H), ensuring B is hidden
    preserved: Dict[str, ColumnDimension] = {}
    for key, dim in list(ws.column_dimensions.items()):
        if dim.min is not None and dim.min < 9 and (dim.max is None or dim.max < 9):
            preserved[key] = dim

    ws.column_dimensions.clear()
    for key, dim in preserved.items():
        ws.column_dimensions[key] = dim

    b_dim = ws.column_dimensions.get("B") or ColumnDimension(ws, index="B", min=2, max=2, width=5.0)
    b_dim.hidden = True
    ws.column_dimensions["B"] = b_dim

    # Unbundle time columns into clean per-column dimensions (width 3.71 matching original)
    for col, slot in sorted(col_to_slot.items()):
        ltr = get_column_letter(col)
        hide = slot < min_slot or slot >= max_slot
        ws.column_dimensions[ltr] = ColumnDimension(
            ws,
            index=ltr,
            min=col,
            max=col,
            width=3.71,
            hidden=hide,
        )


def _populate_day_sheet(
    ws,
    day_sched: DaySchedule,
    all_employees: List[Employee],
    day_index: int,
    paste_row_offset: int = 0,
) -> None:
    """Populate Mon..Sun in-place preserving exact Week 51 styles, formulas, and layout."""
    col_to_slot = _discover_time_columns(ws)
    time_cols = sorted(col_to_slot.keys())
    last_time_col = max(time_cols)
    last_col_ltr = get_column_letter(last_time_col)

    chip_styles = _extract_legend_styles(ws)
    virgin_r = _find_virgin_row_pair(ws, time_cols)

    # Snapshot pristine styles for every column 2..last_time_col on even & odd rows, locked to explicit RGB
    all_cols = list(range(2, last_time_col + 1))
    even_snaps = {c: _snapshot_cell_style(ws.cell(virgin_r, c)) for c in all_cols}
    odd_snaps = {c: _snapshot_cell_style(ws.cell(virgin_r + 1, c)) for c in all_cols}
    for c in all_cols:
        even_snaps[c].fill = _lock_fill_to_rgb(even_snaps[c].fill)
        even_snaps[c].font = _lock_font_to_rgb(even_snaps[c].font)
        odd_snaps[c].fill = _lock_fill_to_rgb(odd_snaps[c].fill)
        odd_snaps[c].font = _lock_font_to_rgb(odd_snaps[c].font)

    # Ensure uniform Arial 8pt and explicit RGB white (#FFFFFFFF) base fill across ALL time columns
    ref_time_font = copy(even_snaps[time_cols[0]].font)
    ref_time_font.color = Color(rgb="FF000000")
    for c in time_cols:
        even_snaps[c].font = copy(ref_time_font)
        even_snaps[c].fill = copy(_PRISTINE_WHITE_FILL)

    # Unmerge any manual note merges in rows >= 20 from previous week
    for rng in list(ws.merged_cells.ranges):
        if rng.min_row >= 20:
            ws.unmerge_cells(str(rng))

    # Clear stray rows beyond 193 if present
    if ws.max_row > 193:
        for r in range(194, ws.max_row + 1):
            ws.row_dimensions[r].hidden = False
            for c in range(1, ws.max_column + 1):
                ws.cell(r, c).value = None

    _consolidate_conditional_formatting(ws, last_time_col)

    # Weekly columns for this day: Start = 8 + day_index*3, End = Start + 1
    w_start_ltr = get_column_letter(8 + day_index * 3)
    w_end_ltr = get_column_letter(9 + day_index * 3)

    # Build ordered list: working shifts first (sorted), then non-working employees
    working_by_id: Dict[int, Shift] = {sh.employee.emp_id: sh for sh in day_sched.shifts}
    ordered_entries: List[Tuple[Optional[Employee], Optional[Shift], bool]] = []
    for sh in day_sched.shifts:
        ordered_entries.append((sh.employee, sh, True))
    for emp in all_employees:
        if emp.emp_id not in working_by_id:
            ordered_entries.append((emp, None, False))

    max_pairs = (192 - 20) // 2 + 1  # 87 employee pairs (rows 20..193)
    for pair_idx in range(max_pairs):
        r_even = 20 + pair_idx * 2
        r_odd = r_even + 1

        # Reset row styles to pristine template snapshot
        for c in all_cols:
            _apply_snapshot(ws.cell(r_even, c), even_snaps[c])
            _apply_snapshot(ws.cell(r_odd, c), odd_snaps[c])

        if pair_idx >= len(ordered_entries):
            # Unused template slot -> clear & hide
            for c in all_cols:
                ws.cell(r_even, c).value = None
                ws.cell(r_odd, c).value = None
            ws.row_dimensions[r_even].hidden = True
            ws.row_dimensions[r_odd].hidden = True
            continue

        emp, shift, is_working_today = ordered_entries[pair_idx]
        assert emp is not None
        # paste report row 9 corresponds to Weekly row 11 -> w_row = paste_row_index + paste_row_offset + 2
        w_row = emp.paste_row_index + paste_row_offset + 2

        ws.row_dimensions[r_even].hidden = not is_working_today
        ws.row_dimensions[r_odd].hidden = not is_working_today
        ws.row_dimensions[r_even].height = None
        ws.row_dimensions[r_odd].height = None

        # Even row metadata columns B..H (exact original formulas)
        ws.cell(r_even, 2).value = f"=Weekly!B{w_row}"
        ws.cell(r_even, 3).value = f"=Weekly!C{w_row}"
        if emp.grade_upper in ("SM", "ASM", "SV"):
            ws.cell(r_even, 3).fill = copy(_LEADER_NAME_FILL)
        ws.cell(r_even, 4).value = "tasks"
        ws.cell(r_even, 5).value = f"=VLOOKUP(B{r_even},Team!$B$4:$E$184,4,FALSE)"
        ws.cell(r_even, 6).value = f"=VLOOKUP(B{r_even},Team!$B$4:$G$184,6,FALSE)"
        ws.cell(r_even, 7).value = f"=Weekly!{w_start_ltr}{w_row}"
        ws.cell(r_even, 8).value = f"=Weekly!{w_end_ltr}{w_row}"

        # Odd sub-row metadata columns B..H (white-on-white helper formulas for AutoFilter)
        ws.cell(r_odd, 2).value = None
        ws.cell(r_odd, 3).value = f"=C{r_even}"
        ws.cell(r_odd, 4).value = f'=IF(COUNTIF(I{r_odd}:{last_col_ltr}{r_odd},"?*")>0,"tasks","")'
        ws.cell(r_odd, 5).value = f"=E{r_even}"
        ws.cell(r_odd, 6).value = f"=F{r_even}"
        ws.cell(r_odd, 7).value = f"=G{r_even}"
        ws.cell(r_odd, 8).value = f"=H{r_even}"

        # Time columns (I .. last_time_col)
        for c in time_cols:
            c_ltr = get_column_letter(c)
            slot = col_to_slot[c]
            even_cell = ws.cell(r_even, c)
            ws.cell(r_odd, c).value = None

            task = shift.assignments.get(slot, "") if (shift is not None and shift.is_working(slot)) else ""

            if task in ("40", "10"):
                # Numeric break value so Total HC's ISTEXT() excludes staff currently on break!
                even_cell.value = int(task)
                if task in chip_styles:
                    fnt, fl = chip_styles[task]
                    even_cell.font = copy(fnt)
                    even_cell.fill = copy(fl)
            elif task in ("R", "FR", "GR", "AD", "RM", "H"):
                even_cell.value = task
                if task in chip_styles:
                    fnt, fl = chip_styles[task]
                    even_cell.font = copy(fnt)
                    even_cell.fill = copy(fl)
            elif shift is not None and not shift.is_working(slot):
                # Outside the (possibly clipped) zoning shift window, e.g. after 20:00 on Fri-Sun
                even_cell.value = ""
            else:
                # Home department or idle CAS working slot: live Excel IF formula referencing
                # the employee's Dept cell ($E{r_even}) on a white theme base fill, so CAS staff
                # display 'CAS' on white by default and updating Dept ($E{r_even}) automatically
                # updates & colors every idle cell for that staff member!
                even_cell.value = (
                    f'=IF(AND(${c_ltr}$12>=$G{r_even},${c_ltr}$12<$H{r_even}),$E{r_even},"")'
                )

    _configure_hidden_columns(ws, col_to_slot, day_sched)
    ws.auto_filter.ref = f"B19:{last_col_ltr}193"


def export_roster_workbook(
    roster: WeekRoster,
    output_path: Union[str, Path],
    source_path: Optional[Union[str, Path]] = None,
) -> Path:
    """Export the zoned weekly roster preserving the exact Week 51 Excel format."""
    out_path = Path(output_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    src_file = Path(source_path or roster.source_path) if (source_path or roster.source_path) else None

    if src_file and src_file.exists():
        probe_wb = openpyxl.load_workbook(src_file, read_only=True)
        has_full_template = REQUIRED_TEMPLATE_SHEETS.issubset(set(probe_wb.sheetnames))
        probe_wb.close()
    else:
        has_full_template = False

    paste_row_offset = 0
    if has_full_template and src_file is not None:
        wb = openpyxl.load_workbook(src_file, data_only=False)
        # Enforce the canonical Office 2023+ workbook theme even if src_file came from an older Excel theme
        if TEMPLATE_PATH.exists():
            tpl_wb = openpyxl.load_workbook(TEMPLATE_PATH, data_only=False)
            if tpl_wb.loaded_theme:
                wb.loaded_theme = tpl_wb.loaded_theme
            tpl_wb.close()
    else:
        if not TEMPLATE_PATH.exists():
            raise FileNotFoundError(f"Master template not found at {TEMPLATE_PATH}")
        wb = openpyxl.load_workbook(TEMPLATE_PATH, data_only=False)
        if src_file and src_file.exists():
            input_wb = openpyxl.load_workbook(src_file, data_only=False)
            expected_hdrs = {"paste report": 8, "Team": 3, "Info": None}
            for sheet_name, exp_hdr in expected_hdrs.items():
                if sheet_name in input_wb.sheetnames and sheet_name in wb.sheetnames:
                    off = _copy_values_into_sheet(input_wb[sheet_name], wb[sheet_name], exp_hdr)
                    if sheet_name == "paste report":
                        paste_row_offset = off
            input_wb.close()

    _fix_weekly_formulas(wb["Weekly"])

    for d_idx, day_name in enumerate(DAYS):
        _populate_day_sheet(
            ws=wb[day_name],
            day_sched=roster.days[day_name],
            all_employees=roster.employees,
            day_index=d_idx,
            paste_row_offset=paste_row_offset,
        )

    wb.save(out_path)
    wb.close()
    return out_path
