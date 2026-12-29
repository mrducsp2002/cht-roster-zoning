"""Template-preserving Excel exporter matching CHT DEC Week 51Roster.xlsx 1:1.

Loads the input workbook itself (when it contains all 12 roster sheets) or falls back
to the bundled `templates/cht_template.xlsx`, preserving the exact Excel theme,
Arial / Aptos Narrow fonts, dotted/thin hour-boundary borders, Row 2-3 priority legend,
Conditional Formatting color scales & department fills, hidden columns/rows, and
live Excel formulas.
"""
from __future__ import annotations

from copy import copy
from dataclasses import dataclass
from datetime import time
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

import openpyxl
from openpyxl.formatting.formatting import ConditionalFormatting
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.dimensions import ColumnDimension

from config import DAYS
from models import DaySchedule, Employee, Shift, WeekRoster, time_to_slot

TEMPLATE_PATH = Path(__file__).parent / "templates" / "cht_template.xlsx"
REQUIRED_TEMPLATE_SHEETS = {"paste report", "Info", "Team", "Weekly", *DAYS, "MH control"}

# Leader First Name highlight fill (matches Mon-Wed C20 pink highlight)
_LEADER_NAME_FILL = PatternFill("solid", fgColor="FFFFE1FF")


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
    """Extract (font, fill) for each task chip in Row 3 of a daily sheet."""
    styles: Dict[str, Tuple[Any, Any]] = {}
    for c in range(14, ws.max_column + 1):
        val = ws.cell(3, c).value
        if val is None:
            continue
        key = str(val).strip().upper()
        if key and key not in styles:
            cell = ws.cell(3, c)
            styles[key] = (copy(cell.font), copy(cell.fill))

    # AD uses the exact same yellow fill + red Arial 8 font as RUN / DEL in Week 51 (e.g. Mon Z52)
    if "AD" not in styles and "RUN" in styles:
        styles["AD"] = (copy(styles["RUN"][0]), copy(styles["RUN"][1]))
    return styles


def _find_virgin_row_pair(ws, time_cols: List[int]) -> int:
    """Find a completely untouched even employee row (20..192) across ALL time columns."""
    for r in range(20, 193, 2):
        c_fill = ws.cell(r, 3).fill
        is_theme_white = bool(
            c_fill
            and c_fill.fgColor
            and c_fill.fgColor.type == "theme"
            and c_fill.fgColor.theme == 0
            and c_fill.fgColor.tint == 0.0
        )
        all_clean_if_formulas = all(
            str(ws.cell(r, c).value or "").startswith("=IF(")
            and ws.cell(r, c).fill
            and ws.cell(r, c).fill.fgColor
            and ws.cell(r, c).fill.fgColor.type == "theme"
            and ws.cell(r, c).fill.fgColor.theme == 0
            and ws.cell(r, c).fill.fgColor.tint == 0.0
            for c in time_cols
        )
        if is_theme_white and all_clean_if_formulas:
            return r
    # Fallback to last template row pair
    return 190


def _consolidate_conditional_formatting(ws, last_time_col: int) -> None:
    """Keep header CFs intact and consolidate fragmented department CFs onto I20:{last_col}193."""
    last_ltr = get_column_letter(last_time_col)
    header_cfs: List[ConditionalFormatting] = []
    dept_rules_by_key: Dict[Tuple[str, Optional[str], str], Any] = {}

    for cf in list(ws.conditional_formatting):
        touches_header = any(rng.min_row < 20 for rng in cf.sqref.ranges)
        if touches_header:
            header_cfs.append(cf)
        else:
            for r in cf.rules:
                if r.type == "containsBlanks":
                    key = ("containsBlanks", None, "")
                else:
                    first_formula = r.formula[0] if r.formula else ""
                    key = (r.type or "", r.operator, first_formula)
                if key not in dept_rules_by_key:
                    rule_copy = copy(r)
                    if rule_copy.type == "containsBlanks":
                        rule_copy.formula = ["LEN(TRIM(I20))=0"]
                    dept_rules_by_key[key] = rule_copy

    ws.conditional_formatting._cf_rules.clear()
    for cf in header_cfs:
        sq = str(cf.sqref)
        for rule in cf.rules:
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

    # Snapshot pristine styles for every column 2..last_time_col on even & odd rows
    all_cols = list(range(2, last_time_col + 1))
    even_snaps = {c: _snapshot_cell_style(ws.cell(virgin_r, c)) for c in all_cols}
    odd_snaps = {c: _snapshot_cell_style(ws.cell(virgin_r + 1, c)) for c in all_cols}
    # Ensure uniform Arial 8pt and pristine white theme=0 base fill across ALL time columns
    ref_time_font = copy(even_snaps[time_cols[0]].font)
    ref_time_font.color = None
    ref_time_fill = copy(even_snaps[time_cols[0]].fill)
    for c in time_cols:
        even_snaps[c].font = copy(ref_time_font)
        even_snaps[c].fill = copy(ref_time_fill)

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
