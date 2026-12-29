"""Streamlit web UI for the CHT Roster Zoning Generator.

Run locally:
    .venv/bin/streamlit run app.py
"""
from __future__ import annotations

import tempfile
from pathlib import Path
from typing import Dict

import pandas as pd
import streamlit as st

from config import DARK_FILL_TASKS, DAYS, DayConfig, default_day_configs, get_task_color
from exporter import export_roster_workbook
from models import DaySchedule, slot_to_ampm, slot_to_str
from parser import parse_roster_workbook
from scheduler import schedule_week

st.set_page_config(page_title="CHT Roster Zoning Generator", layout="wide")
st.title("CHT Roster Zoning Generator")
st.caption(
    "Upload a weekly roster workbook containing `paste report` and `Team`, "
    "optionally adjust hourly targets, preview daily zoning, and download the formatted `.xlsx`."
)

uploaded = st.file_uploader("Upload Roster Excel (.xlsx)", type=["xlsx"])

# Initialize editable day configs in session state
if "day_configs" not in st.session_state:
    st.session_state.day_configs = default_day_configs()

day_configs: Dict[str, DayConfig] = st.session_state.day_configs

with st.expander("Customize Hourly Targets (R / FR / GR / RM / AD)", expanded=False):
    sel_cfg_day = st.selectbox("Select day to customize", DAYS, key="cfg_day_select")
    cfg = day_configs[sel_cfg_day]
    col1, col2 = st.columns(2)
    with col1:
        open_h = st.number_input("Open Hour (24h)", min_value=7, max_value=14, value=cfg.open_hour, key=f"open_{sel_cfg_day}")
    with col2:
        close_h = st.number_input("Close Hour (24h)", min_value=15, max_value=23, value=cfg.close_hour, key=f"close_{sel_cfg_day}")

    cfg.open_hour = int(open_h)
    cfg.close_hour = int(close_h)

    end_default = cfg.zoning_end_hour if cfg.zoning_end_hour is not None else 0
    end_h = st.number_input(
        "Zoning ends at hour (24h, staff leave; 0 = use rostered shift end)",
        min_value=0,
        max_value=24,
        value=end_default,
        key=f"zend_{sel_cfg_day}",
    )
    cfg.zoning_end_hour = int(end_h) if int(end_h) > 0 else None

    rows = []
    for h in range(cfg.open_hour, cfg.close_hour):
        rows.append(
            {
                "Hour": f"{h:02d}:00",
                "R": cfg.register_targets.get(h, 1),
                "FR": cfg.fr_targets.get(h, 1),
                "GR": cfg.gr_targets.get(h, 1),
                "RM": cfg.rm_targets.get(h, 1),
                "AD": h in cfg.ad_hours,
            }
        )
    edited_df = st.data_editor(pd.DataFrame(rows), hide_index=True, use_container_width=True, key=f"editor_{sel_cfg_day}")
    cfg.register_targets = {int(r["Hour"].split(":")[0]): int(r["R"]) for _, r in edited_df.iterrows()}
    cfg.fr_targets = {int(r["Hour"].split(":")[0]): int(r["FR"]) for _, r in edited_df.iterrows()}
    cfg.gr_targets = {int(r["Hour"].split(":")[0]): int(r["GR"]) for _, r in edited_df.iterrows()}
    cfg.rm_targets = {int(r["Hour"].split(":")[0]): int(r["RM"]) for _, r in edited_df.iterrows()}
    cfg.ad_hours = [int(r["Hour"].split(":")[0]) for _, r in edited_df.iterrows() if bool(r["AD"])]

    if st.button("Reset all days to CHT defaults"):
        st.session_state.day_configs = default_day_configs()
        st.rerun()


def _day_to_dataframe(day_sched: DaySchedule, cfg: DayConfig) -> pd.DataFrame:
    if not day_sched.shifts:
        return pd.DataFrame()
    min_slot = min(min(sh.start_slot for sh in day_sched.shifts), cfg.open_hour * 4)
    max_slot = max(max(sh.end_slot for sh in day_sched.shifts), cfg.close_hour * 4)

    records = []
    for sh in day_sched.shifts:
        emp = sh.employee
        row = {
            "Name": emp.first_name,
            "Dept": emp.dept_upper,
            "Type": emp.contract_upper,
            "Grade": emp.grade_upper,
            "Shift": f"{slot_to_ampm(sh.start_slot)} - {slot_to_ampm(sh.end_slot)}",
        }
        for s in range(min_slot, max_slot):
            row[slot_to_str(s)] = sh.assignments.get(s, "") if sh.is_working(s) else ""
        records.append(row)
    return pd.DataFrame(records)


def _style_cell(val: object) -> str:
    s = str(val).strip()
    if not s:
        return ""
    color = get_task_color(s)
    if color == "FFFFFF":
        return ""
    fg = "#FFFFFF" if s.upper() in DARK_FILL_TASKS else "#000000"
    return f"background-color: #{color}; color: {fg}; font-weight: 600;"


if uploaded is not None:
    with tempfile.TemporaryDirectory() as tmpdir:
        in_path = Path(tmpdir) / uploaded.name
        in_path.write_bytes(uploaded.getvalue())

        roster = parse_roster_workbook(in_path)
        schedule_week(roster, day_configs)

        out_name = f"{Path(uploaded.name).stem}_zoned.xlsx"
        out_path = Path(tmpdir) / out_name
        export_roster_workbook(roster, out_path, source_path=in_path)
        excel_bytes = out_path.read_bytes()

    total_warnings = sum(len(roster.days[d].warnings) for d in DAYS)
    c1, c2, c3 = st.columns([2, 1, 1])
    with c1:
        st.download_button(
            label=f"Download {out_name}",
            data=excel_bytes,
            file_name=out_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )
    with c2:
        st.metric("Total Employees", len(roster.employees))
    with c3:
        st.metric("Coverage Warnings", total_warnings)

    tabs = st.tabs([f"{d} ({roster.days[d].date_label})" for d in DAYS])
    for tab, day_name in zip(tabs, DAYS):
        with tab:
            ds = roster.days[day_name]
            cfg = day_configs[day_name]
            if ds.warnings:
                for w in ds.warnings:
                    st.warning(w.message)
            else:
                st.success(f"All R, FR, GR, RM, and AD targets covered for {day_name} ({cfg.open_hour:02d}:00–{cfg.close_hour:02d}:00).")

            df = _day_to_dataframe(ds, cfg)
            if df.empty:
                st.info("No staff rostered on this day.")
            else:
                time_cols = [c for c in df.columns if ":" in c]
                styled = df.style.map(_style_cell, subset=time_cols)
                st.dataframe(styled, use_container_width=True, height=520)
else:
    st.info("Upload an Excel workbook (e.g., `CHT DEC Week 51Roster.xlsx`) to generate the zoned roster.")

