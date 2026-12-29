"""CLI entry point for the CHT Roster Zoning Generator.

Usage:
    .venv/bin/python main.py --input "/path/to/roster.xlsx" [--output "/path/to/output.xlsx"]
"""
from __future__ import annotations

import argparse
from pathlib import Path
from typing import Dict

from config import DAYS, DayConfig, default_day_configs
from exporter import export_roster_workbook
from models import WeekRoster
from parser import parse_roster_workbook
from scheduler import schedule_week


def print_summary(roster: WeekRoster, day_configs: Dict[str, DayConfig]) -> None:
    """Print a concise per-day coverage and warning summary to stdout."""
    print("\n=== CHT Roster Zoning Summary ===")
    total_warnings = 0
    for day_name in DAYS:
        ds = roster.days[day_name]
        cfg = day_configs[day_name]
        staff_count = len(ds.shifts)
        cas_count = sum(1 for sh in ds.shifts if sh.employee.is_casual)
        hb_count = sum(1 for sh in ds.shifts if sh.employee.dept_upper == "HB")
        warn_count = len(ds.warnings)
        total_warnings += warn_count

        # Verify hourly min coverage across trading hours
        r_ok = all(
            all(ds.count_task(h * 4 + q, "R") >= cfg.register_targets.get(h, 0) for q in range(4))
            for h in cfg.trading_hours
        )
        fr_ok = all(
            all(ds.count_task(h * 4 + q, "FR") >= cfg.fr_targets.get(h, 0) for q in range(4))
            for h in cfg.trading_hours
        )
        gr_ok = all(
            all(ds.count_task(h * 4 + q, "GR") >= cfg.gr_targets.get(h, 0) for q in range(4))
            for h in cfg.trading_hours
        )
        rm_ok = all(
            all(ds.count_task(h * 4 + q, "RM") >= cfg.rm_targets.get(h, 0) for q in range(4))
            for h in cfg.trading_hours
        )
        status = "OK" if warn_count == 0 else f"{warn_count} warning(s)"
        print(
            f"  {day_name} ({ds.date_label:>10}): {staff_count:2d} staff "
            f"(CAS={cas_count}, HB={hb_count}) | "
            f"R={'OK' if r_ok else 'SHORT'} FR={'OK' if fr_ok else 'SHORT'} "
            f"GR={'OK' if gr_ok else 'SHORT'} RM={'OK' if rm_ok else 'SHORT'} | {status}"
        )
        for w in ds.warnings:
            print(f"      [WARN] {w.message}")

    print(f"\nTotal warnings across week: {total_warnings}")


def main() -> None:
    ap = argparse.ArgumentParser(description="Generate automated daily zoning for CHT rosters.")
    ap.add_argument(
        "--input",
        "-i",
        required=True,
        help="Path to input Excel workbook containing 'paste report' and 'Team' sheets.",
    )
    ap.add_argument(
        "--output",
        "-o",
        default=None,
        help="Path for generated .xlsx file (default: <input_stem>_zoned.xlsx in ./output/).",
    )
    args = ap.parse_args()

    in_path = Path(args.input).expanduser().resolve()
    if not in_path.exists():
        raise FileNotFoundError(f"Input file not found: {in_path}")

    if args.output:
        out_path = Path(args.output).expanduser().resolve()
    else:
        out_path = Path(__file__).parent / "output" / f"{in_path.stem}_zoned.xlsx"

    configs = default_day_configs()
    roster = parse_roster_workbook(in_path)
    schedule_week(roster, configs)
    saved = export_roster_workbook(roster, out_path, source_path=in_path)

    print_summary(roster, configs)
    print(f"\nSaved zoned workbook to: {saved}")


if __name__ == "__main__":
    main()

