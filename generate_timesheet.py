#!/usr/bin/env python3
import argparse
import re
import sys
from datetime import date, datetime, timedelta
from pathlib import Path

from timesheet.model import DayEntry
from timesheet.period import format_output_filename, resolve_period
from timesheet.renderer import render_timesheet
from timesheet.weekly_parser import parse_weekly

FILENAME_RE = re.compile(r"DKatalis_PHBank_WeeklyStatusReport_(\d{8})\.docx$", re.I)
_MONTH_ABBR = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]


def _parse_args(argv=None):
    p = argparse.ArgumentParser(description="Generate Monthly Timesheet .docx from Weekly Status Reports.")
    p.add_argument("--period", help="YYYY-MM, e.g. 2026-08 -> 10 Aug .. 9 Sep")
    p.add_argument("--start", help="Override period start, YYYY-MM-DD")
    p.add_argument("--end", help="Override period end, YYYY-MM-DD")
    p.add_argument("--weekly", default="./weekly-reports", help="Folder with weekly report .docx files")
    p.add_argument("--template", default="./templates/timesheet_template.docx", help="Template .docx path")
    p.add_argument("--out", default="./output", help="Output folder")
    p.add_argument("--members", help="Comma-separated names to lock roster & order")
    p.add_argument("--recursive", action="store_true", help="Scan --weekly folder recursively")
    p.add_argument("-v", "--verbose", action="store_true")
    args = p.parse_args(argv)

    if args.start and args.end:
        start = datetime.strptime(args.start, "%Y-%m-%d").date()
        end = datetime.strptime(args.end, "%Y-%m-%d").date()
    elif args.period:
        start, end = resolve_period(args.period)
    else:
        p.error("either --period or both --start/--end are required")
    args.start_date = start
    args.end_date = end
    return args


def _discover_files(weekly_dir: Path, start: date, end: date, recursive: bool) -> list[tuple[date, Path]]:
    pattern = "**/*.docx" if recursive else "*.docx"
    lo = start - timedelta(days=7)
    hi = end + timedelta(days=10)
    found = []
    for f in weekly_dir.glob(pattern):
        m = FILENAME_RE.search(f.name)
        if not m:
            continue
        report_date = datetime.strptime(m.group(1), "%Y%m%d").date()
        if lo <= report_date <= hi:
            found.append((report_date, f))
    found.sort(key=lambda t: t[0])
    return found


def _format_day_range(d1: date, d2: date) -> str:
    if d1.month == d2.month:
        return f"{d1.day}–{d2.day} {_MONTH_ABBR[d1.month - 1]}"
    return f"{d1.day} {_MONTH_ABBR[d1.month - 1]}–{d2.day} {_MONTH_ABBR[d2.month - 1]}"


def main(argv=None) -> int:
    args = _parse_args(argv)
    start, end = args.start_date, args.end_date

    template_path = Path(args.template)
    if not template_path.exists():
        print(f"ERROR: template not found: {template_path}", file=sys.stderr)
        return 1

    weekly_dir = Path(args.weekly)
    if not weekly_dir.is_dir():
        print(f"ERROR: weekly folder not found: {weekly_dir}", file=sys.stderr)
        return 1

    candidates = _discover_files(weekly_dir, start, end, args.recursive)
    if not candidates:
        print(f"ERROR: no weekly report files matching the naming pattern found in {weekly_dir}", file=sys.stderr)
        return 1

    merged: dict[str, dict[date, DayEntry]] = {}
    order: list[str] = []
    used_files: list[tuple[date, Path, list[date]]] = []
    source_of: dict[tuple[str, date], tuple[date, Path]] = {}

    for report_date, path in candidates:
        try:
            parsed = parse_weekly(path)
        except Exception as exc:
            print(f"WARNING: failed to parse {path.name}: {exc}", file=sys.stderr)
            continue

        contributed_dates: set[date] = set()
        for name, days in parsed.items():
            if name not in order:
                order.append(name)
            merged.setdefault(name, {})
            for d, entry in days.items():
                if not (start <= d <= end):
                    continue
                contributed_dates.add(d)
                key = (name, d)
                prev = source_of.get(key)
                if prev is not None and prev[0] > report_date:
                    continue
                if prev is not None and prev[0] != report_date:
                    print(
                        f"WARNING: {name} on {d} overridden by newer report "
                        f"{path.name} (was from {prev[1].name})",
                        file=sys.stderr,
                    )
                merged[name][d] = entry
                source_of[key] = (report_date, path)

        if contributed_dates:
            used_files.append((report_date, path, sorted(contributed_dates)))
        if args.verbose:
            print(f"Parsed {path.name}: {', '.join(parsed.keys())}")

    if not merged:
        print("ERROR: no usable data parsed from any weekly report", file=sys.stderr)
        return 1

    people = [m.strip() for m in args.members.split(",")] if args.members else order

    out_dir = Path(args.out)
    out_filename = format_output_filename(start, end)
    out_path = out_dir / out_filename

    summary = render_timesheet(template_path, out_path, start, end, people, merged)

    all_covered: set[date] = set()
    for days in merged.values():
        all_covered.update(days.keys())
    weekdays = []
    d = start
    while d <= end:
        if d.weekday() < 5:
            weekdays.append(d)
        d += timedelta(days=1)
    missing = sorted(set(weekdays) - all_covered)

    total_days = (end - start).days + 1
    print(f"Periode : {start.day} {_MONTH_ABBR[start.month - 1]} {start.year} – "
          f"{end.day} {_MONTH_ABBR[end.month - 1]} {end.year} ({total_days} hari)")
    print(f"File weekly terpakai: {len(used_files)}")
    for report_date, path, dates in used_files:
        tag = report_date.strftime("%Y%m%d")
        print(f"  ✓ {tag} ({_format_day_range(dates[0], dates[-1])})")

    i = 0
    while i < len(missing):
        j = i
        while j + 1 < len(missing) and (missing[j + 1] - missing[j]).days <= 3:
            j += 1
        span = missing[i : j + 1]
        print(f"  ⚠ Minggu {_format_day_range(span[0], span[-1])} belum ada weekly report "
              f"→ {len(span)} hari jadi N/A")
        i = j + 1

    print()
    name_width = max((len(n) for n in people), default=0)
    for name in people:
        total_hours, workdays, na_days = summary[name]
        hours_text = int(total_hours) if float(total_hours).is_integer() else total_hours
        print(f"{name.ljust(name_width)} : {hours_text}h  ({workdays} hari kerja, {na_days} hari N/A)")

    print(f"\nOutput: {out_path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
