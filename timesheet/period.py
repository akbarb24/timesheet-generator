import re
from datetime import date, timedelta

_MONTHS = [
    "January", "February", "March", "April", "May", "June",
    "July", "August", "September", "October", "November", "December",
]
_MONTHS_ABBR = [m[:3] for m in _MONTHS]

_PERIOD_RE = re.compile(r"^(\d{4})-(\d{2})$")


def resolve_period(period: str) -> tuple[date, date]:
    """'2026-08' -> (date(2026,8,10), date(2026,9,9))"""
    m = _PERIOD_RE.match(period.strip())
    if not m:
        raise ValueError(f"Invalid --period {period!r}, expected format YYYY-MM")
    year, month = int(m.group(1)), int(m.group(2))
    if not 1 <= month <= 12:
        raise ValueError(f"Invalid month in --period {period!r}")
    start = date(year, month, 10)
    if month == 12:
        next_year, next_month = year + 1, 1
    else:
        next_year, next_month = year, month + 1
    end = date(next_year, next_month, 10) - timedelta(days=1)
    return start, end


def format_header(start: date, end: date) -> str:
    """(date(2026,8,10), date(2026,9,9)) -> '10 August 2026 – 9 September 2026'"""
    def fmt(d: date) -> str:
        return f"{d.day} {_MONTHS[d.month - 1]} {d.year}"
    return f"{fmt(start)} – {fmt(end)}"


def format_date_cell(d: date) -> str:
    """date(2026,8,1) -> '01-Aug-26'"""
    return f"{d.day:02d}-{_MONTHS_ABBR[d.month - 1]}-{d.year % 100:02d}"


def format_output_filename(start: date, end: date) -> str:
    """(date(2026,8,10), date(2026,9,9)) -> 'Monthly_Timesheet_10_Aug_to_09_Sep_26.docx'"""
    return (
        f"Monthly_Timesheet_{start.day:02d}_{_MONTHS_ABBR[start.month - 1]}"
        f"_to_{end.day:02d}_{_MONTHS_ABBR[end.month - 1]}_{end.year % 100:02d}.docx"
    )
