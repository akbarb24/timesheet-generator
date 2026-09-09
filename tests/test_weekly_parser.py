from datetime import date
from pathlib import Path

import pytest

from timesheet.weekly_parser import parse_weekly

WEEKLY_DIR = Path(__file__).resolve().parent.parent / "weekly-reports"


def test_parse_weekly_finds_three_people():
    data = parse_weekly(WEEKLY_DIR / "DKatalis_PHBank_WeeklyStatusReport_20260907.docx")
    assert set(data.keys()) == {
        "Nowo Adi Suryo",
        "Enjang Akbar Binaji",
        "I Made Budi Dharma Wipraja",
    }


def test_multi_task_day_has_three_bullets():
    data = parse_weekly(WEEKLY_DIR / "DKatalis_PHBank_WeeklyStatusReport_20260907.docx")
    entry = data["Nowo Adi Suryo"][date(2026, 8, 31)]
    assert len(entry.tasks) == 3
    assert "ACE Ad-hoc Refinement" in entry.tasks[0]


def test_annual_leave_day():
    data = parse_weekly(WEEKLY_DIR / "DKatalis_PHBank_WeeklyStatusReport_20260907.docx")
    entry = data["I Made Budi Dharma Wipraja"][date(2026, 9, 4)]
    assert entry.tasks == ["Annual Leave"]
    assert entry.hours == 0


def test_hours_from_total_row():
    data = parse_weekly(WEEKLY_DIR / "DKatalis_PHBank_WeeklyStatusReport_20260831.docx")
    assert data["Nowo Adi Suryo"][date(2026, 8, 24)].hours == 8


def test_all_parsed_dates_are_weekdays():
    for docx_file in WEEKLY_DIR.glob("DKatalis_PHBank_WeeklyStatusReport_*.docx"):
        data = parse_weekly(docx_file)
        for person, days in data.items():
            for d in days:
                assert d.weekday() < 5, f"{docx_file.name}: {person} has weekend date {d}"
