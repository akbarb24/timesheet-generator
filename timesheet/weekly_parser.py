import re
from datetime import date, datetime
from pathlib import Path

from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph

from .model import DayEntry

_START_MARKER = "Planned Tasks Accomplished"
_END_MARKER = "Unplanned Tasks Accomplished"
_GRADE_SUFFIX_RE = re.compile(r"\s*\((AP|SP|PM|[A-Z]{1,3})\)\s*$")
_DATE_RE = re.compile(r"(\d{1,2})\s+([A-Za-z]{3,9})\s+(\d{4})")
_HOURS_RE = re.compile(r"(\d+(?:\.\d+)?)\s*h", re.I)
_PLAIN_NUM_RE = re.compile(r"(\d+(?:\.\d+)?)")


def _clean_name(raw: str) -> str:
    text = re.sub(r"\s+", " ", raw).strip()
    text = _GRADE_SUFFIX_RE.sub("", text).strip()
    return text


def _parse_date(text: str) -> date:
    m = _DATE_RE.search(text)
    if not m:
        raise ValueError(f"cannot parse date from day cell {text!r}")
    day = int(m.group(1))
    month = datetime.strptime(m.group(2)[:3], "%b").month
    year = int(m.group(3))
    return date(year, month, day)


def _parse_hours(text: str) -> int | float:
    m = _HOURS_RE.search(text)
    if not m:
        m = _PLAIN_NUM_RE.search(text)
    if not m:
        raise ValueError(f"cannot parse hours from effort cell {text!r}")
    val = float(m.group(1))
    return int(val) if val.is_integer() else val


def _parse_person_table(table: Table) -> dict[date, DayEntry]:
    groups: list[tuple[str, list]] = []
    for row in table.rows:
        cells = row.cells
        col0 = cells[0].text
        col2 = cells[2].text.strip() if len(cells) > 2 else ""
        if col0.strip().lower() == "day" or col2.lower() == "efforts":
            continue  # header row
        if col0.strip() == "":
            continue  # Grand Total / blank row
        if groups and groups[-1][0] == col0:
            groups[-1][1].append(row)
        else:
            groups.append((col0, [row]))

    entries: dict[date, DayEntry] = {}
    for key, group_rows in groups:
        day = _parse_date(key)
        tasks: list[str] = []
        total_hours = None
        fallback_hours: list[int | float] = []
        for row in group_rows:
            cells = row.cells
            task_text = cells[1].text.strip()
            if task_text.lower() == "total":
                total_hours = _parse_hours(cells[2].text)
            else:
                tasks.extend(p.text.strip() for p in cells[1].paragraphs if p.text.strip())
                fallback_hours.append(_parse_hours(cells[2].text))
        hours = total_hours if total_hours is not None else sum(fallback_hours)
        entries[day] = DayEntry(date=day, tasks=tasks, hours=hours)
    return entries


def parse_weekly(path: Path) -> dict[str, dict[date, DayEntry]]:
    """Parse a Weekly Status Report .docx -> {person_name: {date: DayEntry}}."""
    doc = Document(str(path))
    active = False
    current_name: str | None = None
    result: dict[str, dict[date, DayEntry]] = {}

    for child in doc.element.body.iterchildren():
        tag = child.tag.split("}")[-1]
        if tag == "p":
            text = Paragraph(child, doc).text.strip()
            if text == _START_MARKER:
                active = True
                current_name = None
                continue
            if text == _END_MARKER:
                active = False
                current_name = None
                continue
            if active and text:
                current_name = _clean_name(text)
        elif tag == "tbl":
            if active and current_name:
                table = Table(child, doc)
                try:
                    day_entries = _parse_person_table(table)
                except ValueError as exc:
                    raise ValueError(f"{path.name}: {current_name}: {exc}") from exc
                result.setdefault(current_name, {})
                result[current_name].update(day_entries)

    if not result:
        raise ValueError(
            f"{path.name}: '{_START_MARKER}' section not found or contained no data"
        )
    return result
