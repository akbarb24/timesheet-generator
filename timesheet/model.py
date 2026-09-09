from dataclasses import dataclass
from datetime import date


@dataclass
class DayEntry:
    date: date
    tasks: list[str]
    hours: int | float
