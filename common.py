"""Helpers shared by all reports."""
from __future__ import annotations

from datetime import date, timedelta


def month_label(d: date) -> str:
    """Matches the masters' Month column: Jan'26 ... June'26 July'26 Aug'26 Sep'26 ..."""
    full = {6: "June", 7: "July"}
    return f"{full.get(d.month, d.strftime('%b'))}'{d.strftime('%y')}"


def week_of_month(d: date) -> int:
    """Week 1 = the Mon-Fri week that holds the first weekday of the month (verified on all master history)."""
    first = d.replace(day=1)
    while first.weekday() >= 5:
        first += timedelta(days=1)
    monday = lambda x: x - timedelta(days=x.weekday())
    return 1 + (monday(d) - monday(first)).days // 7


def norm(s) -> str:
    return " ".join(str(s if s is not None else "").split()).strip()


def match(value: str, allowed) -> str | None:
    """Case-insensitive lookup returning the canonical spelling."""
    for a in allowed:
        if value.casefold() == a.casefold():
            return a
    return None
