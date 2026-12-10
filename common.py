"""Helpers."""
from __future__ import annotations

from datetime import date, timedelta

import config


def month_label(d: date) -> str:
    return f"{config.FULL_MONTH_NAMES.get(d.month, d.strftime('%b'))}'{d.strftime('%y')}"


def week_of_month(d: date) -> int:
    """Week 1 = the Mon-Fri week that holds the first weekday of the month (matches all master history)."""
    first = d.replace(day=1)
    while first.weekday() >= 5:
        first += timedelta(days=1)
    monday = lambda x: x - timedelta(days=x.weekday())
    return 1 + (monday(d) - monday(first)).days // 7


def norm(s) -> str:
    return " ".join(str(s if s is not None else "").split()).strip()
