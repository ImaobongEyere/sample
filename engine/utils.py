"""
engine/utils.py
───────────────
Shared pure-utility functions used across the engine modules.
No pandas imports here — keep this free of heavy dependencies
so it can be unit-tested cheaply.
"""

import calendar
from datetime import date, timedelta
from typing import Optional

import pandas as pd

from config.settings import Settings


def safe_date(val) -> Optional[date]:
    """
    Coerce a value to a Python date, returning None on failure.
    Accepts: datetime.date, pandas Timestamp, ISO string, NaT, NaN.
    """
    if val is None:
        return None
    if pd.isna(val) if not isinstance(val, date) else False:
        return None
    if isinstance(val, date):
        return val
    try:
        return pd.to_datetime(val).date()
    except Exception:
        return None


def add_months(dt: date, months: int) -> date:
    """
    Add a whole number of calendar months to a date, clamping to the last
    day of the target month when the source day does not exist there.
    E.g. add_months(date(2024, 1, 31), 1) → date(2024, 2, 29)
    """
    month = dt.month - 1 + months
    year  = dt.year + month // 12
    month = month % 12 + 1
    day   = min(dt.day, calendar.monthrange(year, month)[1])
    return date(year, month, day)


def age_band(age, cfg: Settings) -> str:
    """
    Map a numeric age to the PEPFAR standard non-overlapping age band label.
    Returns 'Unknown' for null or non-numeric input.
    """
    if pd.isna(age):
        return "Unknown"
    try:
        age = int(age)
    except (ValueError, TypeError):
        return "Unknown"
    for lo, hi, label in cfg.AGE_BANDS:
        if lo <= age <= hi:
            return label
    return "50+"


def period_folder_name(cohort_start: date, milestone_months: int) -> str:
    """
    Return the subfolder name for a given milestone period.
    e.g. cohort_start=2023-10-01, milestone=3  →  'jan2024'
         cohort_start=2023-11-01, milestone=3  →  'feb2024'
    """
    d = add_months(cohort_start, milestone_months)
    return d.strftime("%b%Y").lower()


def expected_next_appt(last_pickup: Optional[date], arv_months) -> Optional[date]:
    """
    Calculate the expected next appointment date from the last ARV pickup date
    and the number of months of ARV dispensed.
    Returns None if either input is missing.
    """
    if last_pickup is None or pd.isna(arv_months):
        return None
    days = int(arv_months) * 30
    return last_pickup + timedelta(days=days)
