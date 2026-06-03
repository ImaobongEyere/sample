"""
engine/cache.py
───────────────
Incremental run cache — tracks which cohorts have been processed and
which milestones were completed. Allows subsequent runs to skip cohorts
that are already up to date.

Cache layout
────────────
output/cache/
    state.json              — processing state per cohort
    {YYYY-MM}.parquet       — cached DataFrame per cohort
"""

import json
from datetime import date
from pathlib import Path

import pandas as pd

_STATE_FILE = "state.json"


def cache_dir(output_dir: Path) -> Path:
    d = output_dir / "cache"
    d.mkdir(parents=True, exist_ok=True)
    return d


def load_state(output_dir: Path) -> dict:
    """Load state.json — returns {} if not found."""
    path = cache_dir(output_dir) / _STATE_FILE
    if path.exists():
        with open(path) as f:
            return json.load(f)
    return {}


def save_state(output_dir: Path, state: dict):
    """Persist state.json."""
    path = cache_dir(output_dir) / _STATE_FILE
    with open(path, "w") as f:
        json.dump(state, f, indent=2)


def milestones_due(cohort_start: date, ref_date: date, milestones: list[int]) -> list[int]:
    """Return milestones (in months) that are due as of ref_date."""
    from engine.utils import add_months
    return [m for m in milestones if add_months(cohort_start, m) <= ref_date]


def needs_processing(
    cohort_key: str,
    due: list[int],
    state: dict,
) -> bool:
    """
    Return True if this cohort needs to be (re)processed.

    Reasons to process:
    - Never processed before
    - New milestones are now due that weren't completed last run
    """
    if cohort_key not in state:
        return True
    completed = state[cohort_key].get("milestones_completed", [])
    return sorted(due) != sorted(completed)


def save_cohort_cache(output_dir: Path, cohort_key: str, df: pd.DataFrame):
    """Save cohort DataFrame to parquet cache."""
    path = cache_dir(output_dir) / f"{cohort_key}.parquet"
    df.to_parquet(path, index=False)


def load_cohort_cache(output_dir: Path, cohort_key: str) -> pd.DataFrame:
    """Load cohort DataFrame from parquet cache."""
    path = cache_dir(output_dir) / f"{cohort_key}.parquet"
    if path.exists():
        return pd.read_parquet(path)
    return pd.DataFrame()


def update_state(
    state: dict,
    cohort_key: str,
    milestones_completed: list[int],
    ref_date: date,
):
    """Update state entry for a cohort."""
    state[cohort_key] = {
        "processed_at":        ref_date.isoformat(),
        "milestones_completed": sorted(milestones_completed),
    }
