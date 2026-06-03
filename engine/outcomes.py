"""
engine/outcomes.py
──────────────────
Step 4 of the pipeline: classify each client's outcome at every milestone.

When period_lookups are supplied (one RADET per review period), the client's
status is read from the period-specific RADET rather than the baseline snapshot.
A client who is absent from a period RADET is classified IIT.

If no period_lookups are supplied the original single-RADET logic applies
(fallback / backwards-compatible mode).

Priority order (same in both modes)
────────────────────────────────────
  1 — Died / Transferred Out / Stopped Treatment  (status date ≤ milestone)
  2 — Returned to Treatment  (Active Restart, status date ≤ milestone)
  3 — IIT  (28-day rule: days overdue at milestone ≥ IIT_THRESHOLD_DAYS)
  4 — Retained / Active
  5 — Unknown / Unresolved

Added columns (one set per milestone in cfg.MILESTONES)
────────────────────────────────────────────────────────
outcome_Xm        : str   — one of the seven outcome labels
vl_has_result_Xm  : bool  — client has a valid VL result in that period's RADET
vl_suppressed_Xm  : bool  — VL result is below suppression threshold
"""

from datetime import date
from typing import Optional

import pandas as pd

from config.settings import Settings
from engine.utils import safe_date, expected_next_appt


# ─────────────────────────────────────────────────────────────────────────────
# Single-RADET classification (original / fallback)
# ─────────────────────────────────────────────────────────────────────────────

def _classify_one(row: pd.Series, milestone_date: date, cfg: Settings) -> str:
    """Classify a single client at a milestone using the baseline RADET row."""
    raw_status  = str(row[cfg.COL["art_status"]]).strip()
    status_date = safe_date(row[cfg.COL["art_status_date"]])
    next_appt   = row.get("_next_appt")

    if raw_status in ("Died", "Transferred Out", "Stopped Treatment"):
        if status_date and status_date <= milestone_date:
            return cfg.STATUS_MAP[raw_status]

    if raw_status == "Active Restart":
        if status_date and status_date <= milestone_date:
            return cfg.OUTCOME_RTT

    if next_appt and milestone_date > next_appt:
        days_overdue = (milestone_date - next_appt).days
        if days_overdue >= cfg.IIT_THRESHOLD_DAYS:
            if raw_status in ("Active", "Active Restart") and status_date:
                if status_date <= milestone_date:
                    return cfg.OUTCOME_RTT
            return cfg.OUTCOME_IIT

    if raw_status == "Active":
        return cfg.OUTCOME_RETAINED

    if raw_status == "IIT":
        return cfg.OUTCOME_IIT

    if raw_status == "Transferred Out":
        return cfg.OUTCOME_TRANSFER
    if raw_status == "Stopped Treatment":
        return cfg.OUTCOME_STOPPED
    if raw_status == "Died":
        return cfg.OUTCOME_DIED

    return cfg.OUTCOME_UNKNOWN


# ─────────────────────────────────────────────────────────────────────────────
# Period-RADET classification
# ─────────────────────────────────────────────────────────────────────────────

def _classify_from_period(
    period_row: Optional[dict],
    milestone_date: date,
    cfg: Settings,
) -> str:
    """
    Classify outcome using a row from the period-specific RADET.
    A None period_row means the patient was absent from that RADET → IIT.
    """
    if period_row is None:
        return cfg.OUTCOME_IIT

    raw_status  = str(period_row.get(cfg.COL["art_status"], "")).strip()
    status_date = safe_date(period_row.get(cfg.COL["art_status_date"]))
    last_pickup = safe_date(period_row.get(cfg.COL["last_pickup"]))
    arv_months  = period_row.get(cfg.COL["arv_months"])
    next_appt   = expected_next_appt(last_pickup, arv_months)

    if raw_status in ("Died", "Transferred Out", "Stopped Treatment"):
        if status_date and status_date <= milestone_date:
            return cfg.STATUS_MAP[raw_status]

    if raw_status == "Active Restart":
        if status_date and status_date <= milestone_date:
            return cfg.OUTCOME_RTT

    if next_appt and milestone_date > next_appt:
        days_overdue = (milestone_date - next_appt).days
        if days_overdue >= cfg.IIT_THRESHOLD_DAYS:
            if raw_status in ("Active", "Active Restart") and status_date:
                if status_date <= milestone_date:
                    return cfg.OUTCOME_RTT
            return cfg.OUTCOME_IIT

    if raw_status == "Active":
        return cfg.OUTCOME_RETAINED

    if raw_status == "IIT":
        return cfg.OUTCOME_IIT

    if raw_status == "Transferred Out":
        return cfg.OUTCOME_TRANSFER
    if raw_status == "Stopped Treatment":
        return cfg.OUTCOME_STOPPED
    if raw_status == "Died":
        return cfg.OUTCOME_DIED

    return cfg.OUTCOME_UNKNOWN


def _period_vl(
    period_row: Optional[dict],
    cfg: Settings,
    window_start=None,
    window_end=None,
) -> tuple[bool, bool, float]:
    """
    Return (vl_has_result, vl_suppressed, vl_result_numeric) from a period RADET row.
    If window_start and window_end are provided, only count VL if vl_date falls
    within that window (exclusive start, inclusive end).
    """
    if period_row is None:
        return False, False, float("nan")
    vl_num  = pd.to_numeric(period_row.get(cfg.COL["vl_result"]), errors="coerce")
    vl_date = safe_date(period_row.get(cfg.COL["vl_date"]))
    has_vl  = not pd.isna(vl_num) and vl_date is not None

    # If a window is specified, VL date must fall within it
    if has_vl and window_start is not None and window_end is not None:
        has_vl = window_start < vl_date <= window_end

    return has_vl, bool(has_vl and vl_num < cfg.VL_SUPPRESSED_THRESHOLD), float(vl_num) if has_vl else float("nan")


# ─────────────────────────────────────────────────────────────────────────────
# Main entry point
# ─────────────────────────────────────────────────────────────────────────────

def apply_outcomes(
    df: pd.DataFrame,
    cfg: Settings,
    period_lookups: Optional[dict[int, dict]] = None,
) -> pd.DataFrame:
    """
    Apply outcome classification at every milestone for every client.

    Parameters
    ----------
    df             : output of classify_vl()
    cfg            : Settings
    period_lookups : {milestone: {patient_id: row_dict}} from load_all_periods().
                     When supplied, each milestone uses the corresponding period
                     RADET.  When None, falls back to single-RADET logic.

    Returns
    -------
    DataFrame with outcome_Xm, vl_has_result_Xm, vl_suppressed_Xm columns added.
    """
    df = df.copy()
    milestones_asc = sorted(cfg.MILESTONES)

    for idx, m in enumerate(milestones_asc):
        milestone_col = f"milestone_{m}m"
        outcome_col   = f"outcome_{m}m"
        vl_res_col    = f"vl_has_result_{m}m"
        vl_sup_col    = f"vl_suppressed_{m}m"
        vl_num_col    = f"vl_result_numeric_{m}m"

        due_mask = df[milestone_col].apply(
            lambda d: d is not None and d <= cfg.ref_date
        )

        df[outcome_col] = cfg.OUTCOME_NOT_DUE
        df[vl_res_col]  = False
        df[vl_sup_col]  = False
        df[vl_num_col]  = float("nan")

        lookup = (period_lookups or {}).get(m)

        if lookup is not None:
            # ── Period-RADET mode ────────────────────────────────────────────
            pid_col = cfg.COL["patient_id"]

            # VL window: previous milestone date → current milestone date
            prev_m          = milestones_asc[idx - 1] if idx > 0 else None
            prev_ms_col     = f"milestone_{prev_m}m" if prev_m else None

            def _classify(row, _lookup=lookup, _ms_col=milestone_col):
                pid = str(row[pid_col])
                return _classify_from_period(_lookup.get(pid), row[_ms_col], cfg)

            df.loc[due_mask, outcome_col] = df.loc[due_mask].apply(_classify, axis=1)

            def _vl(row, _lookup=lookup, _ms_col=milestone_col, _prev_col=prev_ms_col):
                pid          = str(row[pid_col])
                window_end   = row[_ms_col]
                window_start = row[_prev_col] if _prev_col and _prev_col in row.index else row["_cohort_start"]
                has_vl, suppressed, vl_num = _period_vl(_lookup.get(pid), cfg, window_start, window_end)
                return pd.Series({vl_res_col: has_vl, vl_sup_col: suppressed, vl_num_col: vl_num})

            vl_df = df.loc[due_mask].apply(_vl, axis=1)
            df.loc[due_mask, vl_res_col] = vl_df[vl_res_col]
            df.loc[due_mask, vl_sup_col] = vl_df[vl_sup_col]
            df.loc[due_mask, vl_num_col] = vl_df[vl_num_col]

        # else: period folder was empty or unavailable for this milestone.
        #       Leave outcome as "Not yet due" — baseline data must never be
        #       used to classify a milestone whose period RADET is missing.

    return df
