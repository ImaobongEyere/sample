"""
engine/cohort.py
────────────────
Step 2 of the pipeline: assign each client to their permanent monthly cohort,
calculate the four individual milestone dates, apply PEPFAR age banding,
and filter to the guideline cohort window (Oct 2023 – Sep 2026).

The cohort label is derived from the month and year of ART initiation and
never changes — it is the stable denominator that makes longitudinal
measurement possible.
"""

import pandas as pd

from config.settings import Settings
from engine.utils import safe_date, add_months, age_band, expected_next_appt


def build_cohorts(df: pd.DataFrame, cfg: Settings) -> pd.DataFrame:
    """
    Enrich the validated RADET DataFrame with cohort and milestone columns.

    Added columns
    -------------
    _art_start      : date  — parsed ART start date
    _last_pickup    : date  — parsed last ARV pickup date
    _arv_days       : int   — ARV months × 30
    _next_appt      : date  — expected next appointment
    cohort_month    : str   — 'YYYY-MM' (permanent cohort key)
    cohort_label    : str   — 'Mon YYYY' (display label)
    milestone_Xm    : date  — individual milestone date per client (X ∈ {3,6,12,24})
    age_band        : str   — PEPFAR standard age band
    sex             : str   — title-cased, nulls → 'Unknown'
    pregnancy_status: str   — nulls → 'N/A'
    is_transfer_in  : bool  — heuristic from ART Enrollment Setting
    """
    df = df.copy()

    # ── Parse key date/numeric fields into typed columns ───────────────────
    df["_art_start"]   = df[cfg.COL["art_start"]].apply(safe_date)
    df["_last_pickup"] = df[cfg.COL["last_pickup"]].apply(safe_date)
    df["_arv_days"]    = pd.to_numeric(df[cfg.COL["arv_months"]], errors="coerce") * 30
    df["_next_appt"]   = df.apply(
        lambda r: expected_next_appt(r["_last_pickup"], r[cfg.COL["arv_months"]]),
        axis=1,
    )

    # ── Determine transfer-in early (needed for cohort start date logic) ───
    df["is_transfer_in"] = (
        df[cfg.COL["transfer_in"]]
        .astype(str)
        .str.contains("transfer", case=False, na=False)
    )

    # ── Cohort start date: Transfer In → Date of Registration, else ART Start
    reg_col = cfg.COL.get("reg_date")
    if reg_col and reg_col in df.columns:
        df["_reg_date"] = df[reg_col].apply(safe_date)
    else:
        df["_reg_date"] = None

    def _to_date(val):
        """Normalise Timestamp or date → datetime.date, or None."""
        if val is None or (isinstance(val, float) and pd.isna(val)):
            return None
        return val.date() if hasattr(val, "date") else val

    df["_cohort_start"] = df.apply(
        lambda r: _to_date(r["_reg_date"]) if r["is_transfer_in"] and r["_reg_date"] is not None
                  else _to_date(r["_art_start"]),
        axis=1,
    )

    # ── Cohort labels ──────────────────────────────────────────────────────
    df["cohort_month"] = df["_cohort_start"].apply(
        lambda d: d.strftime("%Y-%m") if d else None
    )
    df["cohort_label"] = df["_cohort_start"].apply(
        lambda d: d.strftime("%b %Y") if d else None
    )

    # ── Filter to guideline cohort window ─────────────────────────────────
    df = df[
        df["_cohort_start"].apply(
            lambda d: d is not None and cfg.COHORT_START <= (d.date() if hasattr(d, "date") else d) <= cfg.COHORT_END
        )
    ].copy()

    # ── Milestone dates (per client, from their cohort start date) ─────────
    for m in cfg.MILESTONES:
        df[f"milestone_{m}m"] = df["_cohort_start"].apply(
            lambda d, _m=m: add_months(d, _m) if d else None
        )

    # ── Disaggregation fields ──────────────────────────────────────────────
    df["age_band"] = df[cfg.COL["age"]].apply(lambda a: age_band(a, cfg))

    df["sex"] = (
        df[cfg.COL["sex"]].astype(str).str.strip().str.title().replace("Nan", "Unknown")
    )

    df["pregnancy_status"] = df[cfg.COL["pregnancy"]].fillna("N/A")

    return df.reset_index(drop=True)
