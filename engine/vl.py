"""
engine/vl.py
────────────
Step 3 of the pipeline: classify each client's viral load status.

Added columns
-------------
vl_result_numeric : float  — numeric VL result (c/mL), NaN if absent/unparseable
vl_date_clean     : date   — parsed VL result date, None if absent
vl_has_result     : bool   — True when both a valid numeric result and date exist
vl_suppressed     : bool   — True when vl_has_result AND result < VL_SUPPRESSED_THRESHOLD

PEPFAR TX_PVLS definition: suppressed = < 1,000 c/mL on a valid, documented result.
"""

import pandas as pd

from config.settings import Settings
from engine.utils import safe_date


def classify_vl(df: pd.DataFrame, cfg: Settings) -> pd.DataFrame:
    """
    Enrich the cohort DataFrame with viral load status columns.

    Parameters
    ----------
    df  : pd.DataFrame — output of build_cohorts()
    cfg : Settings

    Returns
    -------
    pd.DataFrame with vl_result_numeric, vl_date_clean, vl_has_result, vl_suppressed added.
    """
    df = df.copy()

    df["vl_result_numeric"] = pd.to_numeric(df[cfg.COL["vl_result"]], errors="coerce")
    df["vl_date_clean"]     = df[cfg.COL["vl_date"]].apply(safe_date)

    # A valid result requires both a numeric value and a result date
    df["vl_has_result"] = (
        df["vl_result_numeric"].notna() & df["vl_date_clean"].notna()
    )

    # Suppressed = valid result AND below PEPFAR threshold
    df["vl_suppressed"] = df["vl_has_result"] & (
        df["vl_result_numeric"] < cfg.VL_SUPPRESSED_THRESHOLD
    )

    return df
