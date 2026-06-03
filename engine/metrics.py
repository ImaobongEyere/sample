"""
engine/metrics.py
─────────────────
Step 5 of the pipeline: compute all retention and viral load metrics.

Produces a dictionary of summary DataFrames used by the Excel exporter:

    "Program Summary"       — one row per cohort × milestone (program-wide)
    "Facility_Xm"           — facility breakdown at each milestone
    "State_Xm"              — state breakdown at each milestone
    "Sex_AgeBand_Xm"        — sex × age band disaggregation (6m and 12m)
    "Client Detail"         — client-level table with all outcome columns

Metrics computed per group
──────────────────────────
  Cohort size (n)
  Retained/Active (n)            IIT (n)
  Transferred Out (n)            Stopped Treatment (n)
  Died (n)                       Unknown/Unresolved (n)
  Net denominator                Adjusted denominator
  Crude retention (%)            Net retention (%)
  Adjusted retention (%)         IIT rate (%)
  Mortality rate (%)             Transfer-out rate (%)
  Unresolved rate (%)
  Retained with VL result (n)    VL suppressed (n)
  VL coverage among retained (%) VL suppression among tested (%)
  Retained & suppressed (%)
"""

import pandas as pd
import numpy as np

from config.settings import Settings


# ─────────────────────────────────────────────────────────────────────────────
# Core metric calculator
# ─────────────────────────────────────────────────────────────────────────────

def _safe_pct(numerator: float, denominator: float) -> float | None:
    """Return rounded percentage, or None if denominator is zero."""
    return round(100.0 * numerator / denominator, 1) if denominator > 0 else None


def _compute_group_metrics(group: pd.DataFrame, milestone: int, cfg: Settings) -> dict:
    """
    Calculate all retention and VL metrics for a single group of clients
    at a single milestone.  All clients in `group` must already be 'due'
    (i.e. outcome_Xm != 'Not yet due').
    """
    outcome_col = f"outcome_{milestone}m"

    # Transfer In clients are NOT part of cohort size — split the group
    if "is_transfer_in" in group.columns:
        tx_new_group = group[~group["is_transfer_in"]]
        transfer_in  = int(group["is_transfer_in"].sum())
    else:
        tx_new_group = group
        transfer_in  = 0

    # Cohort size = TX New only (excludes Transfer In)
    n      = len(tx_new_group)
    counts = tx_new_group[outcome_col].value_counts()

    retained    = counts.get(cfg.OUTCOME_RETAINED, 0) + counts.get(cfg.OUTCOME_RTT, 0)
    iit         = counts.get(cfg.OUTCOME_IIT, 0)
    transfer    = counts.get(cfg.OUTCOME_TRANSFER, 0)
    stopped     = counts.get(cfg.OUTCOME_STOPPED, 0)
    died        = counts.get(cfg.OUTCOME_DIED, 0)
    unknown     = counts.get(cfg.OUTCOME_UNKNOWN, 0)

    # Net denominator includes Transfer Ins (PEPFAR formula:
    # net_denom = original cohort + transfer-ins − transfer-outs)
    net_denom = n + transfer_in - transfer
    adj_denom = net_denom - died

    # VL metrics — restricted to retained TX New clients only
    ret_mask  = tx_new_group[outcome_col].isin([cfg.OUTCOME_RETAINED, cfg.OUTCOME_RTT])
    ret_grp   = tx_new_group[ret_mask]
    n_ret     = int(ret_mask.sum())
    vl_res_col = f"vl_has_result_{milestone}m"
    vl_sup_col = f"vl_suppressed_{milestone}m"
    if vl_res_col in group.columns:
        vl_tested = int(ret_grp[vl_res_col].sum())
        vl_supp   = int(ret_grp[vl_sup_col].sum())
    else:
        vl_tested = int(ret_grp["vl_has_result"].sum())
        vl_supp   = int(ret_grp["vl_suppressed"].sum())

    return {
        "Cohort size (n)":                n,
        "Retained/Active (n)":            int(retained),
        "IIT (n)":                        int(iit),
        "Transferred Out (n)":            int(transfer),
        "Transferred In (n)":             transfer_in,
        "Stopped Treatment (n)":          int(stopped),
        "Died (n)":                       int(died),
        "Unknown/Unresolved (n)":         int(unknown),
        "Net denominator":                int(net_denom),
        "Adjusted denominator":           int(adj_denom),
        "Crude retention (%)":            _safe_pct(retained, n),
        "Net retention (%)":              _safe_pct(retained, net_denom),
        "Adjusted retention (%)":         _safe_pct(retained, adj_denom),
        "IIT rate (%)":                   _safe_pct(iit, n),
        "Mortality rate (%)":             _safe_pct(died, n),
        "Transfer-out rate (%)":          _safe_pct(transfer, n),
        "Unresolved rate (%)":            _safe_pct(unknown, n),
        "Retained with VL result (n)":    vl_tested,
        "VL suppressed (n)":              vl_supp,
        "VL coverage among retained (%)": _safe_pct(vl_tested, n_ret),
        "VL suppression among tested (%)":_safe_pct(vl_supp, vl_tested),
        "Retained & suppressed (%)":      _safe_pct(vl_supp, n),
    }


def _grouped_metrics(
    df: pd.DataFrame,
    milestone: int,
    group_cols: list[str],
    cfg: Settings,
) -> pd.DataFrame:
    """
    Compute metrics for every combination of group_cols at a given milestone.
    Only clients with a due outcome are included.
    """
    outcome_col = f"outcome_{milestone}m"
    due = df[df[outcome_col] != cfg.OUTCOME_NOT_DUE]
    if due.empty:
        return pd.DataFrame()

    rows = []
    for keys, grp in due.groupby(group_cols, dropna=False):
        if not isinstance(keys, tuple):
            keys = (keys,)
        m = _compute_group_metrics(grp, milestone, cfg)
        row = dict(zip(group_cols, keys))
        row.update(m)
        rows.append(row)

    return pd.DataFrame(rows)


# ─────────────────────────────────────────────────────────────────────────────
# Summary table builders
# ─────────────────────────────────────────────────────────────────────────────

def _program_summary(df: pd.DataFrame, cfg: Settings) -> pd.DataFrame:
    """One row per state × facility × cohort × milestone."""
    state_col    = cfg.COL["state"]
    facility_col = cfg.COL["facility"]
    rows = []
    for m in cfg.MILESTONES:
        outcome_col = f"outcome_{m}m"
        due = df[df[outcome_col] != cfg.OUTCOME_NOT_DUE]
        group_cols = [state_col, facility_col, "cohort_label"]
        for keys, grp in due.groupby(group_cols, dropna=False):
            state, facility, cohort = keys
            met = _compute_group_metrics(grp, m, cfg)
            row = {
                "State":               state,
                "Facility Name":       facility,
                "Cohort":              cohort,
                "Cohort month":        grp["cohort_month"].iloc[0],
                "Milestone (months)":  m,
            }
            row.update(met)
            rows.append(row)

    return (
        pd.DataFrame(rows)
        .sort_values(["State", "Facility Name", "Cohort month", "Milestone (months)"])
        .reset_index(drop=True)
    )


def _facility_summary(df: pd.DataFrame, milestone: int, cfg: Settings) -> pd.DataFrame:
    facility_col = cfg.COL["facility"]
    group_cols = ["cohort_label", "cohort_month", facility_col]
    t = _grouped_metrics(df, milestone, group_cols, cfg)
    if not t.empty:
        t.rename(columns={
            "cohort_label": "Cohort",
            "cohort_month": "Cohort month",
            facility_col:   "Facility Name",
        }, inplace=True)
        t["Milestone (months)"] = milestone
        t.sort_values(
            ["Cohort month", "Net retention (%)"],
            ascending=[True, False],
            inplace=True,
            na_position="last",
        )
    return t


def _state_summary(df: pd.DataFrame, milestone: int, cfg: Settings) -> pd.DataFrame:
    state_col = cfg.COL["state"]
    group_cols = ["cohort_label", "cohort_month", state_col]
    t = _grouped_metrics(df, milestone, group_cols, cfg)
    if not t.empty:
        t.rename(columns={
            "cohort_label": "Cohort",
            "cohort_month": "Cohort month",
            state_col:      "State",
        }, inplace=True)
        t["Milestone (months)"] = milestone
        t.sort_values(["Cohort month", "State"], inplace=True)
    return t


def _sex_ageband_summary(df: pd.DataFrame, milestone: int, cfg: Settings) -> pd.DataFrame:
    state_col    = cfg.COL["state"]
    facility_col = cfg.COL["facility"]
    group_cols = ["cohort_label", "cohort_month", state_col, facility_col, "sex", "age_band"]
    t = _grouped_metrics(df, milestone, group_cols, cfg)
    if not t.empty:
        t.rename(columns={
            "cohort_label": "Cohort",
            "cohort_month": "Cohort month",
            state_col:      "State",
            facility_col:   "Facility Name",
        }, inplace=True)
        t["Milestone (months)"] = milestone
    return t


def _client_detail(df: pd.DataFrame, cfg: Settings) -> pd.DataFrame:
    keep = [
        cfg.COL["patient_id"],
        cfg.COL["facility"],
        cfg.COL["state"],
        cfg.COL["lga"],
        "sex",
        "age_band",
        "pregnancy_status",
        "cohort_label",
        "cohort_month",
        cfg.COL["transfer_in"],
        cfg.COL["reg_date"],
        cfg.COL["art_start"],
        cfg.COL["last_pickup"],
        cfg.COL["arv_months"],
    ] + [f"outcome_{m}m" for m in cfg.MILESTONES]

    out = df[[c for c in keep if c in df.columns]].copy()

    # Remap ART Enrollment Setting → "Transfer In" or "TX New"
    ti_col = cfg.COL["transfer_in"]
    if ti_col in out.columns:
        out[ti_col] = out[ti_col].astype(str).apply(
            lambda v: "Transfer In" if "transfer" in v.lower() else "TX New"
        )

    # Unpivot outcome columns → two columns: milestone | outcome
    id_cols      = [c for c in out.columns if not c.startswith("outcome_")]
    outcome_cols = [c for c in out.columns if c.startswith("outcome_")]

    out = out.melt(
        id_vars    = id_cols,
        value_vars = outcome_cols,
        var_name   = "milestone",
        value_name = "outcome",
    )

    # Clean up milestone label: "outcome_12m" → "12m"
    out["milestone"] = out["milestone"].str.replace("outcome_", "", regex=False)

    # Map milestone-specific VL columns to each row
    out["vl_has_result"]     = False
    out["vl_suppressed"]     = False
    out["vl_result_numeric"] = float("nan")

    pid_col   = cfg.COL["patient_id"]
    pid_index = df.set_index(pid_col)

    for m in cfg.MILESTONES:
        has_col = f"vl_has_result_{m}m"
        sup_col = f"vl_suppressed_{m}m"
        num_col = f"vl_result_numeric_{m}m"
        if has_col not in df.columns or sup_col not in df.columns or num_col not in df.columns:
            continue
        m_mask = out["milestone"] == f"{m}m"
        pids   = out.loc[m_mask, pid_col]
        out.loc[m_mask, "vl_has_result"]     = pids.map(pid_index[has_col]).values
        out.loc[m_mask, "vl_suppressed"]     = pids.map(pid_index[sup_col]).values
        out.loc[m_mask, "vl_result_numeric"] = pids.map(pid_index[num_col]).values

    # Reorder columns: vl columns before milestone and outcome
    fixed_cols   = [c for c in out.columns if c not in ("vl_has_result", "vl_suppressed", "vl_result_numeric", "milestone", "outcome")]
    ordered_cols = fixed_cols + ["vl_has_result", "vl_suppressed", "vl_result_numeric", "milestone", "outcome"]
    out = out[[c for c in ordered_cols if c in out.columns]]

    # Sort by patient then milestone (numeric)
    out["_m_sort"] = out["milestone"].str.replace("m", "", regex=False).astype(int)
    out.sort_values([cfg.COL["patient_id"], "_m_sort"], inplace=True)
    out.drop(columns="_m_sort", inplace=True)
    out.reset_index(drop=True, inplace=True)

    return out


# ─────────────────────────────────────────────────────────────────────────────
# Main entry point
# ─────────────────────────────────────────────────────────────────────────────

def build_all_summaries(df: pd.DataFrame, cfg: Settings) -> dict[str, pd.DataFrame]:
    """
    Build all summary tables used by the Excel exporter.

    Returns
    -------
    dict mapping sheet-name keys → DataFrames
    """
    tables: dict[str, pd.DataFrame] = {}

    tables["Program Summary"] = _program_summary(df, cfg)

    for m in cfg.MILESTONES:
        tables[f"Facility_{m}m"] = _facility_summary(df, m, cfg)
        tables[f"State_{m}m"]    = _state_summary(df, m, cfg)

    for m in [3, 6, 12, 24]:
        tables[f"Sex_AgeBand_{m}m"] = _sex_ageband_summary(df, m, cfg)

    tables["State Summary"] = _state_summary_combined(df, cfg)

    tables["Client Detail"] = _client_detail(df, cfg)

    return tables


def _state_summary_combined(df: pd.DataFrame, cfg: Settings) -> pd.DataFrame:
    """
    One row per State × Cohort showing key metrics for all milestones side by side.
    Columns: State | Cohort | [for each milestone: Cohort size, Retained, Net ret%, IIT%, VL supp%]
    """
    state_col = cfg.COL["state"]

    # Key metrics to pull per milestone
    key_metrics = [
        "Cohort size (n)",
        "Retained/Active (n)",
        "Net retention (%)",
        "IIT rate (%)",
        "VL suppression among tested (%)",
        "Retained & suppressed (%)",
    ]

    rows = []
    # Get all state × cohort combinations across any milestone
    all_due = pd.concat([
        df[df[f"outcome_{m}m"] != cfg.OUTCOME_NOT_DUE][[state_col, "cohort_label", "cohort_month"]]
        for m in cfg.MILESTONES
    ]).drop_duplicates()

    for _, rec in all_due.iterrows():
        state  = rec[state_col]
        cohort = rec["cohort_label"]
        cohort_month = rec["cohort_month"]

        row = {
            "State":        state,
            "Cohort":       cohort,
            "Cohort month": cohort_month,
        }

        for m in cfg.MILESTONES:
            outcome_col = f"outcome_{m}m"
            grp = df[
                (df[state_col] == state) &
                (df["cohort_label"] == cohort) &
                (df[outcome_col] != cfg.OUTCOME_NOT_DUE)
            ]
            if grp.empty:
                for metric in key_metrics:
                    row[f"{m}m {metric}"] = None
            else:
                met = _compute_group_metrics(grp, m, cfg)
                for metric in key_metrics:
                    row[f"{m}m {metric}"] = met.get(metric)

        rows.append(row)

    return (
        pd.DataFrame(rows)
        .sort_values(["State", "Cohort month"])
        .reset_index(drop=True)
    )
