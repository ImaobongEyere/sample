"""
engine/loader.py
────────────────
Step 1 of the pipeline: load the RADET Excel file, parse date columns,
run structured data-quality checks, and route invalid records to an
exception report rather than dropping them silently.

Returns
-------
df         : pd.DataFrame — validated, date-parsed records ready for cohort construction
exceptions : pd.DataFrame — excluded records with a reason column
"""

import calendar
from datetime import date
from pathlib import Path
from typing import Optional

import pandas as pd

from config.settings import Settings
from engine.utils import safe_date, period_folder_name, add_months
from engine.blob import ensure_radet


def _parse_dates(df: pd.DataFrame, cfg: Settings) -> pd.DataFrame:
    date_cols = [
        cfg.COL["art_start"],
        cfg.COL["last_pickup"],
        cfg.COL["art_status_date"],
        cfg.COL["dob"],
        cfg.COL["vl_date"],
    ]
    for col in date_cols:
        if col in df.columns:
            df[col] = pd.to_datetime(df[col], errors="coerce").dt.date
    return df


def _check_missing_critical(df: pd.DataFrame, cfg: Settings) -> tuple[pd.DataFrame, pd.DataFrame]:
    critical = [
        cfg.COL["patient_id"],
        cfg.COL["art_start"],
        cfg.COL["last_pickup"],
        cfg.COL["art_status"],
        cfg.COL["arv_months"],
    ]
    mask = df[critical].isnull().any(axis=1)
    exc = df[mask][[cfg.COL["patient_id"], cfg.COL["facility"]]].copy()
    exc["reason"] = "Missing critical field(s)"
    return df[~mask].copy(), exc


def _check_invalid_status(df: pd.DataFrame, cfg: Settings) -> tuple[pd.DataFrame, pd.DataFrame]:
    valid = set(cfg.STATUS_MAP.keys()) | {"Invalid - Nonexistent"}
    mask = ~df[cfg.COL["art_status"]].isin(valid)
    exc = df[mask][[cfg.COL["patient_id"], cfg.COL["art_status"]]].copy()
    exc["reason"] = "Unrecognised ART status"
    df = df[~mask].copy()
    df = df[df[cfg.COL["art_status"]] != "Invalid - Nonexistent"].copy()
    return df, exc


def _check_future_start(df: pd.DataFrame, cfg: Settings) -> tuple[pd.DataFrame, pd.DataFrame]:
    mask = df[cfg.COL["art_start"]].apply(
        lambda d: safe_date(d) is not None and safe_date(d) > cfg.ref_date
    )
    exc = df[mask][[cfg.COL["patient_id"], cfg.COL["art_start"]]].copy()
    exc["reason"] = "ART start date in future"
    return df[~mask].copy(), exc


def load_radet(path: str, cfg: Settings) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    Load and validate a RADET Excel file.

    Parameters
    ----------
    path : str
        Absolute or relative path to the RADET .xlsx file.
    cfg  : Settings
        Runtime configuration (column map, thresholds, ref_date).

    Returns
    -------
    (df, exceptions)
        df         — validated DataFrame, all date columns parsed to date objects
        exceptions — DataFrame of excluded records with a 'reason' column
    """
    # Try common RADET sheet name variants (case-insensitive)
    import openpyxl as _opx
    _wb = _opx.load_workbook(path, read_only=True)
    _sheets = _wb.sheetnames
    _wb.close()
    _candidates = ["radet", "combinedradet", "radet_data", "sheet1"]
    _sheet = next(
        (s for s in _sheets if s.lower() in _candidates),
        None
    )
    if _sheet is None:
        # fallback: pick first sheet
        _sheet = _sheets[0]
    df = pd.read_excel(path, sheet_name=_sheet, dtype={cfg.COL["patient_id"]: str})
    df = _parse_dates(df, cfg)

    all_exceptions = []

    df, exc = _check_missing_critical(df, cfg)
    if not exc.empty:
        all_exceptions.append(exc)

    df, exc = _check_invalid_status(df, cfg)
    if not exc.empty:
        all_exceptions.append(exc)

    df, exc = _check_future_start(df, cfg)
    if not exc.empty:
        all_exceptions.append(exc)

    exceptions = (
        pd.concat(all_exceptions, ignore_index=True)
        if all_exceptions
        else pd.DataFrame(columns=[cfg.COL["patient_id"], "reason"])
    )

    return df.reset_index(drop=True), exceptions


# ─────────────────────────────────────────────────────────────────────────────
# Multi-period RADET loading
# ─────────────────────────────────────────────────────────────────────────────

def _find_all_xlsx(folder: Path) -> list[Path]:
    """Return all .xlsx files in folder sorted by name, skipping Excel temp files (~$)."""
    files = sorted(
        [f for f in folder.glob("*.xlsx") if not f.name.startswith("~$")],
        key=lambda f: f.name,
    )
    if not files:
        raise FileNotFoundError(f"No .xlsx file found in {folder}")
    return files


def _detect_sheet(path: Path) -> str:
    """Return the RADET sheet name from an xlsx file, trying known name variants."""
    import openpyxl as _opx
    _wb = _opx.load_workbook(path, read_only=True)
    _sheets = _wb.sheetnames
    _wb.close()
    _candidates = ["radet", "combinedradet", "radet_data", "sheet1"]
    match = next((s for s in _sheets if s.lower() in _candidates), None)
    return match if match else _sheets[0]


def _load_and_merge_xlsx(folder: Path, cfg: Settings) -> pd.DataFrame:
    """
    Load every .xlsx file in folder, auto-detecting the RADET sheet name,
    and concatenate them. Handles one facility or many.
    """
    files = _find_all_xlsx(folder)
    frames = []
    for f in files:
        try:
            sheet = _detect_sheet(f)
            df = pd.read_excel(f, sheet_name=sheet, dtype={cfg.COL["patient_id"]: str})
            df["_source_file"] = f.name
            frames.append(df)
        except Exception as e:
            print(f"      [!] Skipping corrupted file: {f.name} — {e}")
            f.unlink(missing_ok=True)  # delete corrupted file so it re-downloads next run
    if not frames:
        return pd.DataFrame()
    return pd.concat(frames, ignore_index=True)


def load_period_lookup(folder: Path, cfg: Settings) -> dict[str, dict]:
    """
    Load all RADET files in folder, merge them, and return {patient_id: row_dict}.
    Multiple files = multiple facilities — all are combined automatically.
    """
    df = _load_and_merge_xlsx(folder, cfg)
    if df.empty:
        return {}
    df = _parse_dates(df, cfg)
    # If a patient appears in more than one file keep the most recent pickup date
    df = df.sort_values(cfg.COL["last_pickup"], na_position="first")
    df = df.drop_duplicates(subset=[cfg.COL["patient_id"]], keep="last")
    return df.set_index(cfg.COL["patient_id"]).to_dict("index")


def _filter_to_cohort_month(
    df: pd.DataFrame, cohort_start: date, cfg: Settings
) -> pd.DataFrame:
    """
    Keep only patients who belong to the cohort month:
    - TX New     : Care Entry Point is NOT Transfer In AND ART Start Date in cohort month
    - Transfer In: Care Entry Point contains 'transfer'  AND Date of Registration in cohort month
    """
    last_day   = calendar.monthrange(cohort_start.year, cohort_start.month)[1]
    ts_start   = pd.Timestamp(cohort_start)
    ts_end     = pd.Timestamp(date(cohort_start.year, cohort_start.month, last_day))

    transfer_col = cfg.COL["transfer_in"]   # "Care Entry Point"
    art_col      = cfg.COL["art_start"]
    reg_col      = cfg.COL.get("reg_date")  # "Date of Registration"

    is_transfer = df[transfer_col].astype(str).str.contains("transfer", case=False, na=False)

    # TX New: not a transfer in, ART start date in cohort month
    art_ts = pd.to_datetime(df[art_col], errors="coerce")
    tx_new_mask = ~is_transfer & art_ts.between(ts_start, ts_end)

    # Transfer In: reg date in cohort month
    if reg_col and reg_col in df.columns:
        reg_ts  = pd.to_datetime(df[reg_col], errors="coerce")
        ti_mask = is_transfer & reg_ts.between(ts_start, ts_end)
    else:
        ti_mask = pd.Series(False, index=df.index)

    return df[tx_new_mask | ti_mask].reset_index(drop=True)


def load_all_periods(
    data_dir: str,
    cohort_start: date,
    cfg: Settings,
) -> tuple[pd.DataFrame, pd.DataFrame, dict[int, dict]]:
    """
    Load the baseline RADET (filtered to cohort_start month) and each
    milestone-period RADET from a flat monthly folder structure.

    Expected layout
    ---------------
    data_dir/
    ├── oct2023/   ← RADET snapshot for Oct 2023  (baseline for Oct 2023 cohort)
    ├── jan2024/   ← RADET snapshot for Jan 2024  (3m for Oct 2023 cohort, etc.)
    ├── apr2024/   ← RADET snapshot for Apr 2024
    └── ...

    For cohort_start = date(2023, 10, 1):
        Baseline → data_dir/oct2023/  (filtered to Oct 2023 starters only)
        3m       → data_dir/jan2024/
        6m       → data_dir/apr2024/
        12m      → data_dir/oct2024/
        24m      → data_dir/oct2025/

    Multiple .xlsx files in any folder are merged automatically.

    Parameters
    ----------
    data_dir     : flat RADET folder, e.g. 'data/'
    cohort_start : first day of the cohort month, e.g. date(2023, 10, 1)
    cfg          : Settings

    Returns
    -------
    (df, exceptions, period_lookups)
        df             — baseline filtered to cohort_start month only
        exceptions     — excluded baseline records
        period_lookups — {milestone_int: {patient_id: row_dict}}
    """
    root = Path(data_dir)

    # ── Baseline ──────────────────────────────────────────────────────────────
    baseline_name   = period_folder_name(cohort_start, 0)   # e.g. "oct2023"
    baseline_folder = root / baseline_name
    baseline_folder.mkdir(parents=True, exist_ok=True)

    # Pull from Azure if folder is empty
    ensure_radet(baseline_folder, cohort_start)

    if not any(baseline_folder.glob("*.xlsx")):
        raise FileNotFoundError(
            f"No RADET file found for {cohort_start.strftime('%b %Y')} "
            f"in {baseline_folder} and not available in Azure."
        )

    baseline_files = _find_all_xlsx(baseline_folder)
    frames, all_exceptions = [], []
    for f in baseline_files:
        _df, _exc = load_radet(str(f), cfg)
        frames.append(_df)
        if not _exc.empty:
            all_exceptions.append(_exc)

    df = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()
    exceptions = (
        pd.concat(all_exceptions, ignore_index=True) if all_exceptions
        else pd.DataFrame(columns=[cfg.COL["patient_id"], "reason"])
    )
    total_loaded = len(df)

    if len(baseline_files) > 1:
        print(f"      Merged {len(baseline_files)} facility RADETs from {baseline_name}/")

    print(f"      Cohort month : {cohort_start.strftime('%b %Y')}")
    df = _filter_to_cohort_month(df, cohort_start, cfg)
    print(f"      Baseline     : {len(df):,} starters in {cohort_start.strftime('%b %Y')} "
          f"(from {total_loaded:,} total in {baseline_name}/)")

    # ── Period RADETs ─────────────────────────────────────────────────────────
    period_lookups: dict[int, dict] = {}
    for m in cfg.MILESTONES:
        folder_name  = period_folder_name(cohort_start, m)   # e.g. "jan2024"
        period_month = add_months(cohort_start, m)            # e.g. date(2024, 1, 1)
        folder       = root / folder_name
        folder.mkdir(parents=True, exist_ok=True)

        # Pull from Azure if folder is empty
        ensure_radet(folder, period_month)

        if not any(folder.glob("*.xlsx")):
            print(f"      [!] {folder_name}/ empty -- {m}m milestone will use baseline status")
            continue
        try:
            lookup = load_period_lookup(folder, cfg)
            period_lookups[m] = lookup
            files_in_folder = _find_all_xlsx(folder)
            file_summary = (files_in_folder[0].name if len(files_in_folder) == 1
                            else f"{len(files_in_folder)} files merged")
            print(f"         [{m:>2}m] {folder_name}/  ->  {file_summary}  ({len(lookup):,} records)")
        except FileNotFoundError as exc:
            print(f"      [!] {exc} -- {m}m milestone will use baseline status")

    return df.reset_index(drop=True), exceptions, period_lookups
