"""
ART Cohort Retention Engine — Entry Point
AHNi / ACE-1 Project | BAYCentral Framework | Guideline v2.0

Data layout (flat monthly folders)
───────────────────────────────────
    data/
    ├── oct2023/    ← Oct 2023 RADET snapshot
    ├── jan2024/    ← Jan 2024 RADET snapshot
    ├── apr2024/    ← Apr 2024 RADET snapshot
    ├── oct2024/    ← Oct 2024 RADET snapshot
    ├── oct2025/    ← Oct 2025 RADET snapshot
    ├── jan2026/    ← Jan 2026 RADET snapshot
    └── apr2026/    ← Apr 2026 RADET snapshot

    Multiple .xlsx files in any folder are merged automatically (multi-facility).

── Single cohort ──────────────────────────────────────────────
    python main.py --data data/ --cohort-start 2025-10
    → output/Cohort_Oct_2025_retention.xlsx

── All cohorts at once ─────────────────────────────────────────
    python main.py --data data/
    → output/All_Cohorts_retention.xlsx
    Scans data/ for every monthly folder that contains a .xlsx file
    and runs each one as a cohort automatically.

── Options ────────────────────────────────────────────────────
    --ref-date YYYY-MM-DD   override reference date (default: today)
    --output   PATH         output path (single-cohort mode only)
    --cohort-start YYYY-MM  run a single specific cohort month
"""

import argparse
import re
import sys
from datetime import date
from pathlib import Path

import pandas as pd

# Load .env file (Azure credentials, etc.) before anything else
try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass   # python-dotenv not installed — env vars must be set manually

# Ensure UTF-8 output on Windows (avoids UnicodeEncodeError for box-drawing chars)
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

from engine.loader import load_all_periods
from engine.cohort import build_cohorts
from engine.vl import classify_vl
from engine.outcomes import apply_outcomes
from engine.metrics import build_all_summaries
from engine.exporter import build_excel
from engine.utils import period_folder_name
from config.settings import Settings


# ─────────────────────────────────────────────────────────────────────────────
# Folder discovery helpers
# ─────────────────────────────────────────────────────────────────────────────

_MONTH_ABBRS = {
    'jan': 1, 'feb': 2, 'mar': 3, 'apr': 4, 'may': 5, 'jun': 6,
    'jul': 7, 'aug': 8, 'sep': 9, 'oct': 10, 'nov': 11, 'dec': 12,
}
_FOLDER_RE = re.compile(r'^([a-z]{3})(\d{4})$')


def _parse_folder_date(name: str) -> date | None:
    """Parse 'oct2025' -> date(2025, 10, 1), or None if not a monthly folder."""
    m = _FOLDER_RE.match(name.lower())
    if not m:
        return None
    month_num = _MONTH_ABBRS.get(m.group(1))
    if not month_num:
        return None
    try:
        return date(int(m.group(2)), month_num, 1)
    except ValueError:
        return None


def _discover_cohort_months(data_dir: Path, cfg: "Settings") -> list[date]:
    """
    Discover (and if needed, create) monthly RADET folders for the cohort window.

    On a fresh system with an empty data/ folder this function will:
      1. Generate every calendar month from cfg.COHORT_START up to today.
      2. Create each folder if it does not already exist.
      3. Attempt an Azure download into each folder (cache-first — no-op if a
         .xlsx is already there).
      4. Also pick up any extra monthly-named folders that already exist on disk
         outside the standard window.
      5. Return a sorted list of months that have at least one .xlsx file.
    """
    from engine.blob import ensure_radet
    from engine.utils import add_months

    # ── Build expected months: COHORT_START … this calendar month ────────────
    upper = date(cfg.ref_date.year, cfg.ref_date.month, 1)
    if cfg.COHORT_END < upper:
        upper = date(cfg.COHORT_END.year, cfg.COHORT_END.month, 1)

    expected: list[date] = []
    seen: set[date] = set()
    m = date(cfg.COHORT_START.year, cfg.COHORT_START.month, 1)
    while m <= upper:
        expected.append(m)
        seen.add(m)
        m = add_months(m, 1)

    # ── Also include any extra monthly folders already present on disk ────────
    if data_dir.exists():
        for d in sorted(data_dir.iterdir()):
            if not d.is_dir():
                continue
            dt = _parse_folder_date(d.name)
            if dt is not None and dt not in seen:
                expected.append(dt)
                seen.add(dt)

    # ── Ensure every expected folder exists, then try Azure ───────────────────
    data_dir.mkdir(parents=True, exist_ok=True)
    cohorts: list[date] = []
    for month in sorted(expected):
        folder = data_dir / month.strftime("%b%Y").lower()
        folder.mkdir(parents=True, exist_ok=True)
        ensure_radet(folder, month)
        xlsx = [f for f in folder.glob("*.xlsx") if not f.name.startswith("~$")]
        if xlsx:
            cohorts.append(month)
    return sorted(cohorts)


# ─────────────────────────────────────────────────────────────────────────────
# Pipeline helpers
# ─────────────────────────────────────────────────────────────────────────────

def _collect_cohort_data(
    data_dir: Path,
    cfg: Settings,
    cohort_start: date,
) -> tuple[pd.DataFrame, pd.DataFrame] | None:
    """
    Run pipeline steps 1–4 (load → cohort → VL → outcomes) for one cohort.

    Parameters
    ----------
    data_dir     : flat monthly RADET folder, e.g. Path('data/')
    cfg          : Settings
    cohort_start : first day of the cohort month, e.g. date(2025, 10, 1)

    Returns (df, exceptions) on success, or None if baseline folder is missing
    or has no .xlsx file.
    """
    from engine.blob import ensure_radet

    baseline_name   = period_folder_name(cohort_start, 0)
    baseline_folder = data_dir / baseline_name
    baseline_folder.mkdir(parents=True, exist_ok=True)

    # Try Azure download before checking — cache-first inside ensure_radet()
    ensure_radet(baseline_folder, cohort_start)

    xlsx_files = [f for f in baseline_folder.glob("*.xlsx") if not f.name.startswith("~$")]
    if not xlsx_files:
        print(f"  ⚠  Skipping {cohort_start.strftime('%b %Y')} "
              f"— no .xlsx in {baseline_name}/ and not found in Azure")
        return None

    print(f"\n{'=' * 60}")
    print(f"  Cohort  {cohort_start.strftime('%b %Y')}")
    print("=" * 60)

    print("  [1/4] Loading & validating RADETs …")
    df, exceptions, period_lookups = load_all_periods(str(data_dir), cohort_start, cfg)
    print(f"        ✓ {len(df):,} baseline records | {len(exceptions):,} exceptions")
    print(f"        ✓ {len(period_lookups)} period RADET(s) loaded")

    print("  [2/4] Constructing cohorts …")
    df = build_cohorts(df, cfg)
    n_in_window = df['cohort_month'].notna().sum()
    print(f"        ✓ {n_in_window:,} records in cohort window")

    if n_in_window == 0:
        print("        (no records — skipping this cohort)")
        return None

    print("  [3/4] Classifying viral load …")
    df = classify_vl(df, cfg)
    print(f"        ✓ {int(df['vl_has_result'].sum()):,} clients have a VL result")

    print("  [4/4] Classifying outcomes …")
    df = apply_outcomes(df, cfg, period_lookups)
    for m in cfg.MILESTONES:
        col = f"outcome_{m}m"
        due = df[df[col] != "Not yet due"]
        src = "period" if m in period_lookups else "baseline"
        if not due.empty:
            top = "  |  ".join(
                f"{k}: {v}" for k, v in due[col].value_counts().head(4).items()
            )
            print(f"        {m:>2}m [{src}]: {len(due):,} due  →  {top}")
        else:
            print(f"        {m:>2}m [{src}]: no clients due yet")

    return df, exceptions


def _run_cohort(
    data_dir: Path,
    cfg: Settings,
    output_path: Path,
    cohort_start: date,
) -> bool:
    """
    Run the full pipeline for one cohort and write its own Excel workbook.
    Returns True on success, False if baseline is missing or empty.
    """
    result = _collect_cohort_data(data_dir, cfg, cohort_start)
    if result is None:
        return False
    df, exceptions = result

    print("\n  [5/6] Computing metrics …")
    tables = build_all_summaries(df, cfg)
    print(f"        ✓ {len(tables)} tables")

    print("\n  [6/6] Writing workbook …")
    output_path.parent.mkdir(parents=True, exist_ok=True)
    build_excel(tables, exceptions, str(data_dir), str(output_path), cfg)

    # Inline retention snapshot
    ps = tables.get("Program Summary")
    if ps is not None and not ps.empty:
        print(f"\n  {'─' * 50}")
        for m in cfg.MILESTONES:
            sub = ps[ps["Milestone (months)"] == m]
            if sub.empty:
                continue
            total_n  = int(sub["Cohort size (n)"].sum())
            denom    = sub["Net denominator"].sum()
            weighted = (sub["Net retention (%)"].fillna(0) * sub["Net denominator"]).sum()
            net_ret  = round(weighted / denom, 1) if denom > 0 else None
            if net_ret is not None:
                flag = "✓" if net_ret >= 85 else ("⚠" if net_ret >= 70 else "✗")
                print(f"    {m:>2}m | n={total_n:>5,} | Net retention = {net_ret}% {flag}")
            else:
                print(f"    {m:>2}m | n={total_n:>5,} | not yet due")

    print(f"\n  → {output_path}")
    return True


# ─────────────────────────────────────────────────────────────────────────────
# CLI
# ─────────────────────────────────────────────────────────────────────────────

def parse_args() -> argparse.Namespace:
    p = argparse.ArgumentParser(
        description="ART Cohort Retention Engine — AHNi BAYCentral v2.0",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )
    p.add_argument(
        "--data",
        required=True,
        metavar="DIR",
        help="Flat monthly RADET folder (e.g. 'data/')",
    )
    p.add_argument(
        "--cohort-start",
        default=None,
        metavar="YYYY-MM",
        help=(
            "Run a single cohort for this start month "
            "(e.g. 2025-10 for October 2025). "
            "Omit to run ALL available cohorts."
        ),
    )
    p.add_argument(
        "--output",
        default=None,
        help="Output path — single-cohort mode only.",
    )
    p.add_argument(
        "--ref-date",
        default=None,
        metavar="YYYY-MM-DD",
        help="Override reference date. Default: today.",
    )
    return p.parse_args()


def main():
    args     = parse_args()
    ref_date = date.fromisoformat(args.ref_date) if args.ref_date else date.today()
    data_dir = Path(args.data)
    cfg      = Settings(ref_date=ref_date)

    print("=" * 60)
    print("  ART Cohort Retention Engine — AHNi BAYCentral v2.0")
    print("=" * 60)

    if args.cohort_start:
        # ── Single-cohort mode ────────────────────────────────────────────────
        cohort_start = date.fromisoformat(args.cohort_start + "-01")
        label        = cohort_start.strftime("%b_%Y")
        output_path  = (
            Path(args.output) if args.output
            else Path("output") / f"Cohort_{label}_retention.xlsx"
        )
        print(f"  Mode       : Single cohort  ({cohort_start.strftime('%b %Y')})")
        print(f"  Data root  : {data_dir}")
        print(f"  Output     : {output_path}")
        print(f"  Ref date   : {ref_date}")
        print("=" * 60)
        _run_cohort(data_dir, cfg, output_path, cohort_start)

    else:
        # ── All-cohorts batch mode — ONE combined workbook ────────────────────
        cohort_months = _discover_cohort_months(data_dir, cfg)
        if not cohort_months:
            print(f"  No RADET files found in {data_dir}")
            print("  Monthly folders (oct2023/ … may2026/) have been created automatically.")
            print("  Next steps:")
            print("    1. Ensure AZURE_STORAGE_CONN_STR is set in your .env file, OR")
            print("    2. Copy RADET .xlsx files manually into the appropriate month folders.")
            return 1

        print(f"  Mode       : All cohorts  —  COMBINED OUTPUT")
        print(f"  Data root  : {data_dir}")
        print(f"  Cohorts    : {len(cohort_months)} monthly folder(s) with RADET files")
        print(f"  Ref date   : {ref_date}")
        print("=" * 60)

        from engine.cache import (
            load_state, save_state, milestones_due, needs_processing,
            save_cohort_cache, load_cohort_cache, update_state
        )

        output_dir = Path("output")
        state      = load_state(output_dir)

        all_dfs:        list[pd.DataFrame] = []
        all_exceptions: list[pd.DataFrame] = []
        ok, skipped, cached = 0, 0, 0

        for cohort_start in cohort_months:
            cohort_key = cohort_start.strftime("%Y-%m")
            due        = milestones_due(cohort_start, ref_date, cfg.MILESTONES)

            if not needs_processing(cohort_key, due, state):
                # Load from cache — no need to re-run
                df_cached = load_cohort_cache(output_dir, cohort_key)
                if not df_cached.empty:
                    print(f"  ✓ {cohort_start.strftime('%b %Y')} — up to date (cached)")
                    all_dfs.append(df_cached)
                    cached += 1
                    continue

            # Process this cohort
            result = _collect_cohort_data(data_dir, cfg, cohort_start)
            if result is None:
                skipped += 1
                continue
            df_c, exc_c = result

            # Save to cache and update state
            save_cohort_cache(output_dir, cohort_key, df_c)
            update_state(state, cohort_key, due, ref_date)
            save_state(output_dir, state)

            all_dfs.append(df_c)
            if not exc_c.empty:
                all_exceptions.append(exc_c)
            ok += 1

        if not all_dfs:
            print("No cohort data collected — nothing to write.")
            return 1

        combined_df  = pd.concat(all_dfs, ignore_index=True)
        combined_exc = (
            pd.concat(all_exceptions, ignore_index=True)
            if all_exceptions
            else pd.DataFrame(columns=[cfg.COL["patient_id"], "reason"])
        )

        print(f"\n{'=' * 60}")
        print(f"  [5] Computing metrics across {ok} cohort(s) …")
        tables = build_all_summaries(combined_df, cfg)
        print(f"        ✓ {len(tables)} tables built")

        output_path = Path("output") / "All_Cohorts_retention.xlsx"
        output_path.parent.mkdir(parents=True, exist_ok=True)
        print(f"\n  [6] Writing combined workbook …")
        build_excel(tables, combined_exc, str(data_dir), str(output_path), cfg)

        print(f"\n{'=' * 60}")
        print(f"  Done — {ok} processed | {cached} from cache | {skipped} skipped")
        print(f"  Output: {output_path}")
        print("=" * 60)

        # Upload finished workbook to Azure output container
        from engine.blob import upload_output
        upload_output(output_path)

    return 0


if __name__ == "__main__":
    sys.exit(main())
