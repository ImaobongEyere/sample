from pathlib import Path
from datetime import date
import pandas as pd
from config.settings import Settings
from engine.loader import load_all_periods

cfg = Settings()
data_dir = Path('data')
cohort_start = date(2025, 10, 1)

# load the filtered baseline cohort for Oct 2025
raw_df, exceptions, period_lookups = load_all_periods(str(data_dir), cohort_start, cfg)
print('baseline_rows', len(raw_df))
print('unique_ids', raw_df[cfg.COL['patient_id']].nunique())
print('exceptions', len(exceptions))
print('period_lookups', sorted(period_lookups.keys()))

last_day = pd.Timestamp(cohort_start)
last_day = pd.Timestamp(date(cohort_start.year, cohort_start.month, 31)) if cohort_start.month in [1,3,5,7,8,10,12] else pd.Timestamp(date(cohort_start.year, cohort_start.month, 30))
# safer: use pandas date_range? but easiest by calendar month days
import calendar
last_day = pd.Timestamp(date(cohort_start.year, cohort_start.month, calendar.monthrange(cohort_start.year, cohort_start.month)[1]))

transfer_col = cfg.COL['transfer_in']
art_col = cfg.COL['art_start']
reg_col = cfg.COL.get('reg_date')

is_transfer = raw_df[transfer_col].astype(str).str.contains('transfer', case=False, na=False)
art_ts = pd.to_datetime(raw_df[art_col], errors='coerce')
tx_new_mask = ~is_transfer & art_ts.between(pd.Timestamp(cohort_start), last_day)

reg_ts = pd.to_datetime(raw_df[reg_col], errors='coerce') if reg_col and reg_col in raw_df.columns else pd.Series(False, index=raw_df.index)
ti_mask = is_transfer & reg_ts.between(pd.Timestamp(cohort_start), last_day)

print('tx_new_rows', int(tx_new_mask.sum()))
print('transfer_in_rows', int(ti_mask.sum()))
print('mask_total', int((tx_new_mask | ti_mask).sum()))
print('mask_missing', len(raw_df) - int((tx_new_mask | ti_mask).sum()))
print('tx_new_pct', float(tx_new_mask.sum()) / len(raw_df))
