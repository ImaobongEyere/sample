from pathlib import Path
from datetime import date

print('start')
print('importing')
from config.settings import Settings
from engine.loader import load_all_periods
print('imported')

cfg = Settings()
data_dir = Path('data')
cohort_start = date(2025, 10, 1)
print('calling load_all_periods')

try:
    df, exceptions, period_lookups = load_all_periods(str(data_dir), cohort_start, cfg)
    print('loaded df rows:', len(df))
    print('exceptions:', len(exceptions))
    print('period_lookups keys:', sorted(period_lookups.keys()))
    cohort = df[df['cohort_month'] == '2025-10']
    print('cohort rows:', len(cohort))
    print('cohort transfer_ins:', int(cohort['is_transfer_in'].sum()))
    print('cohort tx_new rows:', len(cohort[~cohort['is_transfer_in']]))
except Exception as e:
    print('error', type(e).__name__, e)

print('done')
