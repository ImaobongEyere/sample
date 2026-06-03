from pathlib import Path
from datetime import date
from config.settings import Settings
from engine.loader import load_all_periods
from engine.cohort import build_cohorts

cfg = Settings()
data_dir = Path('data')
cohort_start = date(2025, 10, 1)

df, exceptions, period_lookups = load_all_periods(str(data_dir), cohort_start, cfg)
df = build_cohorts(df, cfg)
print('rows after build_cohorts:', len(df))
print('cohort_month exists:', 'cohort_month' in df.columns)
print('is_transfer_in exists:', 'is_transfer_in' in df.columns)
cohort = df[df['cohort_month'] == '2025-10']
print('cohort 2025-10 rows:', len(cohort))
print('cohort 2025-10 unique ids:', cohort[cfg.COL['patient_id']].nunique())
print('transfer_ins:', int(cohort['is_transfer_in'].sum()))
tx_new = cohort[~cohort['is_transfer_in']]
print('tx_new rows:', len(tx_new))
print('tx_new unique ids:', tx_new[cfg.COL['patient_id']].nunique())
print('transfer_in pct:', int(cohort['is_transfer_in'].sum()) / len(cohort) if len(cohort) else None)
