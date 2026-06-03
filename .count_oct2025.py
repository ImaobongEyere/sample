from pathlib import Path
from datetime import date
from config.settings import Settings
from engine.loader import load_all_periods

cfg = Settings()
data_dir = Path('data')
cohort_start = date(2025, 10, 1)

df, exceptions, period_lookups = load_all_periods(str(data_dir), cohort_start, cfg)
print('baseline_records:', len(df))
print('unique_patient_ids:', df[cfg.COL['patient_id']].nunique())
print('exceptions:', len(exceptions))
print('period_lookups keys:', sorted(period_lookups.keys()))
if 'cohort_month' in df.columns:
    cohort = df[df['cohort_month'] == '2025-10']
    print('cohort 2025-10 rows:', len(cohort))
    print('cohort 2025-10 unique patient_ids:', cohort[cfg.COL['patient_id']].nunique())
    if 'is_transfer_in' in cohort.columns:
        print('cohort 2025-10 transfer_ins:', int(cohort['is_transfer_in'].sum()))
        print('cohort 2025-10 tx_new rows:', len(cohort[~cohort['is_transfer_in']]))
        print('cohort 2025-10 tx_new unique patient_ids:', cohort.loc[~cohort['is_transfer_in'], cfg.COL['patient_id']].nunique())
