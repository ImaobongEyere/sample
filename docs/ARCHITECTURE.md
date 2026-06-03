# Architecture Overview

## Project layout

```
art_cohort_project/
│
├── main.py                  ← Entry point / CLI
│
├── config/
│   ├── __init__.py
│   └── settings.py          ← All constants, thresholds, column maps
│
├── engine/
│   ├── __init__.py
│   ├── loader.py            ← Step 1: Load & validate RADET
│   ├── cohort.py            ← Step 2: Cohort construction & milestone scheduling
│   ├── vl.py                ← Step 3: Viral load classification
│   ├── outcomes.py          ← Step 4: Outcome classification (7 categories)
│   ├── metrics.py           ← Step 5: Retention metric computation
│   ├── exporter.py          ← Step 6: Power BI-ready Excel output
│   └── utils.py             ← Shared helpers (dates, age banding)
│
├── tests/
│   ├── __init__.py
│   ├── test_utils.py        ← Unit tests: date helpers, age banding
│   ├── test_outcomes.py     ← Unit tests: outcome classification
│   └── test_metrics.py     ← Unit tests: metric computation
│
├── data/                    ← Per-cohort RADET folders (xlsx git-ignored)
├── output/                  ← Generated workbooks (git-ignored)
├── docs/
│   └── ARCHITECTURE.md      ← This file
│
├── requirements.txt
└── README.md
```

---

## Pipeline flow

### Single cohort mode
```
python main.py --data "data/Cohort Oct 2025"
```

```
data/Cohort Oct 2025/
├── baseline/*.xlsx   ─────────────────────────────────┐
├── jan2026/*.xlsx    → period_lookups[3]               │
├── apr2026/*.xlsx    → period_lookups[6]               │
└── oct2026/*.xlsx    → period_lookups[12]              │
                                                        ▼
                                              loader.py (Step 1)
                                                  validates records
                                                  filters to cohort month
                                                  routes exceptions
                                                        │
                                                        ▼
                                              cohort.py (Step 2)
                                                  assigns cohort_label
                                                  calculates milestone dates
                                                        │
                                                        ▼
                                              vl.py (Step 3)
                                                  classifies VL status
                                                        │
                                                        ▼
                                              outcomes.py (Step 4)
                                                  7-category classification
                                                  per client per milestone
                                                        │
                                                        ▼
                                              metrics.py (Step 5)
                                                  crude/net/adjusted retention
                                                  VL coverage & suppression
                                                        │
                                                        ▼
                                              exporter.py (Step 6)
                                                  multi-sheet Excel workbook
                                                        │
                                                        ▼
                                   output/Cohort_Oct_2025_retention.xlsx
```

### All-cohorts batch mode
```
python main.py --data data/
```

```
data/Cohort Oct 2023/   ──┐
data/Cohort Nov 2023/   ──┤   Steps 1–4 run per cohort
data/Cohort Dec 2023/   ──┤   (load, cohort, VL, outcomes)
       ...              ──┤   Returns df + exceptions per cohort
data/Cohort Oct 2025/   ──┘
                              │
                              ▼
                     pd.concat(all_dfs)        ← one combined DataFrame
                     pd.concat(all_exceptions)
                              │
                              ▼
                     metrics.py (Step 5)       ← runs once on combined data
                              │
                              ▼
                     exporter.py (Step 6)      ← writes one workbook
                              │
                              ▼
                     output/All_Cohorts_retention.xlsx
```

---

## Key design decisions

| Decision | Rationale |
|---|---|
| `Settings` dataclass holds all constants | One place to change thresholds, columns, cohort window |
| Outcome classification is a pure function | Testable, deterministic, no side effects |
| `Not yet due` never enters denominators | Prevents artefacts from immature cohorts |
| Crude + net + adjusted retention all computed | Transparency — denominator must always be stated |
| IIT is provisional, not final | Triggers tracing; outcome updated after verification |
| Power BI connects to `Client Detail` sheet | Full client-level grain; all slicing done in Power BI |
| Period subfolder names derived automatically | `period_folder_name(cohort_start, milestone)` — zero config |
| Multiple xlsx in same subfolder = auto-merge | Supports multi-facility without any code change |
| Cohort column on every summary sheet | When multiple cohorts are combined, every row is unambiguous |

---

## Outcome priority order

1. Documented terminal / movement (`Died`, `Transferred Out`, `Stopped Treatment`) — if status date ≤ milestone
2. Returned to Treatment (`Active Restart` confirmed ≤ milestone)
3. 28-day IIT rule: days overdue at milestone ≥ `IIT_THRESHOLD_DAYS` (28)
4. `art_status == "IIT"` in RADET → always IIT (no secondary date condition)
5. Retained / Active
6. Unknown / Unresolved (data quality flag only)

> **Note:** A patient absent from a period RADET is automatically classified IIT.

---

## Multi-RADET (period) mode

When period RADETs are provided, outcome classification uses the patient's status
from the RADET snapshot closest to the review date, not the baseline:

```python
# Period RADET lookup: {patient_id: row_dict}
period_lookups = {
    3:  {pid: row, ...},   # 3-month RADET
    6:  {pid: row, ...},   # 6-month RADET
    12: {pid: row, ...},   # 12-month RADET
}

# Classification
period_row = period_lookups[m].get(patient_id)
if period_row is None:
    outcome = IIT          # absent from period RADET → IIT
else:
    outcome = classify(period_row)
```

If a period RADET folder is missing, the engine falls back to baseline-RADET
classification for that milestone and prints a warning.

---

## Output sheets and cohort labelling

| Sheet | Cohort column present | Grouped by |
|---|---|---|
| Program Summary | ✓ Cohort + Cohort month | State × Facility × Cohort × Milestone |
| Facility Xm | ✓ Cohort + Cohort month | Cohort × Facility |
| State Summary | ✓ Cohort + Cohort month | State × Cohort (all milestones side by side) |
| State Xm | ✓ Cohort + Cohort month | Cohort × State |
| Disagg Xm | ✓ Cohort + Cohort month | Cohort × State × Facility × Sex × Age band |
| Client Detail | ✓ cohort_label + cohort_month | One row per client |
| Data Quality | — | One row per excluded record |

Disaggregation sheets are produced for milestones: **3m, 6m, 12m, 24m**.

---

## Data quality checks (loader.py)

Records failing any check are routed to the **Data Quality** sheet, not silently dropped:

| Check | Exclusion reason |
|---|---|
| Missing patient ID, ART start, last pickup, ART status, or ARV months | `Missing critical field(s)` |
| `art_status` not in recognised value set | `Unrecognised ART status` |
| `art_status == "Invalid - Nonexistent"` | Silently removed (not counted as error) |
| ART start date after reference date | `ART start date in future` |

---

## Adding a new fiscal year

1. Edit `config/settings.py` → update `COHORT_START` and `COHORT_END`.
2. Create the corresponding cohort folders under `data/` with `baseline/` subfolders.
3. No other changes needed — period folder names are derived dynamically.

---

## Extending to multiple facilities / states

Drop multiple `.xlsx` files in the same subfolder — they are merged automatically.
The engine groups output by `Facility Name` and `State` from the RADET columns.

*Achieving Health Nigeria Initiative (AHNi) — Strategic Information / MEL Unit*
