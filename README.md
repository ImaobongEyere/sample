# ART Cohort Retention Engine

**AHNi / ACE-1 Project — BAYCentral Framework | Guideline v2.0**

Automated ART cohort retention analysis pipeline that moves RADET line-listed data
through cohort construction, outcome classification, and metric computation to a
Power BI-ready multi-sheet Excel workbook.

---

## Quick start

```bash
# 1. Install dependencies
pip install -r requirements.txt

# 2. Place RADET files in the correct per-cohort folder structure (see below)

# 3. Run a single cohort
python main.py --data "data/Cohort Oct 2025"
# → output/Cohort_Oct_2025_retention.xlsx

# 4. Run ALL cohorts at once — produces ONE combined workbook
python main.py --data data/
# → output/All_Cohorts_retention.xlsx

# 5. Optional overrides
python main.py --data "data/Cohort Oct 2023" --output results/oct2023.xlsx --ref-date 2026-03-31
```

---

## Folder structure

Each cohort lives in its own folder. Inside it, drop the relevant RADET files:

```
data/
├── Cohort Oct 2023/
│   ├── baseline/        ← Oct 2023 RADET (cohort denominator)
│   ├── jan2024/         ← Jan 2024 RADET  (3-month review)
│   ├── apr2024/         ← Apr 2024 RADET  (6-month review)
│   ├── oct2024/         ← Oct 2024 RADET  (12-month review)
│   └── oct2025/         ← Oct 2025 RADET  (24-month review)
│
├── Cohort Nov 2023/
│   ├── baseline/        ← Nov 2023 RADET
│   ├── feb2024/         ← Feb 2024 RADET  (3-month)
│   ├── may2024/         ← May 2024 RADET  (6-month)
│   ├── nov2024/         ← Nov 2024 RADET  (12-month)
│   └── nov2025/         ← Nov 2025 RADET  (24-month)
│
└── Cohort Oct 2025/
    ├── baseline/
    ├── jan2026/
    ├── apr2026/
    ├── oct2026/
    └── oct2027/
```

**Period subfolder names are derived automatically** from the cohort start month — no configuration needed.

### Multiple facilities

Drop **multiple `.xlsx` files** in the same subfolder — the engine merges them automatically.

```
baseline/
├── Facility_A_RADET.xlsx
└── Facility_B_RADET.xlsx
```

### RADET sheet names

The engine auto-detects any of these sheet names (case-insensitive):
`radet`, `CombinedRADET`, `radet_data`, `Sheet1` — falls back to the first sheet otherwise.

---

## Project structure

```
art_cohort_project/
├── main.py              ← CLI entry point
├── config/settings.py   ← All constants and column mappings
├── engine/
│   ├── loader.py        ← RADET ingestion and validation
│   ├── cohort.py        ← Cohort construction and milestone scheduling
│   ├── vl.py            ← Viral load classification
│   ├── outcomes.py      ← 7-category outcome classification
│   ├── metrics.py       ← Retention metric computation
│   ├── exporter.py      ← Excel workbook generation
│   └── utils.py         ← Shared helpers
├── tests/               ← pytest unit tests
└── docs/ARCHITECTURE.md ← Full architecture documentation
```

See [`docs/ARCHITECTURE.md`](docs/ARCHITECTURE.md) for the full pipeline design.

---

## Output workbook sheets

### Single cohort (`--data "data/Cohort Oct 2025"`)
→ `output/Cohort_Oct_2025_retention.xlsx`

### All cohorts (`--data data/`)
→ `output/All_Cohorts_retention.xlsx`

| Sheet | Contents |
|---|---|
| Cover | Run metadata, parameters, colour key |
| Program Summary | One row per **State × Facility × Cohort × Milestone**, all metrics |
| Facility 3m / 6m / 12m / 24m | Facility breakdown per milestone — shows **Cohort** column |
| State Summary | All milestones side by side per **State × Cohort** |
| State 3m / 6m / 12m / 24m | State-level aggregations per milestone — shows **Cohort** column |
| Disagg 3m / 6m / 12m / 24m | Sex × PEPFAR age band breakdown — shows **Cohort** column |
| Client Detail | Full client-level table (direct Power BI source) |
| Data Quality | Exception report for excluded records |

Every sheet that carries numeric data includes a **Cohort** and **Cohort month** column
so rows are always unambiguous when multiple cohorts are combined.

---

## Metrics computed

- **Crude retention (%)** — retained ÷ original cohort size
- **Net retention (%)** — retained ÷ (cohort − transfers-out)
- **Adjusted retention (%)** — retained ÷ (net cohort − confirmed deaths)
- **IIT rate (%)** — IIT ÷ cohort size
- **Mortality rate (%)** — confirmed deaths ÷ cohort size
- **Transfer-out rate (%)** — transfers-out ÷ cohort size
- **Unresolved rate (%)** — unknown outcomes ÷ cohort size *(data quality indicator)*
- **VL coverage among retained (%)**
- **VL suppression among tested (%)**
- **Retained & suppressed (%)** — composite program impact indicator

---

## IIT definition

A client is classified as having **interrupted treatment** when there has been no
clinical contact or ARV pick-up for **28 or more days** after the last scheduled
appointment (last pickup date + months of ARV dispensed × 30 days).

This aligns with the **PEPFAR MER** definition and is applied uniformly.

Any patient whose RADET shows `art_status = "IIT"` is always classified as IIT —
no secondary date condition is applied.

---

## Outcome categories (mutually exclusive)

| Category | Description |
|---|---|
| Retained/Active | On treatment, no current interruption |
| Returned to Treatment (RTT) | Previously interrupted, re-engaged |
| IIT | ≥ 28 days overdue — provisional, triggers tracing |
| Transferred Out | Documented transfer to another facility |
| Stopped Treatment | Formally discontinued ART |
| Died | Documented and verified death |
| Unknown/Unresolved | Cannot be determined — data quality flag |

---

## Colour coding (Excel)

| Colour | Retention / Suppression | IIT / Unresolved rate |
|---|---|---|
| 🟢 Green | ≥ 85% | ≤ 5% |
| 🟡 Amber | 70 – 84% | 6 – 15% |
| 🔴 Red | < 70% | > 15% |

---

## Running tests

```bash
pytest tests/ -v
```

---

## Adapting to a new fiscal year

Edit `config/settings.py` and update `COHORT_START` and `COHORT_END`.
No other changes are needed.

---

## Requirements

- Python ≥ 3.11
- pandas, openpyxl, numpy (see `requirements.txt`)

---

*Achieving Health Nigeria Initiative (AHNi) — Strategic Information / MEL Unit*
