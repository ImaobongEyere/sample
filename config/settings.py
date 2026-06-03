"""
config/settings.py
──────────────────
Central configuration for the ART Cohort Retention Engine.
All constants, thresholds, column mappings, and cohort parameters live here.
Change this file — nothing else — when adapting the engine to a new fiscal year,
a different IIT threshold, or a new RADET schema.
"""

from dataclasses import dataclass, field
from datetime import date
from typing import ClassVar


@dataclass
class Settings:
    # ── Runtime ──────────────────────────────────────────────────────────────
    ref_date: date = field(default_factory=date.today)

    # ── Cohort window (PEPFAR Oct–Sep fiscal cycle) ───────────────────────────
    COHORT_START: date = date(2022, 3, 1)
    COHORT_END:   date = date(2026, 9, 30)

    # ── Milestone review points (months from ART start) ───────────────────────
    MILESTONES: list[int] = field(default_factory=lambda: [3, 6, 12, 24, 36, 48])

    # ── Clinical thresholds ───────────────────────────────────────────────────
    IIT_THRESHOLD_DAYS:        int = 28     # PEPFAR MER definition
    VL_SUPPRESSED_THRESHOLD:   int = 1000   # c/mL — TX_PVLS definition

    # ── PEPFAR standard age bands (non-overlapping) ───────────────────────────
    AGE_BANDS: ClassVar[list[tuple[int, int, str]]] = [
        (0,   0,   "<1"),
        (1,   4,   "1–4"),
        (5,   9,   "5–9"),
        (10,  14,  "10–14"),
        (15,  19,  "15–19"),
        (20,  24,  "20–24"),
        (25,  29,  "25–29"),
        (30,  34,  "30–34"),
        (35,  39,  "35–39"),
        (40,  44,  "40–44"),
        (45,  49,  "45–49"),
        (50,  999, "50+"),
    ]

    # ── RADET column → internal name map ─────────────────────────────────────
    COL: ClassVar[dict[str, str]] = {
        "patient_id":      "Patient ID",
        "state":           "State",
        "lga":             "L.G.A",
        "facility":        "Facility Name",
        "datim_id":        "DatimId",
        "sex":             "Sex",
        "dob":             "Date of Birth (yyyy-mm-dd)",
        "age":             "Age",
        "pregnancy":       "Pregnancy Status",
        "care_entry":      "Care Entry Point",
        "art_start":       "ART Start Date (yyyy-mm-dd)",
        "last_pickup":     "Last Pickup Date (yyyy-mm-dd)",
        "arv_months":      "Months of ARV Refill",
        "art_status":      "Current ART Status",
        "art_status_date": "Date of Current ART Status",
        "prev_status":     "Previous ART Status",
        "vl_result":       "Current Viral Load (c/ml)",
        "vl_date":         "Date of Current Viral Load (yyyy-mm-dd)",
        "vl_eligibility":  "Viral Load Eligibility Status",
        "client_verify":   "Client Verification Outcome",
        "transfer_in":     "Care Entry Point",
        "reg_date":        "Date of Registration",
    }

    # ── Outcome labels (canonical strings used throughout) ───────────────────
    OUTCOME_RETAINED: ClassVar[str] = "Retained/Active"
    OUTCOME_IIT:      ClassVar[str] = "IIT"
    OUTCOME_RTT:      ClassVar[str] = "Returned to Treatment"
    OUTCOME_TRANSFER: ClassVar[str] = "Transferred Out"
    OUTCOME_STOPPED:  ClassVar[str] = "Stopped Treatment"
    OUTCOME_DIED:     ClassVar[str] = "Died"
    OUTCOME_UNKNOWN:  ClassVar[str] = "Unknown/Unresolved"
    OUTCOME_NOT_DUE:  ClassVar[str] = "Not yet due"

    # Map from RADET 'Current ART Status' values → internal outcome labels
    STATUS_MAP: ClassVar[dict[str, str]] = {
        "Active":            "Retained/Active",
        "Active Restart":    "Returned to Treatment",
        "IIT":               "IIT",
        "Transferred Out":   "Transferred Out",
        "Stopped Treatment": "Stopped Treatment",
        "Died":              "Died",
    }

    # Ordered list for consistent display in tables and charts
    OUTCOME_ORDER: ClassVar[list[str]] = [
        "Retained/Active",
        "Returned to Treatment",
        "IIT",
        "Transferred Out",
        "Stopped Treatment",
        "Died",
        "Unknown/Unresolved",
    ]

    # ── Excel colour palette ──────────────────────────────────────────────────
    COLOURS: ClassVar[dict[str, str]] = {
        "header_bg":  "1F497D",
        "header_fg":  "FFFFFF",
        "alt_row":    "DCE6F1",
        "good":       "C6EFCE",   # retention ≥ 85%
        "warn":       "FFEB9C",   # retention 70–84%
        "bad":        "FFC7CE",   # retention < 70%
        "section":    "BDD7EE",
    }

    # Percentage metric columns (used for conditional formatting in Excel)
    PCT_RETENTION_COLS: ClassVar[set[str]] = {
        "Crude retention (%)",
        "Net retention (%)",
        "Adjusted retention (%)",
        "VL suppression among tested (%)",
        "Retained & suppressed (%)",
    }
    PCT_ALERT_COLS: ClassVar[set[str]] = {
        "IIT rate (%)",
        "Unresolved rate (%)",
    }
