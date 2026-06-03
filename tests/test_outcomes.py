"""
tests/test_outcomes.py
Unit tests for outcome classification logic.
Run with:  python -m unittest tests.test_outcomes -v
"""
import sys, os
sys.path.insert(0, os.path.dirname(os.path.dirname(__file__)))

import unittest
from datetime import date, timedelta
import pandas as pd
from config.settings import Settings
from engine.outcomes import _classify_one

cfg = Settings()
MILESTONE = date(2025,4,1)

def _row(art_status="Active", status_date=date(2025,3,1),
         last_pickup=date(2025,2,1), arv_months=3):
    pickup = last_pickup
    next_appt = pickup + timedelta(days=arv_months*30) if pickup else None
    return pd.Series({
        cfg.COL["art_status"]:      art_status,
        cfg.COL["art_status_date"]: status_date,
        "_last_pickup":             pickup,
        "_next_appt":               next_appt,
    })

class TestRetained(unittest.TestCase):
    def test_active_within_window(self):
        r = _row("Active", date(2025,3,15), date(2025,1,15), arv_months=3)
        self.assertEqual(_classify_one(r, MILESTONE, cfg), cfg.OUTCOME_RETAINED)
    def test_active_restart_is_rtt(self):
        r = _row("Active Restart", date(2025,3,1), date(2025,2,1), arv_months=2)
        self.assertEqual(_classify_one(r, MILESTONE, cfg), cfg.OUTCOME_RTT)

class TestIIT(unittest.TestCase):
    def test_iit_by_28_day_rule(self):
        r = _row("IIT", date(2025,3,10), last_pickup=date(2025,1,1), arv_months=2)
        self.assertEqual(_classify_one(r, MILESTONE, cfg), cfg.OUTCOME_IIT)
    def test_not_iit_if_27_days_overdue(self):
        r = _row("Active", date(2025,3,1), last_pickup=date(2025,2,3), arv_months=1)
        self.assertEqual(_classify_one(r, MILESTONE, cfg), cfg.OUTCOME_RETAINED)
    def test_iit_then_rtt(self):
        r = _row("Active Restart", date(2025,3,20), last_pickup=date(2025,1,1), arv_months=1)
        self.assertEqual(_classify_one(r, MILESTONE, cfg), cfg.OUTCOME_RTT)

class TestTerminalOutcomes(unittest.TestCase):
    def test_died_before_milestone(self):
        r = _row("Died", date(2025,2,10))
        self.assertEqual(_classify_one(r, MILESTONE, cfg), cfg.OUTCOME_DIED)
    def test_transferred_out(self):
        r = _row("Transferred Out", date(2025,1,20))
        self.assertEqual(_classify_one(r, MILESTONE, cfg), cfg.OUTCOME_TRANSFER)
    def test_stopped_treatment(self):
        r = _row("Stopped Treatment", date(2025,3,5))
        self.assertEqual(_classify_one(r, MILESTONE, cfg), cfg.OUTCOME_STOPPED)

if __name__ == "__main__":
    unittest.main()
