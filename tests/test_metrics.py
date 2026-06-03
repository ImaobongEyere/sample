"""
tests/test_metrics.py
Unit tests for metric computation.
Run with:  python -m unittest tests.test_metrics -v
"""
import sys, os
sys.path.insert(0, os.path.dirname(os.path.dirname(__file__)))

import unittest
import pandas as pd
from config.settings import Settings
from engine.metrics import _compute_group_metrics, _safe_pct

cfg = Settings()

def _make_group(outcomes, vl_suppressed=None):
    n = len(outcomes)
    vl = vl_suppressed or [False]*n
    return pd.DataFrame({
        "outcome_12m":   outcomes,
        "vl_has_result": [v is not None for v in vl],
        "vl_suppressed": [bool(v) for v in vl],
    })

class TestSafePct(unittest.TestCase):
    def test_normal(self):          self.assertEqual(_safe_pct(80, 100), 80.0)
    def test_zero_denominator(self):self.assertIsNone(_safe_pct(5, 0))
    def test_rounding(self):        self.assertEqual(_safe_pct(1, 3), 33.3)

class TestComputeGroupMetrics(unittest.TestCase):
    def test_all_retained(self):
        grp = _make_group([cfg.OUTCOME_RETAINED]*10, [True]*10)
        m = _compute_group_metrics(grp, 12, cfg)
        self.assertEqual(m["Cohort size (n)"], 10)
        self.assertEqual(m["Retained/Active (n)"], 10)
        self.assertEqual(m["Crude retention (%)"], 100.0)
        self.assertEqual(m["VL suppression among tested (%)"], 100.0)

    def test_mixed_outcomes(self):
        outcomes = ([cfg.OUTCOME_RETAINED]*7 + [cfg.OUTCOME_IIT]*2 + [cfg.OUTCOME_TRANSFER])
        grp = _make_group(outcomes, [True]*7+[False]*3)
        m = _compute_group_metrics(grp, 12, cfg)
        self.assertEqual(m["Cohort size (n)"], 10)
        self.assertEqual(m["Retained/Active (n)"], 7)
        self.assertEqual(m["IIT (n)"], 2)
        self.assertEqual(m["Net denominator"], 9)
        self.assertEqual(m["Net retention (%)"], round(7/9*100, 1))

    def test_rtt_counted_as_retained(self):
        outcomes = [cfg.OUTCOME_RETAINED]*5 + [cfg.OUTCOME_RTT]*3 + [cfg.OUTCOME_DIED]*2
        grp = _make_group(outcomes)
        m = _compute_group_metrics(grp, 12, cfg)
        self.assertEqual(m["Retained/Active (n)"], 8)
        self.assertEqual(m["Died (n)"], 2)
        self.assertEqual(m["Adjusted denominator"], 8)

    def test_empty_group(self):
        grp = _make_group([])
        m = _compute_group_metrics(grp, 12, cfg)
        self.assertEqual(m["Cohort size (n)"], 0)
        self.assertIsNone(m["Crude retention (%)"])

if __name__ == "__main__":
    unittest.main()
