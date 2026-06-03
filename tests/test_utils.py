"""
tests/test_utils.py
Unit tests for engine/utils.py — date helpers and age banding.
Run with:  python -m unittest tests.test_utils -v
"""
import sys, os
sys.path.insert(0, os.path.dirname(os.path.dirname(__file__)))

import unittest
from datetime import date, timedelta
from config.settings import Settings
from engine.utils import add_months, age_band, safe_date, expected_next_appt

cfg = Settings()

class TestAddMonths(unittest.TestCase):
    def test_simple(self):
        self.assertEqual(add_months(date(2024,1,15), 3), date(2024,4,15))
    def test_year_rollover(self):
        self.assertEqual(add_months(date(2024,11,1), 3), date(2025,2,1))
    def test_end_of_month_leap(self):
        self.assertEqual(add_months(date(2024,1,31), 1), date(2024,2,29))
    def test_end_of_month_non_leap(self):
        self.assertEqual(add_months(date(2023,1,31), 1), date(2023,2,28))
    def test_twelve_months(self):
        self.assertEqual(add_months(date(2024,3,15), 12), date(2025,3,15))
    def test_twenty_four_months(self):
        self.assertEqual(add_months(date(2024,6,1), 24), date(2026,6,1))

class TestSafeDate(unittest.TestCase):
    def test_date_passthrough(self):
        d = date(2024,5,1)
        self.assertEqual(safe_date(d), d)
    def test_iso_string(self):
        self.assertEqual(safe_date("2024-05-01"), date(2024,5,1))
    def test_none_returns_none(self):
        self.assertIsNone(safe_date(None))
    def test_nan_returns_none(self):
        self.assertIsNone(safe_date(float("nan")))
    def test_invalid_string_returns_none(self):
        self.assertIsNone(safe_date("not-a-date"))

class TestAgeBand(unittest.TestCase):
    def test_infant(self):     self.assertEqual(age_band(0, cfg), "<1")
    def test_child(self):      self.assertEqual(age_band(3, cfg), "1–4")
    def test_adolescent(self): self.assertEqual(age_band(15, cfg), "15–19")
    def test_adult(self):      self.assertEqual(age_band(34, cfg), "30–34")
    def test_older(self):      self.assertEqual(age_band(55, cfg), "50+")
    def test_none(self):       self.assertEqual(age_band(None, cfg), "Unknown")
    def test_boundary_14(self):self.assertEqual(age_band(14, cfg), "10–14")
    def test_boundary_15(self):self.assertEqual(age_band(15, cfg), "15–19")

class TestExpectedNextAppt(unittest.TestCase):
    def test_basic(self):
        pickup = date(2024,1,1)
        self.assertEqual(expected_next_appt(pickup, 3), pickup + timedelta(days=90))
    def test_none_pickup(self):
        self.assertIsNone(expected_next_appt(None, 3))
    def test_none_months(self):
        self.assertIsNone(expected_next_appt(date(2024,1,1), None))

if __name__ == "__main__":
    unittest.main()
