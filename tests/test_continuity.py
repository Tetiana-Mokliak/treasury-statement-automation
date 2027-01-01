"""Синтетичні приклади послідовності руху без бухгалтерських файлів."""

import sys
import unittest
from datetime import date
from decimal import Decimal
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from reconcile_general_balances import continuity_issues


class ContinuityTests(unittest.TestCase):
    def setUp(self):
        self.first, self.middle, self.last = (date(2027, 1, n) for n in (7, 8, 11))
        self.days = {
            self.first: {(date(2026, 12, 31), 0, 100)},
            self.last: {(self.first, 100, 90)},
        }

    def issues(self, cutoff=None):
        return list(continuity_issues({"DEMO": self.days}, {}, cutoff))

    def test_no_calendar_gap_or_missing_predecessor_before_batch(self):
        self.assertEqual(self.issues(), [])

    def test_gap_and_balance_change(self):
        self.days[self.last] = {(self.middle, Decimal("120.25"), 100)}
        warning, = self.issues()
        self.assertEqual(warning[7], Decimal("20.25"))
        self.assertIn("08.01.2027", warning[8])
        self.assertEqual(self.issues(self.middle), [])

    def test_matching_balance_still_reports_missing_date(self):
        self.days[self.last] = {(self.middle, 100, 90)}
        warning, = self.issues()
        self.assertIn("08.01.2027", warning[8])
        self.assertEqual(warning[7], 0)

    def test_balance_only_does_not_invent_a_date(self):
        self.days[self.last] = {(None, 80, 90)}
        warning, = self.issues()
        self.assertEqual(warning[7], -20)
        self.assertNotIn("Немає виписки", warning[8])

    def test_conflict_does_not_select_an_arbitrary_balance(self):
        self.days[self.last].add((self.first, 120, 90))
        warning, = self.issues()
        self.assertIn("Суперечливі", warning[8])
        self.assertIsNone(warning[7])

    def test_same_suffix_different_accounts(self):
        self.days[self.last] = {(self.middle, 100, 90)}
        accounts = {"A123456": [("1234567", "2", "")],
                    "B123456": [("1234567", "2", "25010100")]}
        rows = list(continuity_issues({key: self.days for key in accounts}, accounts))
        self.assertIn("основний", rows[0][1])
        self.assertIn("транзит ККД 25010100", rows[1][1])
