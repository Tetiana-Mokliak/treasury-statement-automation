"""Малі публічні перевірки без бухгалтерських файлів."""
import sys
from datetime import date
from decimal import Decimal
from pathlib import Path
import unittest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from sdo_mvp import resolve_kekv, reconcile
from tuition_preview import tuition_preview


class SyntheticTests(unittest.TestCase):
    def test_tuition_duplicate_and_blank_purpose(self):
        own = "UA000000000000000000000000001"
        payer = "UA000000000000000000000000002"
        accounts = {own: [("1234567", "2", "")], payer: [("1234567", "2", "25010100")]}
        a = ["05.01.2027", own, "DEMO1C", "1", "05.01.2027", "0", "125,40", "", 1, payer]
        b = ["05.01.2027", own, "DEMO2C", "2", "05.01.2027", "0", "224,60", "", 1, payer]
        self.assertEqual(
            tuition_preview(accounts, [a, a, b]),
            ([(date(2027, 1, 5), "1234567", Decimal("350.00"))], []),
        )

    def test_kekv_conflict(self):
        self.assertEqual(resolve_kekv({"purpose": "КЕКВ2120", "kekv": "0000"}), "2120")
        with self.assertRaises(ValueError):
            resolve_kekv({"purpose": "КЕКВ2120", "kekv": "2111"})

    def test_statement_reconciliation(self):
        d = Decimal
        key = ("DEMO", date(2027, 1, 5))
        totals = {"opening": {d("100")}, "total_debit": {d("20")},
                  "total_credit": {d("35")}, "closing": {d("115")}}
        result, = reconcile({key: (d("20"), d("35"))}, {key: totals}, set())
        self.assertEqual(result[-2:], (d("115"), "Арифметика виписки збігається"))
