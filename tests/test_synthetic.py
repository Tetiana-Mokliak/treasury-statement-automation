"""Малі публічні перевірки без бухгалтерських файлів."""
import sys
from datetime import date
from decimal import Decimal
from pathlib import Path
import unittest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from preview_general_restorations import preview_restorations
from preview_special_receipts import natural_expenses, receipt_column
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

    def test_special_receipt_without_certificate(self):
        self.assertEqual(receipt_column("Умовне призначення"), "C")
        self.assertEqual(receipt_column(""), "C")

    def test_natural_certificate_with_variable_amount(self):
        for amount in ("12.34", "987.65"):
            with self.subTest(amount=amount):
                purpose = f"Дов.надх.у НФ;ККД:25020100-{amount};КЕКВ:3110-{amount}"
                self.assertEqual(receipt_column(purpose), "D")

    def test_incomplete_natural_certificate(self):
        with self.assertRaisesRegex(ValueError, "Неповні"):
            receipt_column("Дов.надх.у НФ;ККД:25020100-12.34")

    def test_natural_allocation(self):
        purpose = "Дов.надх.у НФ;ККД:25020100-1500.00;КЕКВ:3110-1200.00;КЕКВ:2210-300.00"
        self.assertEqual(receipt_column(purpose), "D")
        self.assertEqual(
            natural_expenses(purpose, Decimal("1500")),
            [("2210", Decimal("300")), ("3110", Decimal("1200"))],
        )
        with self.assertRaisesRegex(ValueError, "не збігається"):
            natural_expenses(purpose, Decimal("1501"))

    def test_general_restoration_pair(self):
        own = "UA000000000000000000000000003"
        accounts = {own: [("1234567", "0", "")]}
        purpose = "вiдновлення касових видаткiв на КЕКВ 2210"
        debit = ["05.01.2027", own, "DEMO1D", "1", "05.01.2027",
                 "12,34", "0", purpose, 1, own, ("", ("0000",))]
        credit = ["05.01.2027", own, "DEMO1C", "1", "05.01.2027",
                  "0", "12,34", purpose, 1, own, ("", ("2210",))]
        postings, issues = preview_restorations(accounts, [debit, credit, credit])
        self.assertFalse(issues)
        self.assertEqual(len(postings), 1)
        self.assertEqual(postings[0][1:4], ("1234567", "2210", Decimal("-12.34")))
        postings, issues = preview_restorations(accounts, [credit])
        self.assertFalse(postings)
        self.assertIn("пари", issues[0][-1])

    def test_statement_reconciliation(self):
        d = Decimal
        key = ("DEMO", date(2027, 1, 5))
        totals = {"opening": {d("100")}, "total_debit": {d("20")},
                  "total_credit": {d("35")}, "closing": {d("115")}}
        result, = reconcile({key: (d("20"), d("35"))}, {key: totals}, set())
        self.assertEqual(result[-2:], (d("115"), "Арифметика виписки збігається"))
