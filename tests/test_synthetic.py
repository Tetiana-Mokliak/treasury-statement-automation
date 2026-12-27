"""Малі публічні перевірки без бухгалтерських файлів."""
import sys
from datetime import date
from decimal import Decimal
from pathlib import Path
import unittest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from preview_general_restorations import preview_restorations
from preview_all_funds import preview_all, READY, REVIEW
from cash_rules import SKIPPED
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
        self.assertFalse(postings)
        self.assertEqual([r[-1] for r in issues], [SKIPPED, SKIPPED])
        returned = ["05.01.2027", own, "DEMO2C", "2", "05.01.2027", "0", "12,34",
                    "1234567;2210;повернення коштів", 1, "OTHER", ("", ("0000",)), "Платник", ""]
        rows = [debit + ["", ""], credit + ["", ""], returned, returned]
        result = preview_all(accounts, rows)
        self.assertEqual(sum(r[9] == SKIPPED for r in result), 2)
        self.assertEqual([(r[7], r[5], r[6]) for r in result if r[9] == READY],
                         [("DEMO2C", "2210", Decimal("-12.34"))])

    def test_cash_codes(self):
        for fund, title in (("0", "Касові видатки"), ("2", "Касові видатки СФ"),
                            ("3", "Касові видатки ІД")):
            accounts = {"OWN": [("1234567", fund, "")]}
            for purpose, codes, status in (
                ("1234567;2273;оплата активної електроенергії", ("0000",), READY),
                ("1234567;2273;оплата послуги", ("2273",), READY),
                ("1234567;2273;інша оплата", (), READY),
                ("1234567;2273;оплата", ("2240",), REVIEW),
                ("оплата", ("2273",), REVIEW),
                ("1234567;0000;рух", ("2273",), SKIPPED),
                ("1234567;0000;рух", ("0000",), SKIPPED),
            ):
                with self.subTest(fund=fund, purpose=purpose, codes=codes):
                    row = ["05.01.2027", "OWN", "1D", "1", "05.01.2027", "12,34", "0",
                           purpose, 1, "OTHER", ("", codes), "", "Отримувач"]
                    item, = preview_all(accounts, [row, row])
                    self.assertEqual((item[6], item[9]), (Decimal("12.34"), status))
                    self.assertEqual(item[3], f"{title} (01).xlsx" if status == READY else "")
                    if status == READY:
                        self.assertEqual(item[5], "2273")

    def test_cash_return(self):
        for fund in ("0", "2", "3"):
            accounts = {"OWN": [("1234567", fund, "")]}
            for code, control, status in (("2210", "0000", READY), ("2210", "2273", REVIEW),
                                          ("0000", "2210", SKIPPED), ("", "2210", REVIEW)):
                row = ["05.01.2027", "OWN", "2C", "2", "05.01.2027", "0", "12,34",
                       f"1234567;{code};повернення коштів", 1, "OTHER", ("", (control,)), "Тест", ""]
                item, = preview_all(accounts, [row])
                self.assertEqual(item[9], status)
                if status == READY:
                    self.assertEqual(item[5:7], ("2210", Decimal("-12.34")))

    def test_statement_reconciliation(self):
        d = Decimal
        key = ("DEMO", date(2027, 1, 5))
        totals = {"opening": {d("100")}, "total_debit": {d("20")},
                  "total_credit": {d("35")}, "closing": {d("115")}}
        result, = reconcile({key: (d("20"), d("35"))}, {key: totals}, set())
        self.assertEqual(result[-2:], (d("115"), "Арифметика виписки збігається"))
