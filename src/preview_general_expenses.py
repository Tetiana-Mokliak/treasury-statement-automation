"""Перегляд дебетових операцій 2м для підтвердження касових видатків."""

import argparse
import csv
import re
import sys
from collections import defaultdict
from pathlib import Path
from subprocess import CalledProcessError

from prior_year_returns import is_prior_year_return
from read_sdo_pdf import read_pdf
from sdo_mvp import ZERO, date, load_accounts, money, resolve_kekv


ELECTRICITY_DISTRIBUTION = re.compile(
    r"\bрозпод[іi]л\w*\s+(?:електричн\w*\s+енерг[іi]\w*|електроенерг[іi]\w*)\b",
    re.IGNORECASE,
)


def preview_expenses(accounts, rows, *, target_fund="0", book_title="Касові видатки"):
    operations = defaultdict(set)
    for day, account, operation, _, _, debit, credit, purpose, _, fields, recipient in rows:
        _, codes = fields
        operations[date(day), account, operation].add(
            (money(debit), money(credit), purpose, codes, recipient)
        )

    for (day, account, operation), versions in sorted(operations.items()):
        if not any(debit > ZERO for debit, _, _, _, _ in versions):
            continue
        matches = accounts.get(account, [])
        if len(matches) != 1:
            yield day, account, operation, "", "", "", "", "", "IBAN потребує перевірки", ""
            continue
        program, fund, account_kkd = matches[0]
        if account_kkd or fund != target_fund:
            continue
        if len(versions) != 1:
            yield day, account, operation, program, "", "", "", "", "Суперечливий повтор", ""
            continue

        debit, credit, purpose, codes, recipient = next(iter(versions))
        if target_fund == "0" and is_prior_year_return(
            day, operation, debit, credit, purpose, codes, recipient
        ):
            continue
        kekv = book = description = ""
        try:
            if credit or not operation.endswith("D") or debit <= ZERO:
                raise ValueError("Суми та тип операції потребують перевірки")
            if not re.fullmatch(r"[0-9]{7}", program):
                raise ValueError("КПКВ з довідника потребує перевірки")
            explicit_codes = set(codes) - {"0000"}
            if len(explicit_codes) > 1:
                raise ValueError("Поля КЕКВ суперечать одне одному")
            kekv = resolve_kekv({"purpose": purpose, "kekv": next(iter(explicit_codes), "")})
        except ValueError as error:
            reason = str(error)
        else:
            book = f"{book_title} ({day:%m}).xlsx"
            payroll = kekv == "2111" and re.search(
                r"\b(?:зароб[іi]тн\w*\s+плат\w*|зарплат\w*|проф[\s-]*внеск\w*)\b",
                purpose,
                re.IGNORECASE,
            )
            vat = target_fund == "2" and kekv == "2800" and re.match(
                r"^\s*(?:[0-9]{3}\s+)?[0-9]{7}\s*[;,]\s*2800\s*[;,]\s*сплата\s+ПДВ\b",
                purpose,
                re.IGNORECASE,
            )
            separately_reviewed = re.search(
                r"\b(?:пдфо|єсв|військов\w*\s+зб[іо]р\w*|"
                r"подат\w*\s+на\s+доходи\s+фізичн\w*\s+осіб|"
                r"єдин\w*\s+(?:соціальн\w*\s+)?внес\w*)\b",
                purpose.casefold().replace("i", "і").replace("ï", "ї"),
            )
            ordinary_general_expense = target_fund == "0" and not separately_reviewed
            electricity_distribution = (
                target_fund == "2" and kekv == "2273"
                and ELECTRICITY_DISTRIBUTION.search(purpose)
            )
            if payroll or vat or ordinary_general_expense or electricity_distribution:
                payment = re.sub(
                    r"^\s*(?:[0-9]{3}\s+)?[0-9]{7}\s*[;,]\s*[0-9]{4}\s*[;,]\s*",
                    "", purpose,
                ).strip()
                if recipient and payment:
                    description = f"{payment} ({recipient})"
                    reason = "Касовий видаток"
                else:
                    reason = "Потрібно підтвердити зміст оплати або назву отримувача"
            else:
                reason = "Підтвердити, що це касовий видаток"

        yield day, account, operation, program, kekv, debit, book, purpose, reason, description


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("statement", type=Path, help="Один PDF СДО")
    parser.add_argument("accounts", type=Path, help="Довідник рахунків XLSX")
    args = parser.parse_args()
    try:
        rows = list(read_pdf(args.statement, include_funding_fields=True, include_recipient_name=True))
        if not rows:
            raise ValueError("У PDF не знайдено операцій")
        candidates = list(preview_expenses(load_accounts(args.accounts), rows))
    except (OSError, ValueError, KeyError, CalledProcessError) as error:
        parser.exit(1, f"Перегляд зупинено: {error}\n")
    table = csv.writer(sys.stdout, delimiter=";")
    table.writerow(["Дата за", "Рахунок", "Тип операції", "КПКВ", "КЕКВ", "Сума",
                    "Можлива книга", "Призначення", "Результат перевірки", "Зміст"])
    for day, account, operation, program, kekv, amount, book, purpose, reason, description in candidates:
        displayed = f"{amount:.2f}".replace(".", ",") if amount != "" else ""
        table.writerow([day.strftime("%d.%m.%Y"), account, operation, program, kekv,
                        displayed, book, purpose, reason, description])


if __name__ == "__main__":
    main()
