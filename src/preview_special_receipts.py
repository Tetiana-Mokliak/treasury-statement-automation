"""Попередній перегляд благодійних надходжень 4-2м з одного PDF."""

import argparse
import csv
import re
import sys
from collections import defaultdict
from pathlib import Path
from subprocess import CalledProcessError

from read_sdo_pdf import read_pdf
from sdo_mvp import ZERO, date, load_accounts, money

CHARITY_CODE = "25020100"
CERTIFICATE = re.compile(
    r"\bдов(?:ідка)?\.?\s*надх(?:одження)?\.?\s*[ув]\s*"
    r"(?:н\.?\s*ф\.?|натуральн\w*\s+форм\w*)",
    re.IGNORECASE,
)
FIELDS = {
    "ККД": re.compile(r"\bККД\s*:\s*(\d{8})\b", re.IGNORECASE),
    "КЕКВ": re.compile(r"\bКЕКВ\s*:\s*(\d{4})\b", re.IGNORECASE),
}


def receipt_column(purpose):
    income_codes = set(FIELDS["ККД"].findall(purpose))
    expense_codes = set(FIELDS["КЕКВ"].findall(purpose)) - {"0000"}
    has_certificate = CERTIFICATE.search(purpose) is not None
    if not has_certificate and not (income_codes and expense_codes):
        return "C"
    if not has_certificate or income_codes != {CHARITY_CODE} or len(expense_codes) != 1:
        raise ValueError("Неповні або неоднозначні поля натуральної довідки")
    return "D"


def preview_receipts(accounts, rows):
    operations = defaultdict(set)
    for day, account, operation, _, _, debit, credit, purpose, _, payer in rows:
        operations[date(day), account, operation].add(
            (money(debit), money(credit), purpose, payer)
        )

    postings, issues = [], []
    for key, versions in sorted(operations.items()):
        day, account, operation = key
        if not any(credit > ZERO for _, credit, _, _ in versions):
            continue
        matches = accounts.get(account, [])
        if len(matches) != 1:
            issues.append((*key, "Власний IBAN потребує перевірки"))
            continue
        program, fund, own_kkd = matches[0]
        if own_kkd or fund != "3":
            continue

        try:
            if len(versions) != 1:
                raise ValueError("Суперечливий повтор")
            debit, credit, purpose, payer = next(iter(versions))
            if debit or not operation.endswith("C") or not re.fullmatch(r"[0-9]{7}", program):
                raise ValueError("Напрям операції або КПКВ потребує перевірки")
            payer_matches = accounts.get(payer, [])
            if len(payer_matches) != 1 or not payer_matches[0][2]:
                raise ValueError("ККД платника потребує перевірки")
            if payer_matches[0][2] != CHARITY_CODE:
                raise ValueError("ККД платника поза межами цього перегляду")
            column = receipt_column(purpose)
        except ValueError as error:
            issues.append((*key, str(error)))
            continue
        book = f"Надходження ІД ({day:%m}).xlsx"
        postings.append((day, program, book, column, credit, operation))
    return postings, issues


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("statement", type=Path, help="Один PDF СДО")
    parser.add_argument("accounts", type=Path, help="Довідник рахунків XLSX")
    args = parser.parse_args()
    try:
        rows = list(read_pdf(args.statement, include_counterparty=True))
        if not rows:
            raise ValueError("У PDF не знайдено операцій")
        postings, issues = preview_receipts(load_accounts(args.accounts), rows)
    except (OSError, ValueError, KeyError, CalledProcessError) as error:
        parser.exit(1, f"Перегляд зупинено: {error}\n")

    table = csv.writer(sys.stdout, delimiter=";")
    table.writerow(["Дата за", "КПКВ", "Книга", "Колонка", "Сума", "Тип операції"])
    for day, program, book, column, amount, operation in postings:
        table.writerow([day.strftime("%d.%m.%Y"), program, book, column,
                        f"{amount:.2f}".replace(".", ","), operation])
    for day, account, operation, reason in issues:
        print(f"{day:%d.%m.%Y} | {account} | {operation} | {reason}", file=sys.stderr)


if __name__ == "__main__":
    main()
