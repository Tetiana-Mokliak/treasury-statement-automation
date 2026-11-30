"""Попередній перегляд благодійних надходжень 4-2м з PDF або папки."""

import argparse
import csv
import re
import sys
from collections import defaultdict
from decimal import InvalidOperation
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


EXPENSE_FIELD = re.compile(
    r"\bКЕКВ\s*:\s*(\d{4})\s*-\s*"
    r"(\d+(?:[ \u00a0]\d{3})*(?:[.,]\d{1,2})?)(?=[ \t]*(?:;|$))",
    re.IGNORECASE,
)


def receipt_column(purpose):
    income_codes = set(FIELDS["ККД"].findall(purpose))
    expense_codes = set(FIELDS["КЕКВ"].findall(purpose)) - {"0000"}
    has_certificate = CERTIFICATE.search(purpose) is not None
    if not has_certificate and not (income_codes and expense_codes):
        return "C"
    if not has_certificate or income_codes != {CHARITY_CODE} or not expense_codes:
        raise ValueError("Неповні або неоднозначні поля натуральної довідки")
    return "D"


def natural_expenses(purpose, receipt_amount):
    fields = FIELDS["КЕКВ"].findall(purpose)
    amounts = EXPENSE_FIELD.findall(purpose)
    if not fields or [code for code, _ in amounts] != fields or "0000" in fields:
        raise ValueError("Не прочитано суми за всіма КЕКВ натуральної довідки")

    totals = defaultdict(lambda: ZERO)
    for code, value in amounts:
        amount = money(value)
        if amount <= ZERO:
            raise ValueError("Сума видатку за КЕКВ має бути додатною")
        totals[code] += amount
    if sum(totals.values(), ZERO) != receipt_amount:
        raise ValueError("Підсумок видатків за КЕКВ не збігається з кредитом виписки")
    return sorted(totals.items())


def preview_receipts(accounts, rows, *, include_expenses=False, natural_sources=None):
    operations = defaultdict(set)
    for day, account, operation, _, _, debit, credit, purpose, _, payer in rows:
        operations[date(day), account, operation].add(
            (money(debit), money(credit), purpose, payer)
        )

    postings, issues, expenses = [], [], []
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
            allocation = natural_expenses(purpose, credit) if column == "D" else []
        except (ValueError, InvalidOperation) as error:
            issues.append((*key, str(error)))
            continue
        book = f"Надходження ІД ({day:%m}).xlsx"
        postings.append((day, program, book, column, credit, operation))
        if column == "D" and natural_sources is not None:
            natural_sources.add(key)
        expense_book = f"Касові видатки ІД ({day:%m}).xlsx"
        expenses.extend((day, program, expense_book, code, amount, operation)
                        for code, amount in allocation)
    if include_expenses:
        return postings, issues, expenses
    return postings, issues


def read_preview_rows(source):
    if source.is_dir():
        statements = sorted(
            path for path in source.iterdir()
            if path.is_file() and path.suffix.lower() == ".pdf"
        )
        if not statements:
            raise ValueError(f"{source}: у папці немає PDF.")
    else:
        statements = [source]

    rows = []
    for statement in statements:
        try:
            entries = list(read_pdf(statement, include_counterparty=True))
        except (OSError, ValueError, CalledProcessError) as error:
            raise ValueError(f"{statement.name}: не вдалося прочитати PDF ({error}).") from error
        if not entries:
            raise ValueError(f"{statement.name}: у PDF не знайдено операцій.")
        rows.extend(entries)
    return rows


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("statement", type=Path, help="PDF СДО або папка з PDF")
    parser.add_argument("accounts", type=Path, help="Довідник рахунків XLSX")
    args = parser.parse_args()
    try:
        rows = read_preview_rows(args.statement)
        postings, issues, expenses = preview_receipts(
            load_accounts(args.accounts), rows, include_expenses=True
        )
    except (OSError, ValueError, KeyError, CalledProcessError) as error:
        parser.exit(1, f"Перегляд зупинено: {error}\n")

    table = csv.writer(sys.stdout, delimiter=";")
    table.writerow(["Дата за", "КПКВ", "Книга", "Колонка", "Сума", "Тип операції", "КЕКВ", "Форма операції"])
    for day, program, book, column, amount, operation in postings:
        table.writerow([day.strftime("%d.%m.%Y"), program, book, column,
                        f"{amount:.2f}".replace(".", ","), operation, "",
                        "Натуральна" if column == "D" else ""])
    for day, program, book, code, amount, operation in expenses:
        table.writerow([day.strftime("%d.%m.%Y"), program, book, "",
                        f"{amount:.2f}".replace(".", ","), operation, code, "Натуральна"])
    for day, account, operation, reason in issues:
        print(f"{day:%d.%m.%Y} | {account} | {operation} | {reason}", file=sys.stderr)


if __name__ == "__main__":
    main()
