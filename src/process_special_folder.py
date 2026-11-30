"""Пакетний запис благодійних надходжень 4-2м у нові місячні копії."""

import argparse
from collections import defaultdict
from contextlib import ExitStack
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import load_workbook

from preview_special_receipts import preview_receipts, read_preview_rows
from sdo_mvp import ZERO, date, load_accounts
from write_special_cash_receipts_copy import add_cash_receipt
from write_special_natural_copy import add_certificate, find_existing_rows

FUND_DIRECTORY = Path("Звіт 4-2")
INCOME = "Надходження ІД"
EXPENSE = "Касові видатки ІД"


def process_folder(pdf_directory, report_directory, accounts_file, destination):
    if not pdf_directory.is_dir():
        raise ValueError("Вкажіть папку з PDF.")
    rows = read_preview_rows(pdf_directory)
    if any(date(row[0]).year != 2027 for row in rows):
        raise ValueError("Для робочого запису всі дати «За» мають належати 2027 року.")
    receipts, issues, expenses = preview_receipts(
        load_accounts(accounts_file), rows, include_expenses=True
    )
    if issues:
        details = "\n".join(f"{day:%d.%m.%Y} | {account} | {operation} | {reason}"
                            for day, account, operation, reason in issues)
        raise ValueError(f"Є операції для перевірки.\n{details}")
    if not receipts:
        raise ValueError("Немає благодійних надходжень для запису.")
    if destination.exists():
        raise FileExistsError(f"Папка результату вже існує: {destination}")

    allocations = defaultdict(dict)
    for day, program, _, code, amount, operation in expenses:
        allocation = allocations[day, program, operation]
        if code in allocation:
            raise ValueError(f"{day:%d.%m.%Y} | КПКВ {program} | {operation}: повтор КЕКВ {code}.")
        allocation[code] = amount

    seen = set()
    with ExitStack() as stack:
        books = {}

        def open_month(folder, filename):
            relative = FUND_DIRECTORY / folder / filename
            if relative not in books:
                book = load_workbook(report_directory / relative)
                stack.callback(book.close)
                books[relative] = book
            return books[relative]

        for day, program, income_name, column, total, operation in receipts:
            key = (day, program, operation)
            if key in seen:
                raise ValueError(f"{day:%d.%m.%Y} | КПКВ {program} | {operation}: неоднозначний повтор.")
            seen.add(key)
            income = open_month(INCOME, income_name)
            try:
                if column == "C":
                    sheet = income[program]
                    description = f"Грошовий благодійний внесок · {operation}"
                    existing = list(find_existing_rows(sheet, day, description, 3, 43))
                    if existing:
                        raise ValueError(f"{income_name}: операцію вже знайдено в рядку {existing[0]}.")
                    add_cash_receipt(sheet, day, total, operation)
                else:
                    expense_name = f"{EXPENSE} ({day:%m}).xlsx"
                    allocation = allocations.pop(key, {})
                    if not allocation or sum(allocation.values(), ZERO) != total:
                        raise ValueError("Підсумок видатків за КЕКВ має збігатися з надходженням.")
                    expense = open_month(EXPENSE, expense_name)
                    add_certificate(income, expense, day, program, operation, total,
                                    allocation, income_name, expense_name)
            except (KeyError, ValueError) as error:
                raise ValueError(f"{day:%d.%m.%Y} | КПКВ {program} | {operation} | {error}") from error

        if allocations:
            raise ValueError("Є натуральні видатки без відповідного надходження.")
        with TemporaryDirectory(dir=destination.parent) as temporary:
            staged = Path(temporary) / "result"
            for relative, book in books.items():
                target = staged / relative
                target.parent.mkdir(parents=True, exist_ok=True)
                book.save(target)
            if destination.exists():
                raise FileExistsError(f"Папка результату вже існує: {destination}")
            staged.rename(destination)

    return list(books)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("pdf_directory", type=Path, help="Папка з виписками PDF")
    parser.add_argument("report_directory", type=Path, help="Корінь копії «Звіт 2027»")
    parser.add_argument("accounts", type=Path, help="Довідник рахунків XLSX")
    parser.add_argument("destination", type=Path, help="Шлях до нової папки результатів")
    args = parser.parse_args()
    try:
        books = process_folder(args.pdf_directory, args.report_directory,
                               args.accounts, args.destination)
    except (OSError, ValueError, KeyError) as error:
        parser.exit(1, f"Запис зупинено: {error}\n")
    for path in books:
        print(args.destination / path)


if __name__ == "__main__":
    main()
