"""Запис денних підсумків плати за навчання у нові копії книг 2027 року."""

import argparse
from contextlib import ExitStack
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import load_workbook

from preview_tuition_folder import preview_folder
from write_tuition_copy import add_tuition_row

BOOK_DIRECTORY = Path("Звіт 4-1") / "Надходження СФ"


def process_folder(pdf_directory, report_directory, accounts_file, destination):
    totals, issues = preview_folder(pdf_directory, accounts_file)
    if issues:
        details = "\n".join(f"{day:%d.%m.%Y} | {iban} | {operation} | {reason}"
                            for day, iban, operation, reason in issues)
        raise ValueError(f"Є операції для перевірки.\n{details}")
    if not totals:
        raise ValueError("Немає денних підсумків для запису.")
    if any(day.year != 2027 for day, _, _ in totals):
        raise ValueError("Для робочого запису потрібні підсумки за 2027 рік.")
    if destination.exists():
        raise FileExistsError(f"Папка результату вже існує: {destination}")

    with ExitStack() as stack:
        books = {}
        for day, program, amount in totals:
            relative = BOOK_DIRECTORY / f"Надходження СФ ({day:%m}).xlsx"
            if relative not in books:
                book = load_workbook(report_directory / relative)
                books[relative] = book
                stack.callback(book.close)
            try:
                add_tuition_row(books[relative], day, program, amount)
            except (KeyError, ValueError) as error:
                raise ValueError(
                    f"{relative.name} | КПКВ {program} | {day:%d.%m.%Y} | {error}"
                ) from error

        with TemporaryDirectory(dir=destination.parent) as temporary:
            staged = Path(temporary) / "result"
            for relative, book in books.items():
                path = staged / relative
                path.parent.mkdir(parents=True, exist_ok=True)
                book.save(path)
            if destination.exists():
                raise FileExistsError(f"Папка результату вже існує: {destination}")
            staged.rename(destination)

    return len(totals), list(books)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("pdf_directory", type=Path, help="Папка з виписками PDF")
    parser.add_argument("report_directory", type=Path, help="Коренева папка копії «Звіт 2027»")
    parser.add_argument("accounts", type=Path, help="Довідник рахунків XLSX")
    parser.add_argument("destination", type=Path, help="Шлях до нової папки результатів")
    args = parser.parse_args()
    try:
        count, books = process_folder(
            args.pdf_directory, args.report_directory, args.accounts, args.destination
        )
    except (OSError, ValueError, KeyError) as error:
        parser.exit(1, f"Запис зупинено: {error}\n")
    print(f"Підсумків записано: {count}")
    for path in books:
        print(args.destination / path)


if __name__ == "__main__":
    main()
