"""Переглянути виписки або записати погоджені операції в копії книг."""

import csv
import io
import os
import shutil
from pathlib import Path
from subprocess import CalledProcessError
from tempfile import TemporaryDirectory, mkdtemp
from zipfile import BadZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.utils.exceptions import InvalidFileException

from preview_all_funds import (
    preview_all, read_folder, read_refund_confirmations, write_preview,
)
from recalculate_general_copy import REPORTS, recalculate
from reconcile_general_balances import statement_records, write_reconciliation
from sdo_mvp import date, load_accounts
from write_all_funds_copy import read_approved, write_approved


def ask_path(prompt):
    return input(prompt).strip().strip('"')


def create_preview(folder, accounts, output, *, confirmations=None):
    rows = preview_all(load_accounts(accounts), read_folder(folder),
                       confirmed_refunds=confirmations)
    buffer = io.StringIO(newline="")
    write_preview(rows, buffer)
    buffer.seek(0)

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Перегляд"
    for values in csv.reader(buffer, delimiter=";"):
        sheet.append(["", *values])
        for cell in sheet[sheet.max_row]:
            cell.data_type = "s"
    sheet["A1"] = "Погоджено"
    sheet.freeze_panes = "B2"
    sheet.auto_filter.ref = sheet.dimensions
    sheet.column_dimensions["A"].width = 15
    book_path = output / "Перегляд виписок.xlsx"
    workbook.save(book_path)
    workbook.close()
    return book_path


def export_approved_table(workbook_path, csv_path):
    workbook = load_workbook(workbook_path, read_only=True)
    try:
        rows = iter(workbook["Перегляд"].iter_rows())
        header = [cell.value for cell in next(rows, ())]
        if header.count("Погоджено") != 1:
            raise ValueError("У таблиці потрібна одна колонка «Погоджено».")
        approval_column = header.index("Погоджено")
        with csv_path.open("x", encoding="utf-8-sig", newline="") as stream:
            writer = csv.writer(stream, delimiter=";")
            writer.writerow(header)
            for number, row in enumerate(rows, 2):
                approval = row[approval_column].value
                if str(approval or "").strip().casefold() == "так" and any(
                    cell.data_type == "f" for cell in row
                ):
                    raise ValueError(f"Рядок {number}: погоджений рядок містить формулу.")
                writer.writerow(cell.value for cell in row)
    finally:
        workbook.close()


def run_write():
    table = ask_path("Збережена таблиця «Перегляд виписок.xlsx»: ")
    if not table:
        raise ValueError("Вкажіть шлях до таблиці перегляду.")
    with TemporaryDirectory(prefix="sdo-approved-") as temporary:
        approved_csv = Path(temporary) / "approved.csv"
        export_approved_table(Path(table), approved_csv)
        approved = list(read_approved(approved_csv))
        count = len(approved)
        if not count:
            print("Немає рядків із позначкою «так».")
            return

        source = ask_path("Папка з вихідними книгами «Звіт 2027»: ")
        destination = ask_path("Шлях до нової папки для результатів: ")
        if not source or not destination:
            raise ValueError("Вкажіть обидва шляхи.")
        source, destination = Path(source).resolve(), Path(destination).resolve()
        if not source.is_dir() or not destination.parent.is_dir():
            raise ValueError("Папка джерела й батьківська папка результату мають існувати.")
        if destination.exists() or destination.is_relative_to(source):
            raise ValueError("Вкажіть нову папку результату поза вихідною папкою.")
        if input(f"Записати {count} погоджених рядків? Введіть «так»: ").strip().casefold() != "так":
            print("Запис скасовано.")
            return

        written = write_approved(approved_csv, source, destination)
        print(f"Записано рядків: {written}")
        print(f"Копії книг: {destination}")

    updated_folders = {row[2].parts[0] for row in approved}
    reports = [name for name, setup in REPORTS.items() if setup[0] in updated_folders]
    print(f"Форми з новими записами: {', '.join(reports)}")
    if input("Перерахувати ці форми в Excel? Введіть «так»: ").strip().casefold() != "так":
        return

    output = Path(mkdtemp(prefix="calc-", dir=destination.parent))
    print(f"Папка перерахунку: {output}")
    for report in reports:
        report_output = output / report
        try:
            recalculate(source, destination, report_output, report=report)
        except Exception as error:
            raise RuntimeError(
                f"Перерахунок форми {report} зупинено: {error}. Записані копії: {destination}"
            ) from error
        print(f"Залишки {report}: {report_output / f'Залишки {report}.csv'}")

    if input("Звірити залишки з виписками? Введіть «так»: ").strip().casefold() == "так":
        run_reconciliation(output, reports, max(row[0] for row in approved))


def run_reconciliation(output, reports, latest_approved_date):
    if shutil.which("pdftotext") is None:
        raise ValueError("Для звірки потрібен Poppler із командою pdftotext у PATH.")
    folder = ask_path("Папка з казначейськими виписками PDF: ")
    accounts_path = ask_path("Довідник рахунків XLSX: ")
    if not folder or not accounts_path:
        raise ValueError("Вкажіть папку з виписками й файл довідника.")
    cutoff = date(input("Дата, станом на яку підготовлено книги (ДД.ММ.РРРР): ").strip())
    if cutoff.year != latest_approved_date.year or cutoff < latest_approved_date:
        raise ValueError(f"Дата звірки має бути в тому самому році й не раніше {latest_approved_date:%d.%m.%Y}.")
    if input(
        "Книги містять усі операції до цієї дати включно й жодної пізнішої? Введіть «так»: "
    ).strip().casefold() != "так":
        print("Звірку скасовано.")
        return

    accounts = load_accounts(Path(accounts_path))
    balances, operations = statement_records(Path(folder), include_operations=("2м" in reports))
    for report in reports:
        report_output = output / report
        balances_csv = report_output / f"Залишки {report}.csv"
        result = report_output / f"Звірка {report}.csv"
        write_reconciliation(balances_csv, accounts, balances, operations, cutoff, result, report=report)
        print(f"Звірка {report}: {result}")


def run_preview():
    if shutil.which("pdftotext") is None:
        raise ValueError("Windows не знаходить pdftotext. Потрібен Poppler у PATH.")
    folder = ask_path("Папка з виписками PDF: ")
    accounts = ask_path("Довідник рахунків XLSX: ")
    if not folder or not accounts:
        raise ValueError("Вкажіть папку з виписками й файл довідника.")
    refunds = ask_path("CSV підтверджених повернень або Enter, щоб пропустити: ")
    confirmations = read_refund_confirmations(Path(refunds)) if refunds else None
    output = Path(mkdtemp(prefix="sdo-preview-"))
    path = create_preview(Path(folder), Path(accounts), output, confirmations=confirmations)
    print(f"Таблиця перегляду: {path}")
    try:
        os.startfile(path)
    except OSError as error:
        raise OSError(f"Відкрийте збережену таблицю вручну. {error}") from error


def main():
    try:
        print("1. Переглянути виписки")
        print("2. Записати погоджені")
        mode = input("Оберіть 1 або 2: ").strip()
        if mode == "1":
            run_preview()
        elif mode == "2":
            run_write()
            input("Натисніть Enter, щоб закрити вікно.")
        else:
            raise ValueError("Потрібно обрати 1 або 2.")
    except (OSError, ValueError, KeyError, csv.Error, EOFError,
            InvalidFileException, BadZipFile, RuntimeError, CalledProcessError) as error:
        print(f"Операцію зупинено: {error}")
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
