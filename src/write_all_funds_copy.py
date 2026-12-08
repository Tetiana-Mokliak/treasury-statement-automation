"""Спільний запис явно погоджених рядків у нову папку копій XLSX."""

import argparse
import csv
import re
from collections import defaultdict
from contextlib import ExitStack
from datetime import datetime
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.comments import Comment

from sdo_mvp import ZERO, date, money
from write_general_funding_copy import add_general_row
from write_special_cash_receipts_copy import add_cash_receipt
from write_special_natural_copy import add_certificate

BOOKS = {
    "2м": ("Звіт 2м", {"Надходження", "Касові видатки"}),
    "4-1м": ("Звіт 4-1", {"Надходження СФ", "Касові видатки СФ"}),
    "4-2м": ("Звіт 4-2", {"Надходження ІД", "Касові видатки ІД"}),
}


def read_approved(path):
    with path.open(encoding="utf-8-sig", newline="") as stream:
        reader = csv.DictReader(stream, delimiter=";")
        required = {"Погоджено", "Статус", "Дата за", "Форма", "КПКВ", "Книга",
                    "Колонка", "КЕКВ", "Сума", "Тип операції", "Зміст"}
        if not required.issubset(reader.fieldnames or ()):
            raise ValueError("Таблиця має містити поля спільного перегляду й колонку «Погоджено».")
        for number, row in enumerate(reader, 2):
            approval = (row["Погоджено"] or "").strip().casefold()
            if approval != "так":
                continue
            if row["Статус"] != "До рознесення":
                raise ValueError(f"Рядок {number}: погоджувати можна лише рядки «До рознесення».")
            day = date(row["Дата за"])
            form, program, book = row["Форма"], row["КПКВ"], row["Книга"]
            column, kekv, operation = row["Колонка"], row["КЕКВ"], row["Тип операції"]
            amount, description = money(row["Сума"]), row["Зміст"].strip()
            if day.year != 2027 or not re.fullmatch(r"[0-9]{7}", program) or not amount or not description:
                raise ValueError(f"Рядок {number}: потрібні дата 2027 року, КПКВ, сума та зміст.")
            if form not in BOOKS:
                raise ValueError(f"Рядок {number}: невідома форма.")
            directory, titles = BOOKS[form]
            title = next((name for name in titles if book == f"{name} ({day:%m}).xlsx"), None)
            if title is None:
                raise ValueError(f"Рядок {number}: книга має відповідати формі та місяцю.")
            relative = Path(directory) / title / book
            yield day, program, relative, column, kekv, amount, operation, description


def add_income_sf(sheet, day, column, amount, description):
    if (sheet["A1"].value != "Дата"
            or sheet["C1"].value != "Послуги за основною діяльністю"
            or sheet["E1"].value != "Оренда майна"
            or sheet["A44"].value != "Разом за місяць"):
        raise ValueError("Структура аркуша відрізняється від шаблону «Надходження СФ».")

    target = 3 if column == "C" else 5
    for row in range(3, 44):
        cells = sheet[row]
        if (all(cell.value is None and not isinstance(cell, MergedCell) for cell in cells[:7])
                and cells[7].data_type == "f"
                and all(cell.value is None for cell in cells[8:])):
            sheet.cell(row, 1, day).number_format = "dd.mm.yyyy"
            sheet.cell(row, 2, description)
            sheet.cell(row, target, amount).number_format = "#,##0.00"
            return row
    raise ValueError("На аркуші немає вільного рядка для запису.")


def reject_repeat(sheet, day, marker, legacy, first, last, *, daily_tuition=False):
    for row in range(first, last + 1):
        previous = sheet.cell(row, 1).value
        if isinstance(previous, datetime):
            previous = previous.date()
        if isinstance(previous, str):
            try:
                previous = date(previous.strip())
            except ValueError:
                continue
        if previous != day:
            continue
        cell = sheet.cell(row, 2)
        tuition_sum = sheet.cell(row, 3).value
        if (cell.value == legacy or (cell.comment and cell.comment.text == marker)
                or (daily_tuition and isinstance(tuition_sum, (int, float)) and tuition_sum > 0)):
            raise ValueError(f"Операцію вже знайдено в рядку {row}.")


def write_single(sheet, day, title, column, kekv, amount, operation, description):
    if title == "Надходження СФ":
        tuition = column == "C" and amount > 0 and not operation
        refund = column == "C" and amount < 0 and operation.endswith("D")
        utility = column == "E" and amount > 0 and operation.endswith("C")
        if kekv or not (tuition or refund or utility):
            raise ValueError("Рядок не відповідає маршруту «Надходження СФ».")
        marker = f"СДО · {operation or 'Денний підсумок навчання'}"
        reject_repeat(sheet, day, marker, marker, 3, 43, daily_tuition=tuition)
        row = add_income_sf(sheet, day, column, amount, description)
    elif title == "Надходження ІД":
        if column != "C" or kekv or amount <= ZERO or not operation.endswith("C"):
            raise ValueError("Рядок не відповідає маршруту грошового надходження 4-2м.")
        legacy = f"Грошовий благодійний внесок · {operation}"
        reject_repeat(sheet, day, legacy, legacy, 3, 43)
        named_receipt = description.startswith(("Винагорода за зарплатним проєктом за період ",
                                                "Грошове надходження ("))
        add_cash_receipt(sheet, day, amount, operation, description=description if named_receipt else None)
        return
    else:
        if column or not re.fullmatch(r"[0-9]{4}", kekv) or kekv == "0000":
            raise ValueError("Потрібен ненульовий КЕКВ.")
        if title == "Надходження" and amount > ZERO and operation.endswith("C"):
            prefix = "Фінансування"
        elif title == "Касові видатки" and amount < ZERO and operation.endswith("C"):
            prefix = "Відновлення касових видатків"
        elif title in {"Касові видатки", "Касові видатки СФ"} and amount > ZERO and operation.endswith("D"):
            prefix = "Касовий видаток"
        else:
            raise ValueError("Напрям і знак операції не відповідають маршруту.")
        marker = f"{prefix} · {operation}"
        reject_repeat(sheet, day, marker, marker, 4, 41)
        total_label = "Разом за місяць" if title == "Касові видатки СФ" else "Разом"
        row = add_general_row(sheet, day, kekv, amount, description, total_label=total_label)

    cell = sheet.cell(row, 2)
    cell.data_type = "s"
    cell.comment = Comment(marker, "СДО")


def write_approved(preview, source, destination):
    rows = list(read_approved(preview))
    if not rows:
        raise ValueError("Немає явно погоджених рядків для запису.")
    if destination.exists():
        raise FileExistsError(f"Папка результату вже існує: {destination}")

    natural = defaultdict(list)
    with ExitStack() as stack:
        books = {}

        def open_book(relative):
            if relative not in books:
                book = load_workbook(source / relative)
                stack.callback(book.close)
                books[relative] = book
            return books[relative]

        for day, program, path, column, kekv, amount, operation, description in rows:
            title = path.parent.name
            if (title == "Надходження ІД" and column == "D") or title == "Касові видатки ІД":
                natural[day, program, operation].append((path, column, kekv, amount, description))
                continue
            try:
                write_single(open_book(path)[program], day, title, column, kekv,
                             amount, operation, description)
            except (KeyError, ValueError) as error:
                raise ValueError(f"{path.name} | КПКВ {program} | {day:%d.%m.%Y} | {error}") from error

        for (day, program, operation), group in natural.items():
            income = [(path, amount, description) for path, col, code, amount, description in group
                      if path.parent.name == "Надходження ІД" and col == "D" and not code]
            expense = [(path, code, amount) for path, col, code, amount, _ in group
                       if path.parent.name == "Касові видатки ІД" and not col
                       and re.fullmatch(r"[0-9]{4}", code) and code != "0000"]
            allocations = {code: amount for _, code, amount in expense}
            if (not operation.endswith("C") or len(income) != 1 or not expense
                    or len(income) + len(expense) != len(group) or len(allocations) != len(expense)
                    or any(amount <= ZERO for amount in allocations.values())
                    or sum(allocations.values(), ZERO) != income[0][1]):
                raise ValueError(f"{day:%d.%m.%Y} | КПКВ {program} | {operation}: погодьте всю натуральну довідку.")
            income_path, total, description = income[0]
            named_receipt = description.startswith("Натуральне надходження (")
            expense_path = expense[0][0]
            add_certificate(open_book(income_path), open_book(expense_path), day, program,
                            operation, total, allocations, income_path.name, expense_path.name,
                            income_description=description if named_receipt else None)

        with TemporaryDirectory(dir=destination.parent) as temporary:
            staged = Path(temporary) / "result"
            for path, book in books.items():
                target = staged / path
                target.parent.mkdir(parents=True, exist_ok=True)
                book.save(target)
            if destination.exists():
                raise FileExistsError(f"Папка результату вже існує: {destination}")
            staged.rename(destination)
    return len(rows)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("preview", type=Path, help="CSV зі спільного перегляду з колонкою «Погоджено»")
    parser.add_argument("source", type=Path, help="Корінь копії «Звіт 2027»")
    parser.add_argument("destination", type=Path, help="Шлях до нової папки результатів")
    args = parser.parse_args()
    try:
        count = write_approved(args.preview, args.source, args.destination)
    except (OSError, ValueError, KeyError, csv.Error) as error:
        parser.exit(1, f"Запис зупинено: {error}\n")
    print(f"{args.destination} | Записано рядків: {count}")


if __name__ == "__main__":
    main()
