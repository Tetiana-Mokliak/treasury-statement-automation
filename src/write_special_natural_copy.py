"""Парний запис однієї натуральної довідки 4-2м у нові копії XLSX."""

import argparse
import csv
import re
from contextlib import ExitStack
from datetime import datetime
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.comments import Comment

from sdo_mvp import ZERO, date, money


def read_certificate(path):
    with path.open(encoding="utf-8-sig", newline="") as stream:
        rows = [row for row in csv.DictReader(stream, delimiter=";")
                if row["Форма операції"] == "Натуральна"]
    receipts = [row for row in rows if row["Колонка"] == "D"]
    if len(receipts) != 1:
        raise ValueError("Потрібна рівно одна натуральна довідка з надходженням у D.")

    receipt = receipts[0]
    day = date(receipt["Дата за"])
    program, operation = receipt["КПКВ"], receipt["Тип операції"]
    total = money(receipt["Сума"])
    income_book = f"Надходження ІД ({day:%m}).xlsx"
    expense_book = f"Касові видатки ІД ({day:%m}).xlsx"
    if (day.year != 2027 or not re.fullmatch(r"[0-9]{7}", program)
            or not re.fullmatch(r"\S+C", operation) or total <= ZERO
            or receipt["Книга"] != income_book or receipt["КЕКВ"]):
        raise ValueError("Неправильні реквізити натурального надходження.")

    expenses = {}
    for row in rows:
        if row is receipt:
            continue
        code, amount = row["КЕКВ"], money(row["Сума"])
        if (date(row["Дата за"]) != day or row["КПКВ"] != program
                or row["Тип операції"] != operation or row["Книга"] != expense_book
                or row["Колонка"] or not re.fullmatch(r"[0-9]{4}", code)
                or code == "0000" or code in expenses or amount <= ZERO):
            raise ValueError("Неправильні або повторені реквізити натурального видатку.")
        expenses[code] = amount

    if not expenses or sum(expenses.values(), ZERO) != total:
        raise ValueError("Підсумок видатків за КЕКВ має збігатися з надходженням.")
    return day, program, operation, total, expenses, income_book, expense_book


def find_existing_rows(sheet, day, description, first, last):
    for row, (recorded_date, recorded_description) in enumerate(
        sheet.iter_rows(min_row=first, max_row=last, max_col=2), first
    ):
        if (recorded_description.value != description
                and (not recorded_description.comment or recorded_description.comment.text != description)):
            continue
        recorded_date = recorded_date.value
        if isinstance(recorded_date, datetime):
            recorded_date = recorded_date.date()
        elif isinstance(recorded_date, str):
            try:
                recorded_date = date(recorded_date.strip())
            except ValueError:
                pass
        if recorded_date == day:
            yield row


def add_row(sheet, day, description, amount, column, *, expense):
    first, last, formula_column = (4, 41, 4) if expense else (3, 43, 10)
    for row in range(first, last + 1):
        cells = sheet[row]
        if (cells[formula_column - 1].data_type != "f"
                or any(cell.value is not None and cell.data_type != "f" for cell in cells)):
            continue
        inputs = (1, 2, 3, column) if expense else (1, 2, column)
        if any(isinstance(cells[index - 1], MergedCell)
               or cells[index - 1].value is not None for index in inputs):
            continue
        sheet.cell(row, 1, day).number_format = "dd.mm.yyyy"
        sheet.cell(row, 2, description).data_type = "s"
        if expense:
            sheet.cell(row, 3, "Натуральна")
        sheet.cell(row, column, amount).number_format = "#,##0.00"
        return row
    raise ValueError(f"{sheet.title}: немає вільного рядка для колонки {column}.")


def add_certificate(income, expense, day, program, operation, total, expenses,
                    income_book, expense_book, *, income_description=None):
    income_sheet, expense_sheet = income[program], expense[program]
    if (income_sheet["A1"].value != "Дата"
            or income_sheet["D1"].value != "Благодійні внески, гранти та дарунки: натуральна форма"
            or income_sheet["A44"].value != "Разом за місяць"
            or expense_sheet["A1"].value != "Дата"
            or expense_sheet["C1"].value != "Форма операції"
            or expense_sheet["A42"].value != "Разом за місяць"):
        raise ValueError(f"{program}: структура книг відрізняється від шаблонів 4-2м.")

    description = f"Натуральна довідка · {operation}"
    existing = [
        f"{name} | КПКВ {program} | рядок {row}"
        for name, sheet, first, last in (
            (income_book, income_sheet, 3, 43),
            (expense_book, expense_sheet, 4, 41),
        )
        for row in find_existing_rows(sheet, day, description, first, last)
    ]
    if existing:
        locations = "\n".join(existing)
        raise ValueError(f"Натуральну довідку вже знайдено:\n{locations}")

    income_row = add_row(income_sheet, day, income_description or description, total, 4, expense=False)
    if income_description:
        income_sheet.cell(income_row, 2).comment = Comment(description, "СДО")
    for code, amount in expenses.items():
        columns = [cell.column for cell in expense_sheet[2][3:] if str(cell.value).strip() == code]
        if len(columns) != 1:
            raise ValueError(f"{expense_book} | КПКВ {program} | КЕКВ {code}: немає однозначної колонки.")
        add_row(expense_sheet, day, description, amount, columns[0], expense=True)


def write_copies(preview, income_source, expense_source, destination):
    day, program, operation, total, expenses, income_book, expense_book = read_certificate(preview)
    if income_source.name != income_book or expense_source.name != expense_book:
        raise ValueError("Назви вхідних книг мають відповідати місяцю довідки.")
    if destination.exists():
        raise FileExistsError(f"Папка результату вже існує: {destination}")

    with ExitStack() as stack:
        income = load_workbook(income_source)
        stack.callback(income.close)
        expense = load_workbook(expense_source)
        stack.callback(expense.close)
        add_certificate(income, expense, day, program, operation, total, expenses,
                        income_book, expense_book)

        with TemporaryDirectory(dir=destination.parent) as temporary:
            staged = Path(temporary) / "result"
            staged.mkdir()
            income.save(staged / income_book)
            expense.save(staged / expense_book)
            if destination.exists():
                raise FileExistsError(f"Папка результату вже існує: {destination}")
            staged.rename(destination)
    return len(expenses)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("preview", type=Path, help="Погоджений CSV з однією натуральною довідкою")
    parser.add_argument("income_source", type=Path, help="Копія книги «Надходження ІД»")
    parser.add_argument("expense_source", type=Path, help="Копія книги «Касові видатки ІД»")
    parser.add_argument("destination", type=Path, help="Шлях до нової папки результатів")
    args = parser.parse_args()
    try:
        count = write_copies(args.preview, args.income_source, args.expense_source, args.destination)
    except (OSError, ValueError, KeyError, csv.Error) as error:
        parser.exit(1, f"Запис зупинено: {error}\n")
    print(f"{args.destination} | Надходжень: 1 | Видатків за КЕКВ: {count}")


if __name__ == "__main__":
    main()
