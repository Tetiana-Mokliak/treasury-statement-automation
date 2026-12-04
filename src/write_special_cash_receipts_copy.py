"""Запис погоджених грошових надходжень 4-2м у нову копію XLSX."""

import argparse
import csv
import re
from io import BytesIO
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.comments import Comment

from sdo_mvp import ZERO, date, money


def read_cash_receipts(path, book_name):
    postings = []
    with path.open(encoding="utf-8-sig", newline="") as stream:
        for row in csv.DictReader(stream, delimiter=";"):
            if row["Колонка"] != "C":
                continue
            day = date(row["Дата за"])
            program, operation = row["КПКВ"], row["Тип операції"]
            amount = money(row["Сума"])
            if day.year != 2027 or book_name != f"Надходження ІД ({day:%m}).xlsx" or row["Книга"] != book_name:
                raise ValueError("Дата «За» має відповідати місяцю книги «Надходження ІД» за 2027 рік.")
            if (not re.fullmatch(r"[0-9]{7}", program)
                    or not re.fullmatch(r"\S+C", operation) or amount <= ZERO):
                raise ValueError(f"Некоректні дані грошового надходження: {operation}")
            postings.append((day, program, amount, operation))
    if not postings:
        raise ValueError("У таблиці немає погоджених надходжень для колонки C.")
    return postings


def add_cash_receipt(sheet, day, amount, operation, *, description=None):
    if (sheet["A1"].value != "Дата"
            or sheet["C1"].value != "Благодійні внески, гранти та дарунки: гроші"
            or sheet["A44"].value != "Разом за місяць"):
        raise ValueError("Структура аркуша відрізняється від шаблону «Надходження ІД».")

    for row in range(3, 44):
        cells = sheet[row]
        if (not all(cell.value is None and not isinstance(cell, MergedCell) for cell in cells[:9])
                or cells[9].data_type != "f"
                or any(cell.value is not None for cell in cells[10:])):
            continue
        sheet.cell(row, 1, day).number_format = "dd.mm.yyyy"
        marker = f"Грошовий благодійний внесок · {operation}"
        cell = sheet.cell(row, 2, description or marker)
        cell.data_type = "s"
        if description:
            cell.comment = Comment(marker, "СДО")
        sheet.cell(row, 3, amount).number_format = "#,##0.00"
        return
    raise ValueError("Немає вільного рядка для запису.")


def write_copy(preview, source, destination):
    if destination.suffix.lower() != ".xlsx":
        raise ValueError("Нова копія має бути у форматі XLSX.")
    postings = read_cash_receipts(preview, source.name)
    book = load_workbook(source)
    try:
        for day, program, amount, operation in postings:
            try:
                add_cash_receipt(book[program], day, amount, operation)
            except (KeyError, ValueError) as error:
                raise ValueError(f"{day:%d.%m.%Y} | КПКВ {program} | {operation} | {error}") from error
        with BytesIO() as content:
            book.save(content)
            with destination.open("xb") as stream:
                stream.write(content.getbuffer())
    finally:
        book.close()
    return len(postings)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("preview", type=Path, help="Погоджений CSV попереднього перегляду")
    parser.add_argument("source", type=Path, help="Копія місячної книги «Надходження ІД»")
    parser.add_argument("destination", type=Path, help="Шлях до нової копії XLSX")
    args = parser.parse_args()
    try:
        count = write_copy(args.preview, args.source, args.destination)
    except (OSError, ValueError, KeyError, csv.Error) as error:
        parser.exit(1, f"Запис зупинено: {error}\n")
    print(f"{args.destination} | Записано операцій: {count}")


if __name__ == "__main__":
    main()
