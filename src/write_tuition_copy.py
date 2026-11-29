"""Запис одного погодженого денного підсумку 4-1м у нову копію XLSX."""

import argparse
import csv
import re
from datetime import date as Date, datetime
from io import BytesIO
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell

from sdo_mvp import ZERO, date, money


def read_preview(path):
    with path.open(encoding="utf-8-sig", newline="") as stream:
        rows = list(csv.DictReader(stream, delimiter=";"))
    if len(rows) != 1:
        raise ValueError("Таблиця для запису має містити рівно один підсумок.")
    row = rows[0]
    if row["Книга"] != "Надходження СФ" or row["Колонка"] != "C":
        raise ValueError("Очікується підсумок для колонки C книги «Надходження СФ».")
    day, program, amount = date(row["Дата за"]), row["КПКВ"], money(row["Сума"])
    if not re.fullmatch(r"[0-9]{7}", program) or amount <= ZERO:
        raise ValueError("Потрібні семизначний КПКВ і додатна сума.")
    return day, program, amount


def select_row(sheet, day):
    if (sheet["A1"].value != "Дата"
            or sheet["C1"].value != "Послуги за основною діяльністю"
            or sheet["A44"].value != "Разом за місяць"):
        raise ValueError("Структура аркуша відрізняється від шаблону 2027 року.")

    free_rows = []
    for row in range(3, 44):
        cells = sheet[row]
        recorded_date = cells[0].value
        if cells[2].value is not None:
            if isinstance(recorded_date, datetime):
                recorded_date = recorded_date.date()
            elif isinstance(recorded_date, str):
                try:
                    recorded_date = date(recorded_date.strip())
                except ValueError as error:
                    raise ValueError(f"Рядок {row}: дата наявної суми в C потребує перевірки.") from error
            if not isinstance(recorded_date, Date):
                raise ValueError(f"Рядок {row}: дата наявної суми в C потребує перевірки.")
            if recorded_date == day:
                raise ValueError(f"Рядок {row}: за цю дату вже є запис у колонці C.")

        if (all(cell.value is None and not isinstance(cell, MergedCell) for cell in cells[:7])
                and cells[7].data_type == "f"
                and all(cell.value is None for cell in cells[8:])):
            free_rows.append(row)
    if not free_rows:
        raise ValueError("На аркуші немає вільного рядка для запису.")
    return free_rows[0]


def add_tuition_row(book, day, program, amount):
    sheet = book[program]
    row = select_row(sheet, day)
    sheet.cell(row, 1, day).number_format = "dd.mm.yyyy"
    sheet.cell(row, 2, "Плата за навчання за день")
    sheet.cell(row, 3, amount).number_format = "#,##0.00"
    return row


def write_copy(source, destination, day, program, amount):
    if day.year != 2027 or source.name != f"Надходження СФ ({day:%m}).xlsx":
        raise ValueError("Дата має відповідати місяцю книги «Надходження СФ» за 2027 рік.")
    if destination.suffix.lower() != ".xlsx":
        raise ValueError("Назва нової копії має закінчуватися на .xlsx.")
    book = load_workbook(source)
    try:
        row = add_tuition_row(book, day, program, amount)
        with BytesIO() as content:
            book.save(content)
            with destination.open("xb") as stream:
                stream.write(content.getbuffer())
    finally:
        book.close()
    return row


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("preview", type=Path, help="Погоджений CSV з одним підсумком")
    parser.add_argument("source", type=Path, help="Копія місячної книги «Надходження СФ» за 2027")
    parser.add_argument("destination", type=Path, help="Шлях до нової копії XLSX")
    args = parser.parse_args()
    try:
        day, program, amount = read_preview(args.preview)
        row = write_copy(args.source, args.destination, day, program, amount)
    except (OSError, ValueError, KeyError, csv.Error) as error:
        parser.exit(1, f"Запис зупинено: {error}\n")
    print(f"{args.destination} | КПКВ {program} | рядок {row}")


if __name__ == "__main__":
    main()
