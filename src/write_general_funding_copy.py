"""Запис погоджених операцій фінансування 2м у нову копію місячної книги."""

import argparse
import csv
import re
from datetime import datetime
from io import BytesIO
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.comments import Comment
from openpyxl.cell.cell import MergedCell

from sdo_mvp import ZERO, date, money


def read_preview(path):
    with path.open(encoding="utf-8-sig", newline="") as stream:
        rows = list(csv.DictReader(stream, delimiter=";"))
    if not rows:
        raise ValueError("Таблиця фінансування порожня.")

    postings = []
    for row in rows:
        day = date(row["Дата за"])
        program, kekv = row["КПКВ"], row["КЕКВ"]
        amount, operation = money(row["Сума"]), row["Тип операції"]
        book_name = f"Надходження ({day:%m}).xlsx"
        if day.year != 2027 or row["Книга"] != book_name:
            raise ValueError("Дата «За» та назва місячної книги мають відповідати 2027 року.")
        if (not re.fullmatch(r"[0-9]{7}", program)
                or not re.fullmatch(r"[0-9]{4}", kekv) or kekv == "0000"
                or amount <= ZERO or not re.fullmatch(r"\S+C", operation)):
            raise ValueError("Рядок має містити КПКВ, КЕКВ і додатне кредитове фінансування.")
        postings.append((day, program, kekv, amount, operation))
    return postings


def add_general_row(sheet, day, kekv, amount, description, *, total_label="Разом"):
    if (sheet["A1"].value != "Дата" or sheet["B1"].value != "Зміст"
            or sheet["A42"].value != total_label):
        raise ValueError("Структура аркуша відрізняється від шаблону 2м.")

    columns = [cell.column for cell in sheet[2][2:] if str(cell.value).strip() == kekv]
    if len(columns) != 1:
        raise ValueError("Немає однозначної колонки КЕКВ.")
    column = columns[0]

    for row_no in range(4, 42):
        cells = sheet[row_no]
        if any(cell.value is not None and cell.data_type != "f" for cell in cells):
            continue
        if any(isinstance(cells[index - 1], MergedCell)
               or cells[index - 1].value is not None for index in (1, 2, column)):
            continue
        sheet.cell(row_no, 1, day).number_format = "dd.mm.yyyy"
        sheet.cell(row_no, 2, description)
        sheet.cell(row_no, column, amount).number_format = "#,##0.00"
        return row_no

    raise ValueError("Немає вільного рядка з доступною клітинкою для цього КЕКВ.")


def write_copy(source, destination, postings, *, book_title="Надходження",
               description_prefix="Фінансування", reject_existing=False, descriptions=None):
    if destination.suffix.lower() != ".xlsx":
        raise ValueError("Нова копія має бути у форматі XLSX.")
    book = load_workbook(source)
    try:
        for day, program, kekv, amount, operation in postings:
            if day.year != 2027 or source.name != f"{book_title} ({day:%m}).xlsx":
                raise ValueError("Підсумки мають належати місяцю вибраної книги.")
            try:
                sheet = book[program]
                previous_description = f"{description_prefix} · {operation}"
                description = previous_description if descriptions is None else descriptions[day, program, operation]
                marker = f"{description_prefix} · {operation}"
                if reject_existing:
                    for row, (day_cell, description_cell) in enumerate(
                        sheet.iter_rows(min_row=4, max_row=41, max_col=2), 4
                    ):
                        comment = description_cell.comment
                        if (description_cell.value != previous_description
                                and (comment is None or comment.text != marker)):
                            continue
                        recorded_day = day_cell.value
                        if isinstance(recorded_day, datetime):
                            recorded_day = recorded_day.date()
                        if isinstance(recorded_day, str):
                            recorded_day = date(recorded_day.strip())
                        if recorded_day == day:
                            raise ValueError(f"Операцію вже знайдено в рядку {row}.")
                row = add_general_row(sheet, day, kekv, amount, description)
                if descriptions is not None:
                    cell = sheet.cell(row, 2)
                    cell.data_type = "s"
                    cell.comment = Comment(marker, "СДО")
            except (KeyError, ValueError) as error:
                raise ValueError(
                    f"{day:%d.%m.%Y} | КПКВ {program} | КЕКВ {kekv} | {operation} | {error}"
                ) from error

        with BytesIO() as content:
            book.save(content)
            with destination.open("xb") as stream:
                stream.write(content.getbuffer())
    finally:
        book.close()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("preview", type=Path, help="Погоджений CSV фінансування")
    parser.add_argument("source", type=Path, help="Копія місячної книги «Надходження»")
    parser.add_argument("destination", type=Path, help="Шлях до нової копії XLSX")
    args = parser.parse_args()
    try:
        postings = read_preview(args.preview)
        write_copy(args.source, args.destination, postings)
    except (OSError, ValueError, KeyError, csv.Error) as error:
        parser.exit(1, f"Запис зупинено: {error}\n")
    print(f"{args.destination} | Записано операцій: {len(postings)}")


if __name__ == "__main__":
    main()
