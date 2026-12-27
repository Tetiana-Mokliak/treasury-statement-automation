"""Запис позначених касових видатків 2м у нову копію місячної книги."""

import argparse
import csv
import re
from pathlib import Path

from cash_rules import cash_kekv, is_restoration
from sdo_mvp import ZERO, date, money
from write_general_funding_copy import write_copy


def read_expenses(path):
    postings, descriptions = [], {}
    with path.open(encoding="utf-8-sig", newline="") as stream:
        for row in csv.DictReader(stream, delimiter=";"):
            if row["Результат перевірки"] != "Касовий видаток":
                continue
            day = date(row["Дата за"])
            program, kekv = row["КПКВ"], row["КЕКВ"]
            amount, operation = money(row["Сума"]), row["Тип операції"]
            if day.year != 2027 or row["Можлива книга"] != f"Касові видатки ({day:%m}).xlsx":
                raise ValueError("Дата «За» і назва місячної книги мають відповідати 2027 року.")
            if (not re.fullmatch(r"[0-9]{7}", program) or is_restoration(row["Призначення"])
                    or kekv != cash_kekv(row["Призначення"], ())
                    or amount <= ZERO or not re.fullmatch(r"\S+D", operation)):
                raise ValueError(f"Некоректні дані касового видатку: {operation}")
            description = row["Зміст"].strip()
            if not description:
                raise ValueError(f"Потрібен погоджений зміст касового видатку: {operation}")
            descriptions[day, program, operation] = description
            postings.append((day, program, kekv, amount, operation))
    if not postings:
        raise ValueError("У таблиці немає рядків із позначкою «Касовий видаток».")
    return postings, descriptions


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("preview", type=Path, help="CSV попереднього перегляду")
    parser.add_argument("source", type=Path, help="Копія місячної книги «Касові видатки»")
    parser.add_argument("destination", type=Path, help="Шлях до нової копії XLSX")
    args = parser.parse_args()
    try:
        postings, descriptions = read_expenses(args.preview)
        write_copy(args.source, args.destination, postings,
                   book_title="Касові видатки", description_prefix="Касовий видаток", descriptions=descriptions,
                   reject_existing=True)
    except (OSError, ValueError, KeyError, csv.Error) as error:
        parser.exit(1, f"Запис зупинено: {error}\n")
    print(f"{args.destination} | Записано операцій: {len(postings)}")


if __name__ == "__main__":
    main()
