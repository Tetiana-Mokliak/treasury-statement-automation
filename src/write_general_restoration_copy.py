"""Запис погоджених повернень 2м мінусовими рядками у нову копію XLSX."""

import argparse
import csv
import re
from pathlib import Path

from cash_rules import cash_kekv, is_restoration, normalized
from prior_year_returns import RETURN
from sdo_mvp import ZERO, date, money
from write_general_funding_copy import write_copy


def read_restorations(path):
    postings, descriptions = [], {}
    with path.open(encoding="utf-8-sig", newline="") as stream:
        for row in csv.DictReader(stream, delimiter=";"):
            day = date(row["Дата за"])
            program, kekv = row["КПКВ"], row["КЕКВ"]
            amount, operation = money(row["Сума"]), row["Тип операції"]
            if day.year != 2027 or row["Книга"] != f"Касові видатки ({day:%m}).xlsx":
                raise ValueError("Дата «За» має відповідати місяцю книги касових видатків за 2027 рік.")
            if (not re.fullmatch(r"[0-9]{7}", program)
                    or not re.fullmatch(r"[0-9]{4}", kekv) or kekv == "0000"
                    or amount >= ZERO or not re.fullmatch(r"\S+C", operation)):
                raise ValueError(f"Некоректні дані повернення коштів: {operation}")
            description = row["Зміст"].strip()
            if (is_restoration(description) or not RETURN.search(normalized(description))
                    or cash_kekv(description, ()) != kekv):
                raise ValueError(f"Потрібен погоджений зміст операції: {operation}")
            descriptions[day, program, operation] = description
            postings.append((day, program, kekv, amount, operation))
    if not postings:
        raise ValueError("У таблиці немає погоджених повернень касових видатків.")
    return postings, descriptions


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("preview", type=Path, help="Погоджений CSV повернень")
    parser.add_argument("source", type=Path, help="Копія місячної книги «Касові видатки»")
    parser.add_argument("destination", type=Path, help="Шлях до нової копії XLSX")
    args = parser.parse_args()
    try:
        postings, descriptions = read_restorations(args.preview)
        write_copy(args.source, args.destination, postings,
                   book_title="Касові видатки", description_prefix="Повернення коштів",
                   reject_existing=True, descriptions=descriptions)
    except (OSError, ValueError, KeyError, csv.Error) as error:
        parser.exit(1, f"Запис зупинено: {error}\n")
    print(f"{args.destination} | Записано повернень: {len(postings)}")


if __name__ == "__main__":
    main()
