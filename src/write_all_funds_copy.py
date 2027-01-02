"""Спільний запис явно погоджених рядків у нову папку копій XLSX."""

import argparse
import csv
import re
import xml.etree.ElementTree as ET
from collections import defaultdict
from contextlib import ExitStack
from datetime import datetime
from pathlib import Path
from posixpath import join, normpath
from zipfile import BadZipFile, ZipFile

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.comments import Comment

from cash_rules import cash_kekv, is_restoration, normalized
from prior_year_returns import RETURN
from posting_matches import AUTO, MANUAL, READY, match_rows
from result_paths import staging_directory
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

    target = {"C": 3, "D": 4, "E": 5}[column]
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
        paper = (column == "D" and amount > 0 and operation.endswith("C")
                 and re.fullmatch(r"Макулатура \(\S(?:.*\S)?\)", description))
        if kekv or not (tuition or refund or paper or utility):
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
        elif title in {"Касові видатки", "Касові видатки СФ", "Касові видатки ІД"}:
            if is_restoration(description):
                raise ValueError("Відновлення не записуємо. Сформуйте новий перегляд.")
            if amount < ZERO and operation.endswith("C"):
                if not RETURN.search(normalized(description)) or cash_kekv(description, ()) != kekv:
                    raise ValueError("Зміст повернення має підтверджувати КЕКВ і повернення коштів.")
                prefix = "Повернення коштів"
            elif amount > ZERO and operation.endswith("D"):
                prefix = "Касовий видаток"
            else:
                raise ValueError("Напрям і знак операції не відповідають маршруту.")
        else:
            raise ValueError("Напрям і знак операції не відповідають маршруту.")
        marker = f"{prefix} · {operation}"
        reject_repeat(sheet, day, marker, marker, 4, 41)
        if title == "Касові видатки ІД" and sheet["C1"].value != "Форма операції":
            raise ValueError("Не знайдено колонку форми операції 4-2м.")
        total_label = "Разом за місяць" if title in {"Касові видатки СФ", "Касові видатки ІД"} else "Разом"
        row = add_general_row(sheet, day, kekv, amount, description, total_label=total_label)

    cell = sheet.cell(row, 2)
    cell.data_type = "s"
    cell.comment = Comment(marker, "СДО")


RID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"


def link_parts(archive):
    """Порядок externalReference визначає номери зовнішніх книг у формулах."""
    workbook = ET.fromstring(archive.read("xl/workbook.xml"))
    rels = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
    parts = []
    for ref in workbook.findall("{*}externalReferences/{*}externalReference"):
        rid = ref.get(RID)
        matches = [r for r in rels if r.get("Id") == rid]
        if not rid or len(matches) != 1 or not matches[0].get("Type", "").endswith("/externalLink"):
            raise ValueError(f"Неоднозначний зв’язок книги {rid}.")
        target = matches[0].get("Target", "")
        part = normpath(join("xl", target)).lstrip("/")
        if not re.fullmatch(r"xl/externalLinks/[^/]+\.xml", part) or part in parts:
            raise ValueError(f"Неочікувана частина зовнішнього зв’язку {part}.")
        parts.append(part)
    return parts


def link_pair(part):
    return part, part.replace("externalLinks/", "externalLinks/_rels/") + ".rels"


def preserve_external_links(source, target):
    """Переносити XML і кеш без повторної серіалізації лише в тимчасову копію."""
    staged = target.with_suffix(".tmp")
    try:
        with ZipFile(source) as original, ZipFile(target) as saved:
            parts = link_parts(original)
            if parts != link_parts(saved):
                raise ValueError("Змінився порядок або склад зовнішніх зв’язків.")
            if not parts:
                return
            names = {name for part in parts for name in link_pair(part)}
            for archive in (original, saved):
                members = [n for n in archive.namelist() if n.startswith("xl/externalLinks/")
                           and not n.endswith("/")]
                if len(members) != len(names) or set(members) != names:
                    raise ValueError("Неповний або неоднозначний набір зовнішніх зв’язків.")
            with ZipFile(staged, "w") as output:
                for entry in saved.infolist():
                    name = entry.filename
                    data = original.read(name) if name in names else saved.read(entry)
                    output.writestr(entry, data)

        with ZipFile(staged) as result:
            for part in link_parts(result):
                xml, relationships = link_pair(part)
                root = ET.fromstring(result.read(xml))
                book = root.find("{*}externalBook")
                if book is None:
                    continue
                records = ET.fromstring(result.read(relationships))
                ids = [book.get(RID)] + [node.get(RID) for node in book.iter()
                                         if node is not book and RID in node.attrib]
                for rid in ids:
                    matches = [r for r in records if r.get("Id") == rid]
                    if (not rid or len(matches) != 1 or not matches[0].get("Target")
                            or matches[0].get("TargetMode") != "External"
                            or not matches[0].get("Type", "").endswith("/externalLinkPath")):
                        raise ValueError(f"{part}: некоректний зовнішній зв’язок {rid}.")
        staged.replace(target)
    except (BadZipFile, ET.ParseError, KeyError, ValueError) as error:
        raise ValueError(f"{target.name}: {error}") from error


def verify_matches(preview, open_book):
    with preview.open(encoding="utf-8-sig", newline="") as stream:
        items = list(csv.DictReader(stream, delimiter=";"))

    def scope(item):
        return tuple(item[k] for k in ("Дата за", "Форма", "КПКВ", "Книга"))

    selected = {scope(item) for item in items if item["Погоджено"].strip().casefold() == "так"}
    # Зіставляємо повні групи, включно з уже знайденими ручними рядками.
    relevant = [item for item in items if scope(item) in selected or item["Статус"] in (AUTO, MANUAL)]
    matches = match_rows(relevant, BOOKS, open_book)
    for i, item in enumerate(relevant):
        previous = item["Статус"]
        current, reason = matches.get(i, (READY, ""))
        approved = item["Погоджено"].strip().casefold() == "так"
        if (approved and current != READY) or (previous in (AUTO, MANUAL) and previous != current):
            prefix = "Операцію вже знайдено. " if current in (MANUAL, AUTO) else ""
            raise ValueError(
                f"{item['Книга']} · КПКВ {item['КПКВ']} · {item['Дата за']} · "
                f"{prefix}{current}. {reason} Запис зупинено. Сформуйте новий перегляд."
            )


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

        # Не видавати копії книг, відкритих лише для звірки.
        verify_matches(preview, open_book)
        targets = {row[2] for row in rows}
        for day, program, path, column, kekv, amount, operation, description in rows:
            title = path.parent.name
            if (title == "Надходження ІД" and column == "D") or (
                title == "Касові видатки ІД" and operation.endswith("C") and amount > ZERO
            ):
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

        with staging_directory(destination.parent) as temporary:
            staged = Path(temporary) / "result"
            for path, book in books.items():
                if path not in targets:
                    continue
                target = staged / path
                target.parent.mkdir(parents=True, exist_ok=True)
                book.save(target)
                preserve_external_links(source / path, target)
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
