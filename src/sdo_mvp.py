"""Попереднє рознесення виписок СДО. Python 3.10+, openpyxl.

Запуск: python sdo_mvp.py довідник.xlsx виписка.csv -o реєстр.xlsx
Можна передати кілька CSV за один запуск. Формат: UTF-8, роздільник «;».
Обов'язкові колонки: iban;date;operation;debit;credit
IBAN і дата «За» мають бути в кожному рядку, зокрема зі сторінок продовження.
Дата: ДД.ММ.РРРР або РРРР-ММ-ДД. Порожній дебет або кредит означає нуль.
Необов'язкові колонки:
document;document_date;print_date;purpose;kekv;counterparty_kkd;kind
kind — підтверджена ознака для неоднозначних операцій:
financing (фінансування міськради), expense (звичайний видаток),
tuition (навчання), rent (оренда), utility (відшкодування комунальних),
charity (грошова благодійність). Інші ознаки відправляються на перевірку.
Для звірки додайте opening;total_debit;total_credit;closing хоча б до одного
рядка кожного рахунку й дати. Це підсумки повної виписки, а не сторінки.
Рядки залишків і оборотів окремими операціями до CSV не додавайте.
"""

import argparse
import csv
import hashlib
import re
from collections import defaultdict
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

from cash_rules import SKIPPED, cash_kekv, is_restoration
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter

ZERO = Decimal("0.00")
FORMS = {"0": ("2м", ""), "2": ("4-1", " СФ"), "3": ("4-2", " ІД")}
REQUIRED = {"iban", "date", "operation", "debit", "credit"}
TOTALS = ("opening", "total_debit", "total_credit", "closing")
FIELDS = ("document", "document_date", "purpose", "kekv", "counterparty_kkd", "kind")
REVIEW = "На перевірку"
PREVIEW = "Попередньо рознесено"


def iban(value):
    return re.sub(r"\s+", "", str(value or "")).upper()


def date(value):
    for pattern in ("%d.%m.%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(value, pattern).date()
        except ValueError:
            continue
    raise ValueError("Некоректна дата «За»")


def money(value, optional=False):
    cleaned = re.sub(r"\s+", "", value).replace(",", ".")
    if not cleaned:
        return None if optional else ZERO
    if not re.fullmatch(r"[+-]?[0-9]+(?:\.[0-9]{1,2})?", cleaned):
        raise ValueError(f"Некоректна сума: {value}")
    return Decimal(cleaned)


def load_accounts(path):
    result = defaultdict(list)
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        rows = book["Рахунки"].values
        header = next(rows, ())
        columns = [header.index(label) for label in
                   ("Рахунок (IBAN)", "КПКВ", "Фонд (Ф.)", "ККД")]
        for row in rows:
            account, program, fund, kkd = (row[i] for i in columns)
            if iban(account):
                result[iban(account)].append(tuple(
                    "" if value is None else str(value).strip()
                    for value in (program, fund, kkd)
                ))
    finally:
        book.close()
    return result


def load_rows(paths):
    groups = defaultdict(list)
    reported = defaultdict(lambda: defaultdict(set))
    invalid = []
    incomplete = set()
    originals = {}
    for path in dict.fromkeys(path.resolve() for path in paths):
        with path.open(encoding="utf-8-sig", newline="") as stream:
            reader = csv.DictReader(stream, delimiter=";", strict=True)
            header = reader.fieldnames or []
            if not REQUIRED.issubset(header) or len(header) != len(set(header)):
                raise ValueError(f"{path}: перевірте заголовки CSV: {', '.join(sorted(REQUIRED))}")
            for raw in reader:
                source = f"{path}:{reader.line_num}"
                row = {field: (raw.get(field) or "").strip() for field in header}
                originals[source] = row
                day = None
                account = iban(row["iban"])
                operation = row["operation"].upper()
                try:
                    day = date(row["date"])
                    if not account or None in raw or any(raw[field] is None for field in REQUIRED):
                        raise ValueError("Немає IBAN або порушено структуру рядка CSV")
                    for field in TOTALS:
                        value = money(row.get(field, ""), optional=True)
                        if value is not None:
                            reported[account, day][field].add(value)
                    debit, credit = (money(row[field]) for field in ("debit", "credit"))
                    if debit == credit == ZERO:
                        continue
                    if debit < ZERO or credit < ZERO or (debit and credit):
                        raise ValueError("Потрібна додатна сума в одному з полів: дебет або кредит")
                    if len(operation) < 2 or not operation.endswith("D" if debit else "C"):
                        raise ValueError("Тип операції має містити відповідний суфікс D/C")
                except (ValueError, InvalidOperation) as error:
                    incomplete.add((account, day) if account and day else None)
                    invalid.append((account, day, operation, REVIEW, str(error), source))
                    continue
                groups[account, day, operation].append((debit, credit, row, source))
    return groups, reported, invalid, incomplete, originals


def resolve_kekv(row):
    purpose = row.get("purpose", "")
    codes = set(re.findall(r"\bКЕКВ\s*[:№=-]?\s*([0-9]{4})\b", purpose, re.I))
    structured = re.match(r"^\s*(?:[0-9]{3}\s+)?([0-9]{7})\s*[;,]\s*([0-9]{4})(?=\s*[;,]|\s*$)", purpose)
    if structured:
        codes.add(structured[2])
    explicit = row.get("kekv", "")
    if explicit:
        codes.add(explicit)
    codes.discard("0000")
    if len(codes) != 1 or not re.fullmatch(r"[0-9]{4}", next(iter(codes), "")):
        raise ValueError("КЕКВ відсутній, некоректний або джерела суперечать одне одному")
    return next(iter(codes))


def classify(fund, debit, credit, row):
    kind = row.get("kind", "").casefold()
    purpose = row.get("purpose", "").casefold()
    kkd = row.get("counterparty_kkd", "")
    if kind == "financing" and fund == "0":
        return "Надходження", resolve_kekv(row), "", credit - debit
    if kind == "expense" and debit:
        return "Касові видатки", cash_kekv(purpose, (row.get("kekv", ""),)), "", debit
    if credit and fund == "2":
        if kkd == "25010100" and (kind == "tuition" or not kind and "навчан" in purpose):
            return "Надходження", "", "C · Послуги за основною діяльністю", credit
        if kkd == "25010300" and (kind in {"rent", "utility"} or not kind and
                                  re.search(r"оренд|відшкодуван.*(?:вод|електроенерг)", purpose)):
            return "Надходження", "", "E · Оренда майна", credit
    if credit and fund == "3" and kkd == "25020100" and kind == "charity":
        return "Надходження", "", "C · Благодійні надходження (грошові)", credit
    raise ValueError("Тип операції потребує підтвердження або виходить за межі MVP")


def prepare(accounts, groups, incomplete):
    register, postings = [], []
    tuition = defaultdict(list)
    movements = defaultdict(lambda: [ZERO, ZERO])
    for (account, day, operation), entries in sorted(groups.items()):
        signatures = {(debit, credit, *(row.get(field, "") for field in FIELDS))
                      for debit, credit, row, _ in entries}
        if len(signatures) > 1:
            incomplete.add((account, day))
            for debit, credit, row, source in entries:
                register.append((account, day, operation, REVIEW, "Конфлікт ключа повтору", source))
            continue
        debit, credit, row, source = entries[0]
        for _, _, _, duplicate in entries[1:]:
            register.append((account, day, operation, "Повтор", "Ідентична операція", duplicate))
        movements[account, day][0] += debit
        movements[account, day][1] += credit
        matches = accounts.get(account, [])
        if len(matches) != 1:
            message = "IBAN відсутній у довіднику" if not matches else "Дубль IBAN у довіднику"
            register.append((account, day, operation, REVIEW, message, source))
            continue
        program, fund, kkd = matches[0]
        if kkd:
            register.append((account, day, operation, "Транзит", f"ККД власного рахунку {kkd}", source))
            continue
        if fund == "9":
            register.append((account, day, operation, "Окремий облік", "Фонд 9", source))
            continue
        try:
            if fund not in FORMS or not re.fullmatch(r"[0-9]{7}", program):
                raise ValueError("Фонд або КПКВ потребує перевірки; 4-3м поза MVP")
            if is_restoration(row.get("purpose", "")):
                register.append((account, day, operation, SKIPPED, "", source))
                continue
            book, kekv, category, amount = classify(fund, debit, credit, row)
        except ValueError as error:
            register.append((account, day, operation, REVIEW, str(error), source))
            continue
        form, suffix = FORMS[fund]
        book += suffix
        target = f"Звіт {day.year}/Звіт {form}/{book}/{book} ({day:%m}).xlsx"
        purpose = row.get("purpose", "")
        codes = set(re.findall(r"\bКПК(?:В)?\s*[:=-]?\s*([0-9]{7})\b", purpose, re.I))
        prefix = re.match(r"^\s*(?:[0-9]{3}\s+)?([0-9]{7})\s*[;,]", purpose)
        if prefix:
            codes.add(prefix[1])
        warning = "КПКВ у призначенні відрізняється від довідника" if codes - {program} else ""
        register.append((account, day, operation, PREVIEW, warning, source))
        posting = (day, fund, program, target, kekv, category, amount, source, warning, purpose)
        if fund == "2" and category.startswith("C"):
            tuition[posting[:6]].append(posting)
        else:
            postings.append(posting)
    for key, items in tuition.items():
        amount = sum((item[6] for item in items), ZERO)
        sources = "\n".join(item[7] for item in items)
        warnings = "\n".join(sorted({item[8] for item in items if item[8]}))
        postings.append((*key, amount, sources, warnings, "Денна плата за навчання"))
    return register, sorted(postings), movements


def reconcile(movements, reported, incomplete):
    for account, day in sorted(movements.keys() | reported.keys() | (incomplete - {None})):
        debit, credit = movements.get((account, day), (ZERO, ZERO))
        values = reported.get((account, day), {})
        expected = tuple(next(iter(values[key])) if len(values.get(key, ())) == 1 else None
                         for key in TOTALS)
        opening, expected_debit, expected_credit, closing = expected
        calculated = opening + credit - debit if opening is not None else None
        if None in incomplete or (account, day) in incomplete:
            status = "Є некоректні або конфліктні рядки"
        elif any(len(items) > 1 for items in values.values()):
            status = "Конфлікт підсумків виписки"
        elif None in expected:
            status = "Підсумки виписки неповні"
        elif (debit, credit, calculated) == (expected_debit, expected_credit, closing):
            status = "Арифметика виписки збігається"
        else:
            status = "Розбіжність у виписці"
        yield account, day, debit, credit, *expected, calculated, status


def add_sheet(book, title, headers, rows):
    sheet = book.create_sheet(title)
    sheet.append(headers)
    for row in rows:
        sheet.append(row)
        for cell in sheet[sheet.max_row]:
            if isinstance(cell.value, str):
                cell.data_type = "s"
            elif isinstance(cell.value, Decimal):
                cell.number_format = "#,##0.00"
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    for index, header in enumerate(headers, 1):
        sheet.column_dimensions[get_column_letter(index)].width = max(18, len(header) + 4)


def main():
    parser = argparse.ArgumentParser(description=__doc__,
                                     formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("accounts", type=Path, help="Довідник рахунків XLSX")
    parser.add_argument("statements", type=Path, nargs="+", help="Виписки у проміжному CSV")
    parser.add_argument("-o", "--output", type=Path, default=Path("Реєстр СДО.xlsx"))
    args = parser.parse_args()
    try:
        if args.output.suffix.lower() != ".xlsx":
            raise ValueError("Вихідний файл має мати розширення .xlsx")
        if args.output.exists():
            raise ValueError("Вихідний файл уже існує. Вкажіть нове ім’я.")
        accounts = load_accounts(args.accounts)
        groups, reported, invalid, incomplete, originals = load_rows(args.statements)
        register, postings, movements = prepare(accounts, groups, incomplete)
        book = Workbook()
        book.remove(book.active)
        add_sheet(book, "Рознесення", ("Дата за", "Фонд", "КПКВ", "Цільова книга", "КЕКВ",
                  "Категорія", "Сума", "Джерела", "Попередження", "Призначення"), postings)
        audit_fields = ("document", "document_date", "print_date", "debit", "credit", "purpose")
        audit = ((*entry, *(originals[entry[-1]].get(field, "") for field in audit_fields))
                 for entry in [*register, *invalid])
        add_sheet(book, "Операції", ("Власний IBAN", "Дата за", "Тип операції", "Статус",
                  "Коментар", "Джерело", "Номер документа", "Дата документа",
                  "Дата друку", "Дебет джерела", "Кредит джерела", "Призначення"), audit)
        add_sheet(book, "Звірка виписки", ("Власний IBAN", "Дата за", "Дебет рядків",
                  "Кредит рядків", "Вхідний", "Дебет виписки", "Кредит виписки",
                  "Вихідний", "Розрахований вихідний", "Результат"),
                  reconcile(movements, reported, incomplete))
        digest = hashlib.sha256(args.accounts.read_bytes()).hexdigest()
        add_sheet(book, "Джерела", ("Файл", "SHA-256 довідника"),
                  [(str(args.accounts.resolve()), digest)])
        with args.output.open("xb") as stream:
            try:
                book.save(stream)
            except Exception:
                stream.close()
                args.output.unlink()
                raise
    except (OSError, ValueError, KeyError, csv.Error) as error:
        parser.exit(1, f"Помилка: {error}\n")
    print(args.output)


if __name__ == "__main__":
    main()
