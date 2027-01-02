"""Зіставлення з ручними та програмними записами місячних книг."""
from collections import defaultdict
from datetime import date as Date, datetime
from pathlib import Path
import re

from sdo_mvp import date, money

READY = "До рознесення"
MANUAL = "Уже внесено вручну"
AUTO = "Уже внесено програмою"
CHECK = "Потребує перевірки"
MARK = re.compile(r"(?:СДО|Фінансування|Касовий видаток|Повернення коштів|"
                  r"Грошовий благодійний внесок|Натуральна довідка) · (.+)")


def kind(text):
    value = str(text or "").casefold().replace("i", "і")
    if "відшкод" in value:
        return "відшкодування"
    return "оренда" if "оренд" in value else ""


def day_value(value):
    if isinstance(value, datetime):
        return value.date()
    return value if isinstance(value, Date) else date(str(value).strip())


def match_rows(rows, books, open_book):
    groups = defaultdict(list)
    certificates = defaultdict(list)
    result = {}
    for i, item in enumerate(rows):
        if item["Статус"] not in (READY, MANUAL, AUTO, CHECK):
            continue
        day = day_value(item["Дата за"])
        if day.year != 2027:
            continue
        program = item["КПКВ"]
        folder, titles = books[item["Форма"]]
        title = next((t for t in titles if item["Книга"] == f"{t} ({day:%m}).xlsx"), None)
        if not title or not re.fullmatch(r"[0-9]{7}", program):
            raise ValueError(f"Перевірте книгу та КПКВ у рядку {i+2}.")
        path = Path(folder) / title / item["Книга"]
        amount = money(item["Сума"])
        op, col = item["Тип операції"], item["Колонка"]
        natural = title == "Касові видатки ІД" and op.endswith("C") and amount > 0
        if natural or (title == "Надходження ІД" and col == "D"):
            certificates[day, program, op].append(i)
        daily = title == "Надходження СФ" and col == "C" and amount > 0
        key = path, program, day, col, item["КЕКВ"], None if daily else amount, natural
        groups[key].append(i)

    for key, indices in groups.items():
        try:
            match_group(key, indices, rows, open_book, result)
        except (FileNotFoundError, KeyError):
            for i in indices:
                result[i] = CHECK, f"{key[0].name} · немає книги або аркуша {key[1]}"
        except ValueError as error:
            for i in indices:
                result[i] = CHECK, str(error)
    for indices in certificates.values():
        states = {result.get(i, (READY,))[0] for i in indices}
        if CHECK in states or (READY in states and len(states) > 1):
            for i in indices:
                result[i] = CHECK, "Перевірте всю натуральну довідку. " + result.get(i, ("", ""))[1]
    return result


def match_group(key, indices, rows, open_book, result):
    path, program, day, col, code, amount, natural = key
    sheet = open_book(path)[program]
    if col:
        if col not in ("C", "D", "E"):
            raise ValueError("Перевірте колонку надходження")
        target, first, last = ord(col) - 64, 3, 43
    else:
        columns = [c.column for c in sheet[2][2:] if str(c.value).strip() == code]
        if len(columns) != 1:
            raise ValueError(f"Перевірте колонку КЕКВ {code}")
        target, first, last = columns[0], 4, 41

    manual, marked = [], []
    for n in range(first, last + 1):
        value = sheet.cell(n, target).value
        if value is None or value == 0:
            continue
        try:
            if day_value(sheet.cell(n, 1).value) != day:
                continue
            actual = money(str(value))
        except ValueError:
            raise ValueError(f"Перевірте дату або суму в рядку Excel {n}") from None
        if path.parent.name == "Касові видатки ІД":
            mode = str(sheet.cell(n, 3).value or "").casefold()
            if natural != ("натурал" in mode):
                if natural and not mode and actual == amount:
                    raise ValueError(f"Уточніть форму операції в рядку Excel {n}")
                continue
        cell = sheet.cell(n, 2)
        marker = MARK.fullmatch(cell.comment.text if cell.comment else "") or MARK.fullmatch(str(cell.value))
        if amount is None:
            if actual <= 0:
                continue
        elif actual != amount:
            if marker and any(marker[1] == rows[j]["Тип операції"] for j in indices):
                raise ValueError(f"Сума запису програми змінилась, рядок Excel {n}")
            continue
        if marker:
            marked.append((n, actual, marker[1]))
        else:
            manual.append((n, actual, cell.value))
    if amount is None and (manual or marked):
        total = sum(entry[1] for entry in manual + marked)
        diff = money(rows[indices[0]]["Сума"]) - total
        if diff or len(indices) != 1 or len(manual + marked) != 1:
            raise ValueError(f"У книзі {total:.2f} грн, виписка мінус книга {diff:+.2f} грн. "
                             f"Рядки Excel {[v[0] for v in manual + marked]}")
    # Порядок у перегляді можна змінити сортуванням в Excel.
    pending = sorted(indices, key=lambda i: (rows[i]["Тип операції"], rows[i]["Зміст"]))
    for n, _, operation in marked:
        candidates = [i for i in pending if
                      (rows[i]["Тип операції"] or "Денний підсумок навчання") == operation]
        if len(candidates) == 1:
            i = candidates[0]
            result[i] = AUTO, f"Рядок Excel {n}"
            pending.remove(i)
        elif candidates or amount is None or any(rows[i]["Тип операції"] == operation for i in indices):
            raise ValueError(f"Неоднозначна службова позначка, рядок Excel {n}")
    if not manual:
        return
    by_kind, matches = defaultdict(list), defaultdict(list)
    for i in pending:
        by_kind[kind(rows[i]["Зміст"]) if col == "E" else "-"].append(i)
    for n, _, text in manual:
        matches[kind(text) if col == "E" else "-"].append(n)
    if "" in matches or "" in by_kind:
        raise ValueError(f"Уточніть вид надходження, рядки Excel {[v[0] for v in manual]}")
    for label, numbers in matches.items():
        candidates = by_kind[label]
        if not candidates and label != "-" and all(kind(rows[i]["Зміст"]) != label for i in indices):
            continue
        ibans = {rows[i].get("Власний IBAN") for i in candidates}
        if len(numbers) > len(candidates) or len(ibans) > 1:
            raise ValueError(f"Неоднозначний збіг, рядки Excel {numbers}")
        if len(numbers) < len(candidates) and any(
                (rows[i]["Форма"] == "4-2м" and rows[i]["Колонка"] == "D") or
                (path.parent.name == "Касові видатки ІД" and natural) for i in candidates):
            raise ValueError(f"Уточніть натуральну довідку, рядки Excel {numbers}")
        for i, n in zip(candidates, numbers):
            result[i] = MANUAL, f"Рядок Excel {n}"
