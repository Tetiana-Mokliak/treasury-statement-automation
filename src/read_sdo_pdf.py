"""Читання одного текстового PDF СДО. Потрібен pdftotext (Poppler)."""

import csv
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path

DATE = r"\d{2}\.\d{2}\.\d{4}"
IBAN = r"UA\d{27}"
MONEY = r"\d+(?:[ \u00a0]\d{3})*[,.]\d{2}"
HEADER = re.compile(
    rf"(?ms)^[ \t]*За[ \t]+({DATE})[ \t]*$.*?^Рахунок:[ \t]+({IBAN})\b"
)
ROW = re.compile(
    rf"(?m)^[ \t]*\d+[ \t]+(\S+[DC])[ \t]+({IBAN})[ \t]*"
)
VALUES = re.compile(
    rf"(?m)^[ \t]*(.*?)[ \t]*({DATE})[ \t]+({MONEY})[ \t]+({MONEY})[ \t]*$"
)
FOOTER = re.compile(r"(?m)^[ \t]*Роздруковано з системи СДО.*\Z", re.S)
DOCUMENT_FRAGMENT = re.compile(r"([ \t]*)([A-Za-z0-9@./_-]+)[ \t]*")
COUNTERPARTY = re.compile(r"(?m)^Код та назва (?:платника|отримувача):[^\n]*\n")


def payer_name(details, *, role="платника"):
    label = re.search(rf'(?m)^Код та назва {role}:[ \t]*[0-9]+[ \t]*([^\n]*)', details)
    if not label:
        return ""
    name = label[1].strip()
    if name:
        return " ".join(name.split())

    preceding = details[:label.start()].rstrip().rsplit("\n", 1)[-1].strip()
    following = details[label.end():].lstrip().split("\n", 1)[0].strip()
    if (preceding.casefold() == "товариство з обмеженою відповідальністю"
            and re.fullmatch(r'["«][^"»]+["»]', following)):
        return f"ТОВ «{following[1:-1]}»"
    return ""


def find_pdftotext():
    directory = os.environ.get("TREASURY_POPPLER")
    if directory:
        exe = Path(directory) / "pdftotext.exe"
        return str(exe) if exe.is_absolute() and exe.is_file() else None
    local = Path(__file__).resolve().parents[1] / "poppler" / "Library" / "bin" / "pdftotext.exe"
    if local.is_file():
        return str(local)
    return shutil.which("pdftotext")


def pdf_text(path):
    executable = find_pdftotext()
    if not executable:
        raise FileNotFoundError("Перевірте TREASURY_POPPLER або pdftotext у PATH.")
    result = subprocess.run(
        [executable, "-layout", "-enc", "UTF-8", str(path.resolve()), "-"],
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        capture_output=True,
        check=True,
    )
    return result.stdout.decode("utf-8").replace("\r\n", "\n").replace("\r", "\n")


def read_pdf(path, **options):
    yield from read_operations(pdf_text(path), **options)


def read_operations(text, *, include_counterparty=False, include_funding_fields=False,
                    include_payer_name=False, include_recipient_name=False):
    account = None
    for page_no, page in enumerate(text.split("\f"), 1):
        if "ВИПИСКА З РАХУНКА" in page:
            header = HEADER.search(page)
            if header is None:
                raise ValueError(f"Сторінка {page_no}: не прочитано дату «За» або рахунок.")
            day, account = header.groups()
        page = page.split("Реєстр документів:", 1)[-1]
        page = FOOTER.sub("", page)
        matches = list(ROW.finditer(page))
        for index, match in enumerate(matches):
            if account is None:
                raise ValueError(f"Сторінка {page_no}: операція без шапки виписки.")
            end = matches[index + 1].start() if index + 1 < len(matches) else len(page)
            body = page[match.end():end]
            values = VALUES.search(body)
            if values is None:
                raise ValueError(f"Сторінка {page_no}, {match[1]}: не прочитано дебет і кредит.")
            document_tail, document_date, debit, credit = values.groups()
            row_start = page.rfind("\n", 0, match.start()) + 1
            account_end = match.end(2) - row_start
            date_offset = match.end() + values.start(2)
            date_column = date_offset - (page.rfind("\n", 0, date_offset) + 1)

            def fragment(line):
                part = DOCUMENT_FRAGMENT.fullmatch(line)
                if part and account_end < len(part[1]) < date_column:
                    return part[2]
                return ""

            before = page[:match.start()].rstrip("\n").split("\n")[-1]
            between = document_tail.splitlines()
            after = body[values.end():].splitlines()
            document = fragment(before)
            if len(between) > 1:
                document += "".join(fragment(line) for line in between[:-1])
            if between:
                document += between[-1].strip()
            if len(after) > 1:
                document += fragment(after[1])
            details = body[values.end():]
            party = COUNTERPARTY.search(details)
            purpose_start = details[party.end():] if party else details
            purpose_text = purpose_start.split("Структуроване призначення:", 1)[0]
            if "Призначення:" in purpose_text:
                left, right = purpose_text.split("Призначення:", 1)
                right = re.split(r"(?m)^[ \t]*КЕКВ[ \t]+\d{4}[ \t]*$|\n[ \t]*\n", right)[0]
                purpose = " ".join((left + " " + right).split())
            else:
                purpose = ""
            row = [day, account, match[1], document, document_date, debit, credit, purpose, page_no]
            if include_counterparty:
                row.append(match[2])
            if include_funding_fields:
                payer = re.search(r"(?m)^[ \t]*Код та назва платника:[ \t]*\d+[ \t]+([^\n]+)", details)
                codes = re.findall(r"(?m)^[ \t]*КЕКВ[ \t]+(\d{4})[ \t]*$", purpose_text)
                row.append((payer[1].strip() if payer else "", tuple(codes)))
            if include_payer_name:
                row.append(payer_name(details))
            if include_recipient_name:
                row.append(payer_name(details, role="отримувача"))
            yield row


if __name__ == "__main__":
    if len(sys.argv) != 2:
        raise SystemExit("Використання: python read_sdo_pdf.py виписка.pdf")
    rows = list(read_pdf(Path(sys.argv[1])))
    if not rows:
        raise SystemExit("У PDF не знайдено рядків операцій.")
    table = csv.writer(sys.stdout, delimiter=";")
    table.writerow(["Дата за", "Рахунок", "Тип операції", "Номер документа",
                    "Дата документа", "Дебет", "Кредит", "Призначення", "Сторінка"])
    table.writerows(rows)
