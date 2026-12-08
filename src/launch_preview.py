"""Створити й відкрити таблицю перегляду виписок у Windows."""

import csv
import io
import os
import shutil
from pathlib import Path
from tempfile import mkdtemp

from openpyxl import Workbook

from preview_all_funds import (
    preview_all, read_folder, read_refund_confirmations, write_preview,
)
from sdo_mvp import load_accounts


def ask_path(prompt):
    return input(prompt).strip().strip('"')


def create_preview(folder, accounts, output, *, confirmations=None):
    rows = preview_all(load_accounts(accounts), read_folder(folder),
                       confirmed_refunds=confirmations)
    buffer = io.StringIO(newline="")
    write_preview(rows, buffer)
    buffer.seek(0)

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Перегляд"
    for values in csv.reader(buffer, delimiter=";"):
        sheet.append(["", *values])
        for cell in sheet[sheet.max_row]:
            cell.data_type = "s"
    sheet["A1"] = "Погоджено"
    sheet.freeze_panes = "B2"
    sheet.auto_filter.ref = sheet.dimensions
    sheet.column_dimensions["A"].width = 15
    book_path = output / "Перегляд виписок.xlsx"
    workbook.save(book_path)
    workbook.close()
    return book_path


def main():
    try:
        if shutil.which("pdftotext") is None:
            raise ValueError("Windows не знаходить pdftotext. Потрібен Poppler у PATH.")
        folder = ask_path("Папка з виписками PDF: ")
        accounts = ask_path("Довідник рахунків XLSX: ")
        if not folder or not accounts:
            raise ValueError("Вкажіть папку з виписками й файл довідника.")
        refunds = ask_path("CSV підтверджених повернень або Enter, щоб пропустити: ")
        confirmations = read_refund_confirmations(Path(refunds)) if refunds else None
        output = Path(mkdtemp(prefix="sdo-preview-"))
        path = create_preview(Path(folder), Path(accounts), output, confirmations=confirmations)
    except (OSError, ValueError, KeyError, csv.Error, EOFError) as error:
        print(f"Перегляд зупинено: {error}")
        return 1

    print(f"Таблиця перегляду: {path}")
    try:
        os.startfile(path)
    except OSError as error:
        print(f"Відкрийте збережену таблицю вручну. {error}")
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
