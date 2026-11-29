"""Попередній перегляд денних підсумків плати за навчання з папки PDF."""

import argparse
import csv
import sys
from pathlib import Path
from subprocess import CalledProcessError

from read_sdo_pdf import read_pdf
from sdo_mvp import load_accounts
from tuition_preview import tuition_preview


def preview_folder(directory, accounts_file):
    statements = sorted(
        path for path in directory.iterdir()
        if path.is_file() and path.suffix.lower() == ".pdf"
    )
    if not statements:
        raise ValueError("У папці немає PDF.")

    rows = []
    for statement in statements:
        try:
            entries = list(read_pdf(statement, include_counterparty=True))
        except (OSError, ValueError, CalledProcessError) as error:
            raise ValueError(f"{statement.name}: не вдалося прочитати PDF ({error}).") from error
        if not entries:
            raise ValueError(f"{statement.name}: не знайдено операцій.")
        rows.extend(entries)

    return tuition_preview(load_accounts(accounts_file), rows)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("directory", type=Path, help="Папка з PDF СДО")
    parser.add_argument("accounts", type=Path, help="Довідник рахунків XLSX")
    args = parser.parse_args()

    try:
        totals, issues = preview_folder(args.directory, args.accounts)
    except (OSError, ValueError, KeyError) as error:
        parser.exit(1, f"Перегляд зупинено: {error}\n")

    table = csv.writer(sys.stdout, delimiter=";")
    table.writerow(["Дата за", "КПКВ", "Книга", "Колонка", "Сума"])
    for day, program, amount in totals:
        table.writerow([day.strftime("%d.%m.%Y"), program, "Надходження СФ",
                        "C", f"{amount:.2f}".replace(".", ",")])
    for day, account, operation, reason in issues:
        print(f"{day:%d.%m.%Y} {account} {operation} — {reason}", file=sys.stderr)


if __name__ == "__main__":
    main()
