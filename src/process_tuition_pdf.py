"""Читання одного PDF і запис одного підсумку 4-1м у нову копію."""

import argparse
from pathlib import Path
from subprocess import CalledProcessError

from read_sdo_pdf import read_pdf
from sdo_mvp import date, load_accounts
from tuition_preview import tuition_preview
from write_tuition_copy import write_copy


def process(statement, directory, accounts_file, destination):
    rows = list(read_pdf(statement, include_counterparty=True))
    if not rows:
        raise ValueError("У PDF не знайдено операцій.")
    if any(date(row[0]).year != 2027 for row in rows):
        raise ValueError("Для робочого запису всі дати «За» мають належати 2027 року.")

    totals, issues = tuition_preview(load_accounts(accounts_file), rows)
    if issues:
        details = "\n".join(
            f"{day:%d.%m.%Y} | {account} | {operation} | {reason}"
            for day, account, operation, reason in issues
        )
        raise ValueError(f"Є операції для перевірки.\n{details}")
    if len(totals) != 1:
        raise ValueError(f"Потрібен рівно один денний підсумок. Знайдено: {len(totals)}.")

    day, program, amount = totals[0]
    source = directory / "Звіт 4-1" / "Надходження СФ" / f"Надходження СФ ({day:%m}).xlsx"
    row = write_copy(source, destination, day, program, amount)
    return day, program, amount, row


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("statement", type=Path, help="Один PDF СДО")
    parser.add_argument("directory", type=Path, help="Коренева папка копії «Звіт 2027»")
    parser.add_argument("accounts", type=Path, help="Довідник рахунків XLSX")
    parser.add_argument("destination", type=Path, help="Шлях до нового файла XLSX")
    args = parser.parse_args()
    try:
        day, program, amount, row = process(
            args.statement, args.directory, args.accounts, args.destination
        )
    except CalledProcessError as error:
        message = error.stderr.decode("utf-8", errors="replace").strip()
        parser.exit(1, f"PDF не прочитано: {message}\n")
    except (OSError, ValueError, KeyError) as error:
        parser.exit(1, f"Запис зупинено: {error}\n")
    print(f"{args.destination} | {day:%d.%m.%Y} | КПКВ {program} | "
          f"{amount:.2f} грн | рядок {row}")


if __name__ == "__main__":
    main()
