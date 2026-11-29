"""Перегляд дебетових операцій 2м для підтвердження касових видатків."""

import argparse
import csv
import re
import sys
from collections import defaultdict
from pathlib import Path
from subprocess import CalledProcessError

from read_sdo_pdf import read_pdf
from sdo_mvp import ZERO, date, load_accounts, money, resolve_kekv


def preview_expenses(accounts, rows):
    operations = defaultdict(set)
    for day, account, operation, _, _, debit, credit, purpose, page, fields in rows:
        _, codes = fields
        operations[date(day), account, operation].add(
            (money(debit), money(credit), purpose, codes)
        )

    for (day, account, operation), versions in sorted(operations.items()):
        if not any(debit > ZERO for debit, _, _, _ in versions):
            continue
        matches = accounts.get(account, [])
        if len(matches) != 1:
            yield day, account, operation, "", "", "", "", "", "IBAN потребує перевірки"
            continue
        program, fund, account_kkd = matches[0]
        if account_kkd or fund != "0":
            continue
        if len(versions) != 1:
            yield day, account, operation, program, "", "", "", "", "Суперечливий повтор"
            continue

        debit, credit, purpose, codes = next(iter(versions))
        kekv = book = ""
        try:
            if credit or not operation.endswith("D") or debit <= ZERO:
                raise ValueError("Суми та тип операції потребують перевірки")
            if not re.fullmatch(r"[0-9]{7}", program):
                raise ValueError("КПКВ з довідника потребує перевірки")
            explicit_codes = set(codes) - {"0000"}
            if len(explicit_codes) > 1:
                raise ValueError("Поля КЕКВ суперечать одне одному")
            kekv = resolve_kekv({"purpose": purpose, "kekv": next(iter(explicit_codes), "")})
        except ValueError as error:
            reason = str(error)
        else:
            book = f"Касові видатки ({day:%m}).xlsx"
            if kekv == "2111" and re.search(
                r"\b(?:зароб[іi]тн\w*\s+плат\w*|зарплат\w*|проф[\s-]*внеск\w*)\b",
                purpose,
                re.IGNORECASE,
            ):
                reason = "Касовий видаток"
            else:
                reason = "Підтвердити, що це касовий видаток"

        yield day, account, operation, program, kekv, debit, book, purpose, reason


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("statement", type=Path, help="Один PDF СДО")
    parser.add_argument("accounts", type=Path, help="Довідник рахунків XLSX")
    args = parser.parse_args()
    try:
        rows = list(read_pdf(args.statement, include_funding_fields=True))
        if not rows:
            raise ValueError("У PDF не знайдено операцій")
        candidates = list(preview_expenses(load_accounts(args.accounts), rows))
    except (OSError, ValueError, KeyError, CalledProcessError) as error:
        parser.exit(1, f"Перегляд зупинено: {error}\n")
    table = csv.writer(sys.stdout, delimiter=";")
    table.writerow(["Дата за", "Рахунок", "Тип операції", "КПКВ", "КЕКВ", "Сума",
                    "Можлива книга", "Призначення", "Результат перевірки"])
    for day, account, operation, program, kekv, amount, book, purpose, reason in candidates:
        displayed = f"{amount:.2f}".replace(".", ",") if amount != "" else ""
        table.writerow([day.strftime("%d.%m.%Y"), account, operation, program, kekv,
                        displayed, book, purpose, reason])


if __name__ == "__main__":
    main()
