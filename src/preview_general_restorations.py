"""Попередній перегляд повернень коштів 2м."""

import argparse
import csv
import re
import sys
from collections import defaultdict
from pathlib import Path
from subprocess import CalledProcessError

from cash_rules import SKIPPED, cash_kekv, is_restoration, normalized
from prior_year_returns import RETURN, is_prior_year_return
from read_sdo_pdf import read_pdf
from sdo_mvp import ZERO, date, load_accounts, money


def cash_adjustment(row, program):
    """Повернути статус, КЕКВ, суму та зміст або залишити звичайну операцію."""
    account, operation, purpose, party = row[1], row[2], row[7], row[9]
    debit, credit = money(row[5]), money(row[6])
    if is_restoration(purpose):
        return SKIPPED, "", credit or debit, purpose
    if not credit or not RETURN.search(normalized(purpose)):
        return None
    try:
        if debit or credit <= ZERO or not operation.endswith("C") or not party or party == account:
            raise ValueError("Перевірте напрям і платника повернення")
        if not re.fullmatch(r"[0-9]{7}", program):
            raise ValueError("КПКВ з довідника потребує перевірки")
        kekv = cash_kekv(purpose, row[10][1])
    except ValueError as error:
        return str(error), "", credit, purpose
    payer = row[11].strip() if len(row) > 11 else ""
    return "Повернення коштів", kekv, -credit, purpose + (f" ({payer})" if payer else "")


def preview_restorations(accounts, rows, *, include_description=False, related=None):
    """Сумісність з окремим переглядом 2м. Мінусуємо лише зовнішній кредит."""
    groups = defaultdict(dict)
    for row in rows:
        key = (date(row[0]), row[1], row[2])
        groups[key][tuple(row[:8]) + tuple(row[9:])] = row
    postings, issues = [], []
    for key, versions in sorted(groups.items()):
        day, account, operation = key
        matches = accounts.get(account, [])
        if len(matches) != 1 or matches[0][1:] != ("0", ""):
            continue
        program = matches[0][0]
        candidates = [cash_adjustment(r, program) for r in versions.values()]
        if not any(candidates):
            continue
        if related is not None:
            related.add(key)
        if len(versions) != 1:
            issues.append((*key, "Суперечливий повтор"))
            continue
        row = next(iter(versions.values()))
        if is_prior_year_return(day, operation, money(row[5]), money(row[6]), row[7], row[10][1]):
            continue
        status, kekv, amount, description = candidates[0]
        if status != "Повернення коштів":
            issues.append((*key, status))
            continue
        posting = (day, program, kekv, amount, f"Касові видатки ({day:%m}).xlsx", operation, row[3])
        postings.append(posting + (description,) if include_description else posting)
    return postings, issues


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("statement", type=Path, help="Один PDF СДО")
    parser.add_argument("accounts", type=Path, help="Довідник рахунків XLSX")
    args = parser.parse_args()
    try:
        rows = list(read_pdf(args.statement, include_counterparty=True, include_funding_fields=True,
                             include_payer_name=True))
        if not rows:
            raise ValueError("У PDF не знайдено операцій")
        postings, issues = preview_restorations(load_accounts(args.accounts), rows, include_description=True)
    except (OSError, ValueError, KeyError, CalledProcessError) as error:
        parser.exit(1, f"Перегляд зупинено: {error}\n")

    table = csv.writer(sys.stdout, delimiter=";")
    table.writerow(["Дата за", "КПКВ", "КЕКВ", "Сума", "Книга", "Тип операції", "Номер документа", "Зміст"])
    for day, program, kekv, amount, book, operation, document, description in postings:
        table.writerow([day.strftime("%d.%m.%Y"), program, kekv,
                        f"{amount:.2f}".replace(".", ","), book, operation, document, description])
    for day, account, reference, reason in issues:
        print(f"{day:%d.%m.%Y} | {account} | {reference} | {reason}", file=sys.stderr)


if __name__ == "__main__":
    main()
