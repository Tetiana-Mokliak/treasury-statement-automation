"""Попередній перегляд кредитових надходжень фінансування 2м з одного PDF."""

import argparse
import csv
import re
import sys
from collections import defaultdict
from pathlib import Path
from subprocess import CalledProcessError

from cash_rules import is_restoration, normalized
from prior_year_returns import RETURN, is_prior_year_return
from read_sdo_pdf import read_pdf
from sdo_mvp import ZERO, date, load_accounts, money, resolve_kekv


def preview_funding(accounts, rows):
    operations = defaultdict(set)
    for day, account, operation, _, _, debit, credit, purpose, _, fields in rows:
        payer, codes = fields
        key = (date(day), account, operation)
        operations[key].add((money(debit), money(credit), purpose, payer, codes))

    postings, issues = [], []
    for key, versions in sorted(operations.items()):
        day, account, operation = key
        if not any(credit > ZERO for _, credit, *_ in versions):
            continue
        matches = accounts.get(account, [])
        if len(matches) != 1:
            issues.append((*key, "Немає однозначного збігу IBAN у довіднику"))
            continue
        program, fund, account_kkd = matches[0]
        if account_kkd or fund != "0":
            continue

        try:
            if len(versions) != 1:
                raise ValueError("Суперечливий повтор")
            debit, credit, purpose, payer, codes = next(iter(versions))
            if is_prior_year_return(day, operation, debit, credit, purpose, codes):
                continue
            if is_restoration(purpose) or RETURN.search(normalized(purpose)):
                continue
            if debit or not operation.endswith("C"):
                raise ValueError("Суми та тип операції потребують перевірки")
            if " ".join(payer.casefold().split()) != "фінансове управління імр":
                raise ValueError("Потрібно підтвердити джерело фінансування")
            if not re.search(r"ф[іi]нансуван", purpose, re.IGNORECASE):
                raise ValueError("Потрібно підтвердити вид надходження")
            if not re.fullmatch(r"[0-9]{7}", program):
                raise ValueError("КПКВ з довідника потребує перевірки")

            explicit_codes = set(codes) - {"0000"}
            if len(explicit_codes) > 1:
                raise ValueError("Поля КЕКВ суперечать одне одному")
            kekv = resolve_kekv({"purpose": purpose, "kekv": next(iter(explicit_codes), "")})
        except ValueError as error:
            issues.append((*key, str(error)))
            continue

        book = f"Надходження ({day:%m}).xlsx"
        postings.append((day, program, kekv, credit, book, operation))

    return postings, issues


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("statement", type=Path, help="Один PDF СДО")
    parser.add_argument("accounts", type=Path, help="Довідник рахунків XLSX")
    args = parser.parse_args()
    try:
        rows = list(read_pdf(args.statement, include_funding_fields=True))
        if not rows:
            raise ValueError("У PDF не знайдено операцій")
        postings, issues = preview_funding(load_accounts(args.accounts), rows)
    except (OSError, ValueError, KeyError, CalledProcessError) as error:
        parser.exit(1, f"Перегляд зупинено: {error}\n")

    table = csv.writer(sys.stdout, delimiter=";")
    table.writerow(["Дата за", "КПКВ", "КЕКВ", "Сума", "Книга", "Тип операції"])
    for day, program, kekv, amount, book, operation in postings:
        table.writerow([day.strftime("%d.%m.%Y"), program, kekv,
                        f"{amount:.2f}".replace(".", ","), book, operation])
    for day, account, operation, reason in issues:
        print(f"{day:%d.%m.%Y} | {account} | {operation} | {reason}", file=sys.stderr)


if __name__ == "__main__":
    main()
