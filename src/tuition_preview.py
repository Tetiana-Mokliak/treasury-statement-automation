"""Попередній підсумок плати за навчання з одного PDF СДО."""

import argparse
import csv
import sys
from collections import defaultdict
from pathlib import Path

from read_sdo_pdf import read_pdf
from sdo_mvp import ZERO, date, load_accounts, money


def tuition_preview(accounts, rows, *, included=None):
    operations = defaultdict(set)
    for day, account, operation, _, _, debit, credit, purpose, _, payer in rows:
        key = (account, date(day), operation)
        operations[key].add((money(debit), money(credit), payer, purpose))

    totals = defaultdict(lambda: ZERO)
    issues = []
    blocked_days = set()
    sources = defaultdict(set) if included is not None else None
    for (account, day, operation), versions in operations.items():
        matches = accounts.get(account, [])
        if len(matches) != 1:
            issues.append((day, account, operation, "Немає однозначного збігу IBAN"))
            continue

        program, fund, kkd = matches[0]
        if kkd or fund != "2":
            continue
        group = (day, program)
        if len(versions) != 1:
            blocked_days.add(group)
            issues.append((day, account, operation, "Суперечливий повтор"))
            continue

        debit, credit, payer, _ = next(iter(versions))
        if debit or credit <= ZERO or not operation.endswith("C"):
            continue
        payer_matches = accounts.get(payer, [])
        if len(payer_matches) != 1 or not payer_matches[0][2]:
            blocked_days.add(group)
            issues.append((day, account, operation, "ККД платника потребує перевірки"))
            continue
        if payer_matches[0][2] == "25010100":
            totals[group] += credit
            if sources is not None:
                sources[group].add((day, account, operation))

    results = [(day, program, amount) for (day, program), amount in sorted(totals.items())
               if (day, program) not in blocked_days]
    if included is not None:
        for day, program, _ in results:
            included.update(sources[day, program])
    return results, issues


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("accounts", type=Path, help="Довідник рахунків XLSX")
    parser.add_argument("statement", type=Path, help="Один PDF СДО")
    args = parser.parse_args()
    rows = list(read_pdf(args.statement, include_counterparty=True))
    if not rows:
        parser.exit(1, "У PDF не знайдено рядків операцій.\n")
    results, issues = tuition_preview(load_accounts(args.accounts), rows)
    table = csv.writer(sys.stdout, delimiter=";")
    table.writerow(["Дата за", "КПКВ", "Книга", "Колонка", "Сума"])
    for day, program, amount in results:
        table.writerow([day.strftime("%d.%m.%Y"), program, "Надходження СФ",
                        "C", f"{amount:.2f}".replace(".", ",")])
    for day, account, operation, reason in issues:
        print(f"{day:%d.%m.%Y} {account} {operation} — {reason}", file=sys.stderr)


if __name__ == "__main__":
    main()
