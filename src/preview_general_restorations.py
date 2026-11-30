"""Попередній перегляд підтвердженого відновлення касових видатків 2м."""

import argparse
import csv
import re
import sys
from collections import defaultdict
from pathlib import Path
from subprocess import CalledProcessError

from read_sdo_pdf import read_pdf
from sdo_mvp import ZERO, date, load_accounts, money, resolve_kekv

RESTORATION = re.compile(r"\bвідновлення\s+касових\s+видатків\b")
LATIN_I = str.maketrans({"i": "і", "ï": "ї"})


def preview_restorations(accounts, rows, *, include_description=False, related=None):
    returns = defaultdict(dict)
    grouped = defaultdict(set)
    for day, account, operation, document, _, debit, credit, purpose, _, counterparty, fields, *extra in rows:
        if not operation.endswith(("C", "D")):
            continue
        _, codes = fields
        key = (date(day), account, operation[:-1])
        if (include_description and operation.endswith("C") and counterparty != account
                and not money(debit) and money(credit) > ZERO
                and re.search(r"\bповернення\s+коштів\b", purpose.casefold().translate(LATIN_I))):
            matches = returns[key[0], account, money(credit)]
            matches.setdefault(operation, set()).add((purpose, extra[0] if extra else ""))
        grouped[key].add((operation, document, money(debit), money(credit),
                          purpose, counterparty, codes))

    postings, issues = [], []
    for key, versions in sorted(grouped.items()):
        day, account, reference = key
        if not any(RESTORATION.search(item[4].casefold().translate(LATIN_I))
                   for item in versions):
            continue
        matches = accounts.get(account, [])
        if len(matches) != 1:
            issues.append((*key, "Власний IBAN потребує перевірки"))
            continue
        program, fund, own_kkd = matches[0]
        if own_kkd or fund != "0":
            continue

        try:
            if len(versions) != 2:
                raise ValueError("Не знайдено однозначної внутрішньої пари Д/К")
            debit_row, credit_row = sorted(versions, key=lambda row: row[0][-1], reverse=True)
            debit_op, debit_doc, debit, debit_credit, _, debit_account, debit_codes = debit_row
            credit_op, credit_doc, credit_debit, credit, purpose, credit_account, credit_codes = credit_row
            if (debit_op != reference + "D" or credit_op != reference + "C"
                    or not debit_doc or debit_doc != credit_doc
                    or debit_account != account or credit_account != account
                    or debit <= ZERO or debit != credit or debit_credit or credit_debit
                    or set(debit_codes) != {"0000"}):
                raise ValueError("Внутрішня пара Д/К має неповні або суперечливі реквізити")
            if not RESTORATION.search(purpose.casefold().translate(LATIN_I)):
                raise ValueError("У кредитовому рядку немає ознаки відновлення видатків")
            explicit_codes = set(credit_codes) - {"0000"}
            if len(explicit_codes) != 1:
                raise ValueError("КЕКВ кредитового рядка потребує перевірки")
            kekv = resolve_kekv({"purpose": purpose, "kekv": next(iter(explicit_codes))})
            if not re.fullmatch(r"[0-9]{7}", program):
                raise ValueError("КПКВ з довідника потребує перевірки")
        except ValueError as error:
            issues.append((*key, str(error)))
            continue

        book = f"Касові видатки ({day:%m}).xlsx"
        posting = (day, program, kekv, -credit, book, credit_op, credit_doc)
        if include_description:
            candidates = returns.get((day, account, credit), {})
            if len(candidates) != 1 or len(next(iter(candidates.values()))) != 1:
                issues.append((*key, "Немає однозначного повернення для опису"))
                continue
            return_op, return_versions = next(iter(candidates.items()))
            return_purpose, payer = next(iter(return_versions))
            contracts = set(re.findall(
                r"\bдог(?:овір|овором|овору)?\.?\s*№\s*([0-9A-Za-zА-Яа-яІіЇїЄє/_-]+)",
                return_purpose, re.IGNORECASE
            ))
            if len(contracts) != 1 or not payer:
                issues.append((*key, "Номер договору або контрагент потребує перевірки"))
                continue
            posting += (f"Відновлення касових видатків за договором № {contracts.pop()} ({payer})",)
        if related is not None:
            related.update(((day, account, debit_op), (day, account, credit_op)))
            if include_description:
                related.add((day, account, return_op))
        postings.append(posting)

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
