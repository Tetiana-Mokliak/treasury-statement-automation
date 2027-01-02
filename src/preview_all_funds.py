"""Спільний перегляд операцій 2м, 4-1м і 4-2м із папки PDF."""

import argparse
import csv
import re
import sys
from collections import defaultdict
from pathlib import Path
from subprocess import CalledProcessError

from cash_rules import PARENT_REFUND, SKIPPED
from preview_general_expenses import preview_expenses
from preview_general_funding import preview_funding
from preview_general_restorations import cash_adjustment
from preview_special_receipts import CERTIFICATE, preview_receipts
from prior_year_returns import is_prior_year_return
from read_sdo_pdf import read_pdf
from sdo_mvp import date, load_accounts, money
from posting_matches import CHECK, kind
from tuition_preview import tuition_preview

FORMS = {"0": "2м", "2": "4-1м", "3": "4-2м"}
READY = "До рознесення"
REVIEW = "Ручна перевірка"


def read_folder(folder):
    paths = sorted(path for path in folder.iterdir()
                   if path.is_file() and path.suffix.lower() == ".pdf")
    if not paths:
        raise ValueError("У папці немає PDF.")
    for path in paths:
        try:
            rows = list(read_pdf(path, include_counterparty=True, include_funding_fields=True,
                                 include_payer_name=True, include_recipient_name=True))
        except (OSError, ValueError, CalledProcessError) as error:
            raise ValueError(f"{path.name}: {error}") from error
        if not rows:
            raise ValueError(f"{path.name}: у PDF не знайдено операцій.")
        yield from rows


WASTE_PAPER = re.compile(r"\bмакулатур(?:а|и|і|у|ою|о)\b", re.IGNORECASE)


UTILITY_REIMBURSEMENT = re.compile(
    r"\bвідшкод[а-яіїєґ]*\b.*\b(?:вод[аиу]\b|водопостач\w*|водовідвед\w*|електроенерг\w*|теплопостач\w*)"
)


def utility_reimbursements(accounts, rows):
    versions = defaultdict(set)
    for row in rows:
        key = (date(row[0]), row[1], row[2])
        versions[key].add((money(row[5]), money(row[6]), row[7], row[9]))

    for (day, account, operation), variants in versions.items():
        if len(variants) != 1 or not operation.endswith("C"):
            continue
        debit, credit, purpose, payer = next(iter(variants))
        payer_matches = accounts.get(payer, [])
        if debit or credit <= 0 or len(payer_matches) != 1 or payer_matches[0][2] != "25010300":
            continue
        normalized = purpose.casefold().replace("i", "і").replace("ï", "ї")
        if UTILITY_REIMBURSEMENT.search(normalized) or kind(normalized) == "оренда":
            yield day, account, operation, credit, purpose


def natural_debit_statuses(accounts, rows, natural_sources):
    credits = defaultdict(set)
    debits = defaultdict(set)
    for row in rows:
        day, account, operation = date(row[0]), row[1], row[2]
        program = accounts[account][0][0]
        key = (day, account, operation)
        document = row[3].strip()
        debit, credit = money(row[5]), money(row[6])
        if key in natural_sources:
            credits[key].add((day, account, program, document, credit))
        if operation.endswith("D") and debit > 0:
            debits[key].add(((day, account, program, document, debit), credit,
                             row[7], row[9]))

    credit_index = defaultdict(set)
    debit_index = defaultdict(set)
    for key, variants in credits.items():
        if len(variants) == 1:
            match, = variants
            if match[3]:
                credit_index[match].add(key)
    for key, variants in debits.items():
        for match, _, _, _ in variants:
            debit_index[match].add(key)

    for key, variants in debits.items():
        if len(variants) != 1:
            yield key, None, "", False, "Суперечливий повтор дебету 4-2м"
            continue
        (match, credit, purpose, _), = variants
        _, _, _, document, amount = match
        linked = (
            bool(document) and not credit
            and len(credit_index[match]) == 1 and len(debit_index[match]) == 1
        )
        reason = (f"Довідка № {document}" if linked
                  else "Дебет 4-2м: немає однозначного зв’язку з натуральною довідкою")
        yield key, amount, purpose, linked, reason


def read_refund_confirmations(path):
    confirmations = {}
    with path.open(encoding="utf-8-sig", newline="") as stream:
        for row in csv.DictReader(stream, delimiter=";"):
            key = (date(row["Дата за"].strip()), row["Власний IBAN"].strip(),
                   row["Тип операції"].strip())
            payment_date = date(row["Дата початкової оплати"].strip())
            payment_reference = row["Документ початкової оплати"].strip()
            if not payment_reference or key in confirmations:
                raise ValueError("Потрібен один підтвердний документ для кожного повернення.")
            confirmations[key] = (payment_date, payment_reference)
    return confirmations


REWARD = re.compile(
    r"винагорода\s+(?:по|за)\s+зарплатн\w*\s+про[єе]кт\w*", re.IGNORECASE
)
REWARD_PERIOD = re.compile(r"за період з (\d{2}\.\d{2}\.\d{4}) по (\d{2}\.\d{2}\.\d{4})",
                           re.IGNORECASE)


def transit_purpose(purpose):
    text = purpose.casefold().replace("i", "і").replace("ï", "ї")
    text = re.sub(r"^власні надходження розпорядників\s+", "", " ".join(text.split()))
    return re.sub(r"\s*([;,.])\s*", r"\1", text)


def natural_transit_purpose(purpose):
    text = transit_purpose(purpose)
    if not CERTIFICATE.search(text):
        return text
    return re.sub(
        r"^зарахування власних надходжень в натуральній формі \(довідки\)(?=;)",
        "", text,
    )


def transit_payer(row, transit_rows, accounts, *, natural=False):
    day, account, operation, document = row[:4]
    transit = row[9]
    program, fund, _ = accounts[account][0]
    route = accounts.get(transit, [])
    if (len(route) != 1 or route[0][:2] != (program, fund)
            or not route[0][2] or not document):
        return ""

    normalize = natural_transit_purpose if natural else transit_purpose
    purpose = normalize(row[7])
    if not purpose:
        return ""
    amount = money(row[6])
    candidates, transfers = set(), set()
    for other in transit_rows.get((date(day), transit), ()):
        signature = (other[2], other[3], money(other[5]), money(other[6]),
                     normalize(other[7]), other[9], other[11])
        if other[2] == operation[:-1] + "D":
            transfers.add(signature)
        elif (other[2].endswith("C") and other[3] == document
              and not money(other[5]) and money(other[6]) == amount
              and signature[4] == purpose and other[9] not in accounts):
            candidates.add(signature)
    if len(transfers) != 1 or len(candidates) != 1:
        return ""
    _, ref, debit, credit, details, recipient, _ = next(iter(transfers))
    if (ref, debit, credit, details, recipient) != (document, amount, 0, purpose, account):
        return ""
    return next(iter(candidates))[-1]


def reward_description(row, transit_rows, accounts):
    span = REWARD_PERIOD.search(row[7])
    bank = transit_payer(row, transit_rows, accounts)
    if span is None or not bank:
        return ""
    start, end = span.groups()
    return f"Винагорода за зарплатним проєктом за період {start}–{end} ({bank})"


def preview_all(accounts, rows, *, confirmed_refunds=None):
    confirmed_refunds = confirmed_refunds or {}
    funds = defaultdict(list)
    raw = {}
    separate = defaultdict(set)
    transit_rows = defaultdict(list)
    output = []

    def add(day, form, program="", book="", column="", kekv="", amount=None,
            operation="", description="", status=READY, reason="", account=""):
        output.append((day, form, program, book, column, kekv, amount,
                       operation, description, status, reason, account))

    for row in rows:
        day, account, operation = date(row[0]), row[1], row[2]
        key = (day, account, operation)
        debit, credit = money(row[5]), money(row[6])
        matches = accounts.get(account, [])
        if len(matches) != 1:
            if key not in raw:
                add(day, "", operation=operation, status=REVIEW,
                    reason="Власний IBAN потребує перевірки", account=account)
            raw[key] = row
            continue
        program, fund, kkd = matches[0]
        if kkd and fund in {"2", "3"}:
            transit_rows[day, account].append(row)
        if kkd or not (debit or credit):
            continue
        if fund == "9":
            separate[key].add((program, debit, credit, row[7]))
            continue
        if fund not in FORMS:
            if key not in raw:
                add(day, "", program, operation=operation, status=REVIEW,
                    reason="Фонд поза межами перегляду", account=account)
            raw[key] = row
            continue
        funds[fund].append(row)

    for (day, account, operation), versions in separate.items():
        if len(versions) != 1:
            add(day, "Фонд 9", operation=operation, status=REVIEW,
                reason="Суперечливі дані операції фонду 9", account=account)
            continue
        program, debit, credit, purpose = next(iter(versions))
        add(day, "Фонд 9", program, amount=credit or debit, operation=operation,
            description=purpose, status="Окремий облік", account=account)

    def add_issues(form, issues):
        for day, account, operation, reason in issues:
            add(day, form, accounts[account][0][0], operation=operation,
                status=REVIEW, reason=reason, account=account)

    # Відокремлюємо повернення до підсумовування кредитів і до запису видатків.
    titles = {"0": "Касові видатки", "2": "Касові видатки СФ", "3": "Касові видатки ІД"}
    for fund, title in titles.items():
        groups = defaultdict(dict)
        for row in funds[fund]:
            key = date(row[0]), row[1], row[2]
            groups[key][tuple(row[:8]) + tuple(row[9:])] = row
        funds[fund] = []
        for (day, account, operation), versions in groups.items():
            program = accounts[account][0][0]
            if fund == "0" and all(is_prior_year_return(
                day, operation, money(r[5]), money(r[6]), r[7], r[10][1], r[12]
            ) for r in versions.values()):
                continue
            # Не дозволяємо іншій версії дебету обійти перевірку через інший маршрут.
            if len(versions) > 1 and any(money(r[5]) for r in versions.values()):
                add(day, FORMS[fund], program, operation=operation, status=REVIEW,
                    reason="Суперечливий повтор", account=account)
                continue
            adjustments = []
            for r in versions.values():
                # Власні надходження з транзиту й натуральні довідки мають свої правила.
                transit = any(item[2] for item in accounts.get(r[9], []))
                if (fund == "3" and CERTIFICATE.search(r[7])) or (
                    fund == "2" and money(r[5]) and PARENT_REFUND.search(r[7])
                ) or (
                    transit and money(r[6]) and fund in {"2", "3"}
                ):
                    adjustments.append(None)
                else:
                    adjustments.append(cash_adjustment(r, program))
            if not any(adjustments):
                funds[fund].extend(versions.values())
                continue
            if len(versions) != 1:
                add(day, FORMS[fund], program, operation=operation, status=REVIEW,
                    reason="Суперечливий повтор", account=account)
                continue
            status, kekv, amount, description = adjustments[0]
            if status == "Повернення коштів":
                add(day, FORMS[fund], program, f"{title} ({day:%m}).xlsx", kekv=kekv,
                    amount=amount, operation=operation, description=description, account=account)
            else:
                add(day, FORMS[fund], program, amount=amount, operation=operation,
                    description=description, status=SKIPPED if status == SKIPPED else REVIEW,
                    reason="" if status == SKIPPED else status, account=account)

    def add_expenses(fund, source, excluded):
        expenses = (r[:9] + [r[10], r[12]] for r in source
                    if (date(r[0]), r[1], r[2]) not in excluded)
        for result in preview_expenses(accounts, expenses, target_fund=fund, book_title=titles[fund]):
            day, account, operation, program, kekv, amount, book, purpose, status, description = result
            ready = status == "Касовий видаток"
            add(day, FORMS[fund], program, book if ready else "", kekv=kekv, amount=amount or None,
                operation=operation, description=description if ready else purpose,
                status=READY if ready else REVIEW, reason="" if ready else status, account=account)
            excluded.add((day, account, operation))

    ordinary = funds["0"]
    funding, issues = preview_funding(accounts, (row[:9] + [row[10]] for row in ordinary))
    add_issues("2м", issues)
    for day, program, kekv, amount, book, operation in funding:
        add(day, "2м", program, book, kekv=kekv, amount=amount,
            operation=operation, description="Фінансування")
    add_expenses("0", ordinary, set())

    included = set()
    totals, issues = tuition_preview(accounts, (row[:10] for row in funds["2"]), included=included)
    add_issues("4-1м", issues)
    for day, program, amount in totals:
        add(day, "4-1м", program, f"Надходження СФ ({day:%m}).xlsx", "C",
            amount=amount, description="Плата за навчання за день")
    included.update((day, account, operation) for day, account, operation, _ in issues)
    special_credits = defaultdict(dict)
    for row in funds["2"] + funds["3"]:
        if row[2].endswith("C"):
            key = date(row[0]), row[1], row[2]
            special_credits[key][tuple(row[:8]) + tuple(row[9:])] = row

    for key, versions in special_credits.items():
        day, account, operation = key
        program, fund, _ = accounts[account][0]
        if fund != "2" or key in included or len(versions) != 1:
            continue
        row = next(iter(versions.values()))
        route = accounts.get(row[9], [])
        if len(route) != 1 or route[0][2] != "25010200":
            continue
        amount = money(row[6])
        if money(row[5]) or amount <= 0:
            reason = "Перевірте дебет і кредит за ККД 25010200"
        elif not WASTE_PAPER.search(row[7]):
            reason = "ККД 25010200 · у призначенні не підтверджено макулатуру"
        else:
            payer = transit_payer(row, transit_rows, accounts).strip()
            reason = "" if payer else "Потрібно підтвердити первинного платника в транзиті"
        if reason:
            add(day, "4-1м", program, amount=amount, operation=operation, description=row[7],
                status=REVIEW, reason=reason, account=account)
        else:
            add(day, "4-1м", program, f"Надходження СФ ({day:%m}).xlsx", "D",
                amount=amount, operation=operation, description=f"Макулатура ({payer})",
                account=account)
        included.add(key)

    for day, account, operation, amount, purpose in utility_reimbursements(accounts, funds["2"]):
        program = accounts[account][0][0]
        key = day, account, operation
        versions = special_credits[key]
        payer = transit_payer(next(iter(versions.values())), transit_rows, accounts) if len(versions) == 1 else ""
        if payer:
            description = f"{purpose} ({payer})"
            rent = kind(purpose) == "оренда"
            add(day, "4-1м", program, f"Надходження СФ ({day:%m}).xlsx", "E",
                amount=amount, operation=operation, description=description, account=account,
                status=CHECK if rent else READY,
                reason="Оренда · перевірте запис у колонці E" if rent else "")
        else:
            add(day, "4-1м", program, amount=amount, operation=operation, description=purpose,
                status=REVIEW, reason="Потрібно підтвердити первинного платника в транзиті", account=account)
        included.add(key)
    parent_keys = {(date(r[0]), r[1], r[2]) for r in funds["2"] if PARENT_REFUND.search(r[7])}
    add_expenses("2", (r for r in funds["2"] if (date(r[0]), r[1], r[2]) not in parent_keys),
                 included)
    for row in funds["2"]:
        day, account, operation = date(row[0]), row[1], row[2]
        key = (day, account, operation)
        if key in included:
            continue
        included.add(key)
        program = accounts[account][0][0]
        purpose = row[7]
        debit, credit = money(row[5]), money(row[6])
        if (operation.endswith("D") and debit > 0 and not credit
                and PARENT_REFUND.search(purpose)):
            confirmation = confirmed_refunds.get(key)
            if confirmation is None:
                reason = "Потрібно підтвердити початкову оплату й дату"
            elif confirmation[0].year != day.year or confirmation[0] > day:
                reason = "Дата початкової оплати поза поточним бюджетним роком або після повернення"
            elif not re.fullmatch(r"[0-9]{7}", program):
                reason = "КПКВ з довідника потребує перевірки"
            else:
                add(day, "4-1м", program, f"Надходження СФ ({day:%m}).xlsx", "C",
                    amount=-debit, operation=operation, description="Повернення батьківської плати",
                    account=account)
                continue
            add(day, "4-1м", program, amount=-debit, operation=operation,
                description="Повернення батьківської плати", status=REVIEW, reason=reason, account=account)
        else:
            add(day, "4-1м", program, operation=operation, description=purpose, status=REVIEW,
                reason="Операція поза погодженим підсумком плати за навчання", account=account)

    natural_sources = set()
    reward_rows = defaultdict(dict)
    for row in funds["3"]:
        if row[2].endswith("C") and money(row[6]) > 0:
            key = date(row[0]), row[1], row[2]
            reward_rows[key][tuple(row[:8] + row[9:])] = row

    rewards = set()
    for key, versions in reward_rows.items():
        if not any(REWARD.search(row[7]) for row in versions.values()):
            continue
        rewards.add(key)
        day, account, operation = key
        program = accounts[account][0][0]
        row = next(iter(versions.values()))
        description = ""
        if len(versions) == 1 and not money(row[5]):
            description = reward_description(row, transit_rows, accounts)
        if description:
            add(day, "4-2м", program, f"Надходження ІД ({day:%m}).xlsx", "C",
                amount=money(row[6]), operation=operation, description=description, account=account)
        else:
            add(day, "4-2м", program, operation=operation, status=REVIEW, account=account,
                reason="Потрібно підтвердити переказ винагороди та банк-платник")

    receipts, issues, expenses = preview_receipts(
        accounts, (row[:10] for row in funds["3"]
                   if (date(row[0]), row[1], row[2]) not in rewards), include_expenses=True,
        natural_sources=natural_sources,
    )
    add_issues("4-2м", issues)
    receipt_candidates = defaultdict(list)
    for (day, account, operation), versions in special_credits.items():
        program, fund, _ = accounts[account][0]
        if fund == "3":
            receipt_candidates[day, program, operation].extend(versions.values())

    confirmed = set()
    for day, program, book, column, amount, operation in receipts:
        key = day, program, operation
        candidates = receipt_candidates[key]
        payer = ""
        if len(candidates) == 1:
            payer = transit_payer(candidates[0], transit_rows, accounts, natural=column == "D")
        label = "Натуральне надходження" if column == "D" else "Грошове надходження"
        if payer:
            confirmed.add(key)
            add(day, "4-2м", program, book, column, amount=amount, operation=operation,
                description=f"{label} ({payer})", account=candidates[0][1])
        else:
            add(day, "4-2м", program, amount=amount, operation=operation, description=label,
                status=REVIEW, reason="Потрібно підтвердити первинного платника в транзиті")

    for day, program, book, kekv, amount, operation in expenses:
        if (day, program, operation) in confirmed:
            add(day, "4-2м", program, book, kekv=kekv, amount=amount,
                operation=operation, description="Натуральний видаток за довідкою")
    natural_sources = {
        (day, account, operation) for day, account, operation in natural_sources
        if (day, accounts[account][0][0], operation) in confirmed
    }

    natural_keys = set()
    certificate_docs = {(date(r[0]), r[1], r[3].strip()) for r in funds["3"]
                        if r[3].strip() and CERTIFICATE.search(r[7])}
    certificate_keys = {(date(r[0]), r[1], r[2]) for r in funds["3"]
                        if (date(r[0]), r[1], r[3].strip()) in certificate_docs}
    for (day, account, operation), amount, purpose, linked, reason in natural_debit_statuses(
        accounts, funds["3"], natural_sources
    ):
        key = (day, account, operation)
        if not linked and amount is not None and not CERTIFICATE.search(purpose) and key not in certificate_keys:
            continue
        natural_keys.add(key)
        add(day, "4-2м", accounts[account][0][0], amount=amount, operation=operation,
            description=purpose, status="Враховано за натуральною довідкою" if linked else REVIEW,
            reason=reason, account=account)
    add_expenses("3", funds["3"], natural_keys)
    return sorted(output, key=lambda item: (item[0], item[1], item[2], item[9], item[7]))


def write_preview(rows, stream):
    table = csv.writer(stream, delimiter=";")
    table.writerow(["Дата за", "Форма", "КПКВ", "Книга", "Колонка", "КЕКВ", "Сума",
                    "Тип операції", "Зміст", "Статус", "Причина", "Власний IBAN"])
    for day, form, program, book, column, kekv, amount, *details in rows:
        shown = "" if amount is None else f"{amount:.2f}".replace(".", ",")
        table.writerow([day.strftime("%d.%m.%Y"), form, program, book, column, kekv, shown, *details])


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("folder", type=Path, help="Папка з виписками PDF")
    parser.add_argument("accounts", type=Path, help="Довідник рахунків XLSX")
    parser.add_argument("--confirmed-refunds", type=Path,
                        help="Локальний CSV із підтвердженими початковими оплатами")
    args = parser.parse_args()
    try:
        confirmations = read_refund_confirmations(args.confirmed_refunds) if args.confirmed_refunds else {}
        rows = preview_all(load_accounts(args.accounts), read_folder(args.folder),
                           confirmed_refunds=confirmations)
    except (OSError, ValueError, KeyError, csv.Error) as error:
        parser.exit(1, f"Перегляд зупинено: {error}\n")
    write_preview(rows, sys.stdout)


if __name__ == "__main__":
    main()
