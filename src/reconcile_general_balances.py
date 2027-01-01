"""Звірка залишків форм 2м, 4-1м і 4-2м з виписками СДО на одну дату."""

import argparse
import csv
import re
from collections import defaultdict
from pathlib import Path
from subprocess import CalledProcessError

from prior_year_returns import is_prior_year_return
from read_sdo_pdf import DATE, HEADER, MONEY, pdf_text, read_operations
from sdo_mvp import ZERO, date, load_accounts, money

REPORTS = {
    "2м": ("0", "I8"),
    "4-1м": ("2", "O24"),
    "4-2м": ("3", "O23"),
}

CLOSING = re.compile(rf"(?m)^[ \t]*Вихідний залишок:[ \t]+({MONEY})(?:[ \t]+(Кр|Дб))?[ \t]*$")
PREVIOUS = re.compile(rf"(?m)^[ \t]*Дата попереднього руху:[ \t]+({DATE})\b")
BALANCE_0000 = re.compile(
    rf"(?m)^[ \t]*0000[ \t]+({MONEY})(?:[ \t]+(Кр|Дб))?[ \t]+"
    rf"({MONEY})[ \t]+({MONEY})[ \t]+({MONEY})(?:[ \t]+(Кр|Дб))?[ \t]*$"
)


OPENING = re.compile(rf"(?m)^[ \t]*Вхідний залишок:[ \t]+({MONEY})(?:[ \t]+(Кр|Дб))?[ \t]*$")
CHECK_HEADER = ("КПКВ", "Рахунок", "За", "Попередній рух", "Остання виписка",
                "Вихідний раніше", "Вхідний зараз", "Зміна між виписками", "Що перевірити")


def signed_balance(value, side):
    return -money(value) if side == "Дб" else money(value)


def continuity_issues(history, accounts, cutoff=None):
    """Порівнювати лише сусідні наявні виписки одного рахунку."""
    for account, days in sorted(history.items()):
        programs = sorted({str(item[0]) for item in accounts.get(account, ())})
        routes = accounts.get(account, ())
        label = "…" + account[-6:]
        if len(routes) == 1:
            _, fund, code = routes[0]
            if fund in {"0", "2", "3"}:
                label += f" · транзит ККД {code}" if code else " · основний"
        last = closing = None
        for day, versions in sorted(days.items()):
            if cutoff and day > cutoff:
                break
            problems = []
            previous = opening = end = None
            if len(versions) != 1:
                problems.append("Суперечливі виписки за одну дату")
            else:
                previous, opening, end = next(iter(versions))
                if previous and previous >= day:
                    problems.append("Некоректна дата попереднього руху")
                elif last and previous and last < previous:
                    problems.append(f"Немає виписки за {previous:%d.%m.%Y}")
                elif last and previous and previous < last:
                    problems.append("Дата попереднього руху раніша за останню виписку")
                if last and (opening is None or closing is None):
                    problems.append("Бракує залишку для порівняння")
                if end is None:
                    problems.append("Не прочитано вихідний залишок")
            change = opening - closing if opening is not None and closing is not None else None
            if change:
                problems.append("Вхідний залишок не збігається з попереднім вихідним")
            if problems:
                yield (", ".join(programs) or "Невідомий", label,
                       day.strftime("%d.%m.%Y"), previous.strftime("%d.%m.%Y") if previous else "",
                       last.strftime("%d.%m.%Y") if last else "", closing, opening, change,
                       ". ".join(problems))
            last, closing = day, end


def check_statements(folder, accounts, cutoff=None):
    history = defaultdict(lambda: defaultdict(set))
    statement_records(folder, include_operations=False, history=history)
    return list(continuity_issues(history, accounts, cutoff))


def statement_records(folder, *, include_operations=True, history=None):
    balances, operations = defaultdict(set), defaultdict(set)
    paths = sorted(path for path in folder.iterdir() if path.is_file() and path.suffix.lower() == ".pdf")
    if not paths:
        raise ValueError("У папці немає PDF-виписок.")
    for path in paths:
        text = pdf_text(path)
        for page in text.split("\f"):
            header = HEADER.search(page)
            closing = CLOSING.search(page)
            if not header:
                continue
            if history is not None:
                opening = OPENING.search(page)
                prior = PREVIOUS.search(page)
                history[header[2]][date(header[1])].add((
                    date(prior[1]) if prior else None,
                    signed_balance(*opening.groups()) if opening else None,
                    signed_balance(*closing.groups()) if closing else None,
                ))
            if not closing:
                continue
            day, account = header.groups()
            previous = PREVIOUS.search(page)
            detail = BALANCE_0000.search(page)
            values = None
            if detail:
                opening, opening_side, debit, credit, end, end_side = detail.groups()
                values = (signed_balance(opening, opening_side), money(debit), money(credit),
                          signed_balance(end, end_side))
            balances[date(day), account].add((
                signed_balance(*closing.groups()), date(previous[1]) if previous else None, values
            ))
        if not include_operations:
            continue
        for row in read_operations(text, include_funding_fields=True, include_recipient_name=True):
            day, account, operation = date(row[0]), row[1], row[2]
            operations[day, account, operation].add(
                (money(row[5]), money(row[6]), row[7], row[9][1], row[10])
            )
    return balances, operations


def pending_returns(balances, operations, cutoff, accounts):
    prior_moves = defaultdict(lambda: [ZERO, ZERO])
    for (day, account, operation), versions in operations.items():
        if day > cutoff or account not in accounts or len(versions) != 1:
            continue
        debit, credit, purpose, codes, recipient = next(iter(versions))
        if is_prior_year_return(day, operation, debit, credit, purpose, codes, recipient):
            prior_moves[day, account][0] += debit
            prior_moves[day, account][1] += credit

    confirmed = {}
    for (day, account), snapshots in sorted(balances.items()):
        if day > cutoff or account not in accounts or len(snapshots) != 1:
            continue
        _, previous, detail = next(iter(snapshots))
        if detail is None:
            continue
        opening, debit, credit, closing = detail
        if closing == ZERO:
            confirmed[day, account] = ZERO
        elif (opening >= ZERO and closing > ZERO
              and (opening == ZERO or (previous is not None and previous < day
                                      and confirmed.get((previous, account)) == opening))
              and prior_moves[day, account] == [debit, credit]
              and opening + credit - debit == closing):
            confirmed[day, account] = closing
    return confirmed


def read_form(path, *, balance_cell="I8"):
    balance_column = f"Залишок у {balance_cell}"
    result = {}
    with path.open(encoding="utf-8-sig", newline="") as stream:
        reader = csv.DictReader(stream, delimiter=";")
        if not {"КПКВ", balance_column}.issubset(reader.fieldnames or ()):
            raise ValueError(f"Потрібен CSV із колонками «КПКВ» та «{balance_column}».")
        for row in reader:
            program = row["КПКВ"]
            if not program or not re.fullmatch(r"[0-9]{7}", program) or program in result:
                raise ValueError(f"Некоректний або повторний КПКВ: {program}")
            result[program] = money(row[balance_column] or "", optional=True)
    return result


def reconcile(form, accounts, balances, operations, cutoff, *, target_fund="0"):
    by_program = defaultdict(set)
    ambiguous = set()
    for account, entries in accounts.items():
        for program, fund, revenue in entries:
            if fund == target_fund and not revenue and re.fullmatch(r"[0-9]{7}", program):
                by_program[program].add(account)
                if len(entries) != 1:
                    ambiguous.add(program)
    pending = {}
    if target_fund == "0":
        own_accounts = set().union(*by_program.values())
        pending = pending_returns(balances, operations, cutoff, own_accounts)
    for program in sorted(form.keys() | by_program.keys()):
        form_balance = form.get(program)
        expected = by_program[program]
        snapshots = [balances.get((cutoff, account), set()) for account in expected]
        statement_balance = None
        if expected and program not in ambiguous and all(len(items) == 1 for items in snapshots):
            statement_balance = sum((next(iter(items))[0] for items in snapshots), ZERO)

        difference = None
        note = ""
        if form_balance is None or statement_balance is None:
            status = "Немає даних для звірки"
        else:
            difference = form_balance - statement_balance
            status = "Збігається" if difference == ZERO else "Розбіжність"
            awaiting = sum((pending.get((cutoff, account), ZERO) for account in expected), ZERO)
            if difference < ZERO and awaiting > ZERO:
                note = f"Кошти минулого року очікують перерахування до бюджету: {awaiting:.2f} грн"
        yield cutoff.strftime("%d.%m.%Y"), program, form_balance, statement_balance, difference, status, note


def write_reconciliation(form_path, accounts, balances, operations, cutoff, output, *, report):
    fund, balance_cell = REPORTS[report]
    form = read_form(form_path, balance_cell=balance_cell)
    rows = list(reconcile(form, accounts, balances, operations, cutoff, target_fund=fund))
    with output.open("x", encoding="utf-8-sig", newline="") as stream:
        writer = csv.writer(stream, delimiter=";")
        writer.writerow(("Дата за", "КПКВ", "Залишок форми", "Залишок виписки",
                         "Форма мінус виписка", "Статус", "Примітка"))
        writer.writerows(rows)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("form", type=Path, help="CSV із залишками форми, перерахований на дату звірки")
    parser.add_argument("statements", type=Path, help="Папка з PDF-виписками")
    parser.add_argument("accounts", type=Path, help="Довідник рахунків XLSX")
    parser.add_argument("cutoff", type=date, help="Дата, на яку підготовлено форму, ДД.ММ.РРРР")
    parser.add_argument("output", type=Path, help="Новий CSV зі звіркою")
    parser.add_argument("--form", dest="report", choices=REPORTS, default="2м", help="Форма для звірки")
    args = parser.parse_args()
    try:
        accounts = load_accounts(args.accounts)
        balances, operations = statement_records(args.statements, include_operations=(args.report == "2м"))
        write_reconciliation(args.form, accounts, balances, operations, args.cutoff,
                             args.output, report=args.report)
    except (OSError, ValueError, KeyError, CalledProcessError, csv.Error) as error:
        parser.exit(1, f"Звірку зупинено: {error}\n")
    print(args.output)


if __name__ == "__main__":
    main()
