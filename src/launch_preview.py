"""Переглянути виписки або записати погоджені операції в копії книг."""

import csv
import io
import json
import os
import shutil
from collections import defaultdict
from contextlib import ExitStack
from datetime import datetime
from hashlib import file_digest
from pathlib import Path
from subprocess import CalledProcessError
from tempfile import TemporaryDirectory
from zipfile import BadZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.utils.exceptions import InvalidFileException

from preview_all_funds import (
    READY, preview_all, read_folder, read_refund_confirmations, write_preview,
)
from recalculate_general_copy import REPORTS, excel_session, recalculate
from result_paths import result_directory
from reconcile_general_balances import (
    CHECK_HEADER, continuity_issues, statement_records, write_reconciliation,
)
from read_sdo_pdf import find_pdftotext
from sdo_mvp import date, load_accounts
from write_all_funds_copy import BOOKS, read_approved, write_approved
from posting_matches import match_rows
from daily_books import CURRENT


SETTINGS_FIELDS = {
    "statements": "Папка з казначейськими виписками PDF",
    "accounts": "Довідник рахунків XLSX",
    "source": "Папка з вихідними книгами «Звіт 2027»",
    "results": "Папка для результатів",
}


def settings_path():
    return Path(os.environ.get("LOCALAPPDATA") or Path.home()) / "TreasuryStatementAutomation" / "settings.json"


def ask_path(prompt, default=""):
    hint = f" [Enter: {default}]" if default else ""
    return input(f"{prompt}{hint}: ").strip().strip('"') or default


def load_settings(path):
    try:
        settings = json.loads(path.read_text(encoding="utf-8"))
    except FileNotFoundError:
        return {}
    if not isinstance(settings, dict) or any(not isinstance(value, str) for value in settings.values()):
        raise ValueError("Налаштування шляхів мають некоректний формат.")
    return settings


def valid_settings_path(key, path):
    if key == "accounts":
        return path.is_file() and path.suffix.lower() == ".xlsx"
    return path.is_dir()


def ask_preview_path(key, settings):
    label = SETTINGS_FIELDS[key]
    value = ask_path(label, settings.get(key, ""))
    while value:
        path = Path(value).resolve()
        if valid_settings_path(key, path):
            if key != "statements" or any(
                entry.is_file() and entry.suffix.lower() == ".pdf" for entry in path.iterdir()
            ):
                return path
            print(f"У папці немає PDF: {path}")
        else:
            print(f"Недоступний шлях або неправильний тип: {path}")
        value = ask_path(f"{label}. Введіть виправлений шлях або натисніть Enter для скасування")
    return None


def store_accounts(source, settings_file):
    directory = settings_file.resolve().parent / "accounts"
    source = source.resolve()
    if source.parent == directory and source.is_file():
        return source
    directory.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=directory) as temporary:
        staged = Path(temporary) / "accounts.xlsx"
        shutil.copyfile(source, staged)
        if not load_accounts(staged):
            raise ValueError("У довіднику XLSX немає рахунків.")
        with staged.open("rb") as stream:
            version = file_digest(stream, "sha256").hexdigest()
        stored = directory / f"{version}.xlsx"
        if not stored.exists():
            staged.replace(stored)
    return stored


def configure_paths(path, settings):
    updated = dict(settings)
    for key, label in SETTINGS_FIELDS.items():
        value = ask_path(label, settings.get(key, ""))
        if not value:
            raise ValueError(f"Вкажіть шлях: {label}.")
        item = Path(value).resolve()
        if not valid_settings_path(key, item):
            raise ValueError(f"Перевірте шлях: {item}")
        updated[key] = str(item)
    if Path(updated["results"]).is_relative_to(updated["source"]):
        raise ValueError("Папка результатів має бути поза вихідною папкою.")

    updated["accounts"] = str(store_accounts(Path(updated["accounts"]), path))
    save_settings(path, updated)
    print(f"Шляхи збережено: {path}")


def save_settings(path, settings):
    path.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=path.parent) as temporary:
        staged = Path(temporary) / path.name
        staged.write_text(json.dumps(settings, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        staged.replace(path)


def account_alerts(accounts, history, operations, cutoff=None):
    groups = defaultdict(list)
    for account, days in history.items():
        if len(accounts.get(account, ())) != 1 and any(not cutoff or d <= cutoff for d in days):
            groups[account] = []
    for (day, account, _), versions in operations.items():
        if (not cutoff or day <= cutoff) and len(accounts.get(account, ())) != 1:
            groups[account].append({v[:2] for v in versions})
    for account, entries in sorted(groups.items()):
        reason = "Дубль у довіднику" if accounts.get(account) else "Невідомий власний рахунок"
        if any(len(v) != 1 for v in entries):
            totals = "Суперечливі суми у виписках, перевір PDF"
        else:
            amounts = [next(iter(v)) for v in entries]
            income = sum(c for d, c in amounts)
            expense = sum(d for d, c in amounts)
            totals = f"Надходження {income:.2f} грн, видатки {expense:.2f} грн".replace(".", ",")
        yield reason, account, len(entries), totals


def alert_text(alert):
    reason, account, count, totals = alert
    return f"{reason} · {account} · операцій {count} · {totals}"


def check_program_sheets(source, rows, *, annual=True):
    annual_paths = {item[0]: item[1] for item in REPORTS.values()}
    required = defaultdict(set)
    for _, program, path, *_ in rows:
        required[path].add(program)
        if annual:
            folder = path.parts[0]
            required[Path(folder) / annual_paths[folder]].add(program)
    missing = []
    for path, programs in required.items():
        if not (source / path).is_file():
            missing.append(f"{path} — немає книги для КПКВ {', '.join(sorted(programs))}")
            continue
        book = load_workbook(source / path, read_only=True, keep_links=False)
        try:
            absent = programs.difference(sheet.title for sheet in book.worksheets)
            if absent:
                missing.append(f"{path} — немає аркушів КПКВ {', '.join(sorted(absent))}")
        finally:
            book.close()
    if missing:
        raise ValueError("Запис не розпочато. Перевір комплект " + str(source) + "\n" +
                         "\n".join(missing))


def mark_existing(items, source):
    with ExitStack() as stack:
        books = {}

        def open_book(relative):
            if relative not in books:
                # Для службових коментарів потрібен звичайний режим openpyxl.
                book = load_workbook(source / relative, keep_links=False)
                stack.callback(book.close)
                books[relative] = book
            return books[relative]

        for i, (status, reason) in match_rows(items, BOOKS, open_book).items():
            items[i]["Статус"] = status
            items[i]["Причина"] = reason


def create_preview(folder, accounts, output, *, confirmations=None, source=None):
    mapping = load_accounts(accounts)
    rows = preview_all(mapping, read_folder(folder),
                       confirmed_refunds=confirmations)
    buffer = io.StringIO(newline="")
    write_preview(rows, buffer)
    buffer.seek(0)

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Перегляд"
    reader = csv.DictReader(buffer, delimiter=";")
    items = list(reader)
    if source is not None:
        mark_existing(items, source)
    elif any(item["Статус"] == READY and date(item["Дата за"]).year == 2027 for item in items):
        raise ValueError("Виберіть папку вихідних книг для перевірки ручних записів.")
    sheet.append(["", *reader.fieldnames])
    for item in items:
        sheet.append(["", *item.values()])
        for cell in sheet[sheet.max_row]:
            cell.data_type = "s"
    sheet["A1"] = "Погоджено"
    sheet.freeze_panes = "B2"
    sheet.auto_filter.ref = sheet.dimensions
    sheet.column_dimensions["A"].width = 15
    sheet.column_dimensions["K"].width = 32
    sheet.column_dimensions["L"].width = 78
    history = defaultdict(lambda: defaultdict(set))
    _, operations = statement_records(folder, history=history)
    alerts = list(account_alerts(mapping, history, operations))
    if alerts:
        warning = workbook.create_sheet("Перевірити рахунки")
        warning.sheet_properties.tabColor = "FF6600"
        warning.append(["Причина", "Власний IBAN", "Операцій", "Обороти за виписками"])
        for alert in alerts:
            warning.append(alert)
            print(alert_text(alert))
        for key, width in zip("ABCD", (33, 36, 14, 80)):
            warning.column_dimensions[key].width = width
        warning.freeze_panes = "A2"
    problems = list(continuity_issues(history, mapping))
    if problems:
        control = workbook.create_sheet("Контроль виписок")
        control.append(CHECK_HEADER)
        for warning in problems:
            control.append(warning)
        control.freeze_panes = "C2"
        control.auto_filter.ref = control.dimensions
        for key in "ABCDEFGH":
            control.column_dimensions[key].width = 23
        control.column_dimensions["B"].width = 42
        control.column_dimensions["I"].width = 96
        print(f"Перевірте аркуш «Контроль виписок». Попереджень — {len(problems)}")
    book_path = output / "Перегляд виписок.xlsx"
    workbook.save(book_path)
    workbook.close()
    return book_path


def export_approved_table(workbook_path, csv_path, *, batch=False, test_2026=False):
    workbook = load_workbook(workbook_path, read_only=True)
    try:
        rows = iter(workbook["Перегляд"].iter_rows())
        header = [cell.value for cell in next(rows, ())]
        if header.count("Погоджено") != 1:
            raise ValueError("У таблиці потрібна одна колонка «Погоджено».")
        approval_column = header.index("Погоджено")
        if test_2026:
            if header.count("Дата за") != 1:
                raise ValueError("Для тесту потрібна одна колонка «Дата за».")
            day_column = header.index("Дата за")
        if batch:
            if header.count("Статус") != 1:
                raise ValueError("Для пакета потрібна одна колонка «Статус».")
            status_column = header.index("Статус")
        with csv_path.open("x", encoding="utf-8-sig", newline="") as stream:
            writer = csv.writer(stream, delimiter=";")
            writer.writerow(header)
            for number, row in enumerate(rows, 2):
                values = [cell.value for cell in row]
                approval = str(values[approval_column] or "").strip().casefold()
                if batch:
                    ready = values[status_column] == READY
                    if ready and approval not in {"", "так", "виключити"}:
                        raise ValueError(
                            f"Рядок {number}: використайте позначку «Виключити» або залиште клітинку порожньою."
                        )
                    approval = "так" if ready and approval != "виключити" else ""
                    values[approval_column] = approval
                if approval == "так" and any(cell.data_type == "f" for cell in row):
                    raise ValueError(f"Рядок {number}: рядок до запису містить формулу.")
                if test_2026 and approval == "так":
                    value = values[day_column]
                    day = value.date() if isinstance(value, datetime) else date(str(value))
                    if day.year != 2026:
                        raise ValueError(f"Рядок {number}: тестовий режим приймає лише дати 2026 року.")
                    values[day_column] = day.replace(year=2027).strftime("%d.%m.%Y")
                writer.writerow(values)
    finally:
        workbook.close()


def run_write(settings, *, full_cycle=False, test_2026=False):
    with ExitStack() as stack:
        _run_write(settings, stack, full_cycle, test_2026)


def _run_write(settings, stack, full_cycle, test_2026):
    last_preview = settings.get("last_preview", "")
    if last_preview and not Path(last_preview).is_file():
        last_preview = ""
    if test_2026:
        table = ask_path("Шлях до погодженого контрольного XLSX")
    elif full_cycle:
        if not last_preview:
            raise ValueError("Спочатку створіть таблицю перегляду через пункт 1.")
        table = last_preview
    else:
        table = ask_path("Збережена таблиця «Перегляд виписок.xlsx»", last_preview)
    if not table:
        raise ValueError("Вкажіть шлях до таблиці перегляду.")
    table = Path(table).resolve()
    if test_2026:
        print(f"Погоджений перегляд: {table}")
    with TemporaryDirectory(prefix="sdo-approved-") as temporary:
        approved_csv = Path(temporary) / "approved.csv"
        export_approved_table(
            table, approved_csv, batch=full_cycle and not test_2026, test_2026=test_2026
        )
        approved = list(read_approved(approved_csv))
        count = len(approved)
        if not count:
            print("Пакет порожній." if full_cycle and not test_2026 else "Немає рядків із позначкою «так».")
            return

        if test_2026:
            for day, program, book, column, kekv, amount, _, _ in approved:
                print(f"{day:%d.%m.%Y} | КПКВ {program} | {book.name} | {kekv or column} | {amount:.2f} грн")
            print(f"Рядків у пакеті: {count}. Разом: {sum(row[5] for row in approved):.2f} грн.")
            source, results, folder, accounts_path = test_cycle_paths(settings, table)
        elif full_cycle:
            source, results, folder, accounts_path = full_cycle_paths(settings, table)
        else:
            source = ask_path(SETTINGS_FIELDS["source"], settings.get("source", ""))
            default_result = ""
            if settings.get("results"):
                stamp = datetime.now().strftime("%Y%m%d-%H%M%S-%f")
                default_result = str(Path(settings["results"]) / f"Запис-{stamp}")
            destination = ask_path("Шлях до нової папки для результатів", default_result)
            if not source or not destination:
                raise ValueError("Вкажіть обидва шляхи.")
            source, destination = Path(source).resolve(), Path(destination).resolve()
            if not source.is_dir() or not destination.parent.is_dir():
                raise ValueError("Папка джерела й батьківська папка результату мають існувати.")
            if destination.exists() or destination.is_relative_to(source):
                raise ValueError("Вкажіть нову папку результату поза вихідною папкою.")
        updated_folders = {row[2].parts[0] for row in approved}
        reports = [name for name, setup in REPORTS.items() if setup[0] in updated_folders]
        latest_date = max(row[0] for row in approved)
        if test_2026:
            cutoff = ask_cutoff(latest_date.replace(year=2026))
            reconcile_test = input(
                "База і всі операції до дати звірки підтверджені? Введіть «так» для звірки "
                "або натисніть Enter для запису й перерахунку: "
            ).strip().casefold() == "так"
            confirmation = (
                f"Записати тестові копії за 2027 рік і перерахувати? "
                f"Фактична дата виписки {cutoff:%d.%m.%Y}. Введіть «так»: "
            )
        elif full_cycle:
            print(f"Рядків у пакеті до запису: {count}. Форми: {', '.join(reports)}.")
            cutoff = ask_cutoff(latest_date)
            confirmation = (
                f"Записати, перерахувати й звірити на {cutoff:%d.%m.%Y}? "
                "Введіть «так», якщо книги після запису міститимуть усі операції до цієї дати "
                "включно й жодної пізнішої: "
            )
        else:
            confirmation = f"Записати {count} погоджених рядків? Введіть «так»: "
        if input(confirmation).strip().casefold() != "так":
            print("Запис скасовано.")
            return

        if full_cycle:
            def proceed(issues):
                return not issues or input(
                    "Є попередження щодо виписок. Продовжити з наявними даними? Введіть «так»: "
                ).strip().casefold() == "так"

            return execute_cycle(
                approved_csv, (source, results, folder, accounts_path), reports, cutoff,
                test=test_2026, reconcile=not test_2026 or reconcile_test,
                confirm=proceed, progress=None, open_result=True,
            )
        check_program_sheets(source, approved, annual=False)
        written = write_approved(approved_csv, source, destination)
        print(f"Записано рядків: {written}")
        print(f"Копії книг: {destination}")

    print(f"Форми з новими записами: {', '.join(reports)}")
    if not full_cycle and input("Перерахувати ці форми в Excel? Введіть «так»: ").strip().casefold() != "так":
        return

    if not full_cycle:
        excel = stack.enter_context(excel_session())
        output = result_directory(destination.parent, "calc-")
        print(f"Папка перерахунку: {output}")
    for report in reports:
        report_output = output / report
        try:
            recalculate(source, destination, report_output, report=report, session=excel)
        except Exception as error:
            raise RuntimeError(
                f"Перерахунок форми {report} зупинено: {error}. Записані копії: {destination}"
            ) from error
        print(f"Залишки {report}: {report_output / f'Залишки {report}.csv'}")

    stack.close()
    if input("Звірити залишки з виписками? Введіть «так»: ").strip().casefold() == "так":
        run_reconciliation(output, reports, latest_date, settings)


def execute_cycle(approved_csv, paths, reports, cutoff, *, test, reconcile,
                  confirm, progress, notify=print, open_result=False, on_output=None,
                  confirm_accounts=None):
    """Повний цикл для пункту 4 і вікна Windows."""
    source, results, folder, accounts_path = paths
    notify("Перевіряємо послідовність виписок…")
    history = defaultdict(lambda: defaultdict(set))
    accounts = load_accounts(accounts_path)
    balances, operations = statement_records(
        folder, include_operations=True, history=history
    )
    warnings = list(account_alerts(accounts, history, operations, cutoff))
    alerts = [alert_text(a) for a in warnings]
    if confirm_accounts is not None:
        with approved_csv.open(encoding="utf-8-sig", newline="") as stream:
            unresolved = {
                row.get("Власний IBAN") or "IBAN не вказано"
                for row in csv.DictReader(stream, delimiter=";")
                if row.get("Причина") == "Власний IBAN потребує перевірки"
                and date(row["Дата за"]) <= cutoff
            }
        for iban in sorted(unresolved.difference(a[1] for a in warnings)):
            alerts.append(f"{iban} · у вибраному перегляді рахунок залишився на ручній перевірці.")
    for line in alerts:
        notify(line)
    if alerts and confirm_accounts is not None and not confirm_accounts(alerts):
        notify("Оновлення скасовано. Перевір довідник і сформуй новий перегляд.")
        return None
    check_program_sheets(source, read_approved(approved_csv))
    issues = list(continuity_issues(history, accounts, cutoff))
    for row in issues:
        change = f" ({row[7]:+.2f} грн)" if row[7] is not None else ""
        notify(f"КПКВ {row[0]} · {row[1]} · {row[2]} · {row[-1]}{change}")
    if not confirm(issues):
        notify("Запис скасовано.")
        return None

    notify("Підключаємо Excel…")
    with excel_session() as excel:
        prefix = "Тест-" if test else "Запуск-"
        output = result_directory(results, f"{prefix}{cutoff:%Y%m%d}-")
        if on_output:
            on_output(output)
        notify(f"Папка запуску — {output}")
        destination = output / "Рознесення"
        try:
            if issues:
                with (output / "Контроль виписок.csv").open(
                    "x", encoding="utf-8-sig", newline=""
                ) as stream:
                    writer = csv.writer(stream, delimiter=";")
                    writer.writerow(CHECK_HEADER)
                    writer.writerows(issues)
            written = write_approved(approved_csv, source, destination)
            notify(f"Записано рядків — {written}")
            for report in reports:
                notify(f"Готуємо копії {report}…")
                recalculate(source, destination, output / report, report=report,
                            session=excel, progress=progress)
        except Exception as error:
            raise RuntimeError(f"{error}\nПапка запуску — {output}") from error
    if reconcile:
        notify("Звіряємо залишки…")
        try:
            save_reconciliation(output, reports, cutoff, accounts, balances, operations,
                                open_result=open_result)
        except Exception as error:
            raise RuntimeError(f"Звірку зупинено. {error}\nКниги збережено у {output}") from error
    else:
        notify("Абсолютну звірку пропущено. Перевірте зміну залишку від тестових записів.")
    return output


def test_cycle_paths(settings, table):
    source = ask_path("Окрема тестова копія папки «Звіт 2027»")
    results = ask_path(SETTINGS_FIELDS["results"], settings.get("results", ""))
    folder = ask_path(SETTINGS_FIELDS["statements"], settings.get("preview_statements", ""))
    accounts = ask_path(SETTINGS_FIELDS["accounts"], settings.get("preview_accounts", ""))
    return full_cycle_paths({
        "source": source,
        "results": results,
        "preview_statements": folder,
        "preview_accounts": accounts,
    }, table)


def full_cycle_paths(settings, table):
    if not all(settings.get(key) for key in ("source", "results")):
        raise ValueError("Збережіть папки вихідних книг і результатів через пункт 3.")
    if not all(settings.get(key) for key in ("preview_statements", "preview_accounts")):
        raise ValueError("Створіть перегляд через пункт 1, щоб зберегти джерела для звірки.")
    paths = {
        key: Path(settings[f"preview_{key}" if key in {"statements", "accounts"} else key]).resolve()
        for key in SETTINGS_FIELDS
    }
    print(f"Таблиця перегляду: {table}")
    for key, label in SETTINGS_FIELDS.items():
        path = paths[key]
        print(f"{label}: {path}")
        if not valid_settings_path(key, path):
            if key in {"statements", "accounts"}:
                raise ValueError(f"Джерело перегляду недоступне: {path}. Створіть новий перегляд через пункт 1.")
            raise ValueError(f"Шлях недоступний: {path}. Оновіть його через пункт 3.")
    if paths["results"].is_relative_to(paths["source"]):
        raise ValueError("Папка результатів має бути поза вихідною папкою. Оновіть її через пункт 3.")
    if find_pdftotext() is None:
        raise ValueError("Для звірки перевірте TREASURY_POPPLER або pdftotext у PATH.")
    return paths["source"], paths["results"], paths["statements"], paths["accounts"]


def ask_reconciliation_inputs(latest_approved_date, settings):
    if find_pdftotext() is None:
        raise ValueError("Для звірки перевірте TREASURY_POPPLER або pdftotext у PATH.")
    folder = ask_path(SETTINGS_FIELDS["statements"], settings.get("statements", ""))
    accounts_path = ask_path(SETTINGS_FIELDS["accounts"], settings.get("accounts", ""))
    if not folder or not accounts_path:
        raise ValueError("Вкажіть папку з виписками й файл довідника.")
    return Path(folder), Path(accounts_path), ask_cutoff(latest_approved_date)


def ask_cutoff(latest_approved_date):
    cutoff = date(input("Дата, станом на яку підготовлено книги (ДД.ММ.РРРР): ").strip())
    if cutoff.year != latest_approved_date.year or cutoff < latest_approved_date:
        raise ValueError(f"Дата звірки має бути в тому самому році й не раніше {latest_approved_date:%d.%m.%Y}.")
    return cutoff


def run_reconciliation(output, reports, latest_approved_date, settings):
    folder, accounts_path, cutoff = ask_reconciliation_inputs(latest_approved_date, settings)
    if input(
        "Книги містять усі операції до цієї дати включно й жодної пізнішої? Введіть «так»: "
    ).strip().casefold() != "так":
        print("Звірку скасовано.")
        return

    data = read_reconciliation_inputs(folder, accounts_path, reports)
    save_reconciliation(output, reports, cutoff, *data)


def read_reconciliation_inputs(folder, accounts_path, reports):
    accounts = load_accounts(accounts_path)
    balances, operations = statement_records(folder, include_operations=("2м" in reports))
    return accounts, balances, operations


def save_reconciliation(output, reports, cutoff, accounts, balances, operations, *, open_result=False):
    results = []
    for report in reports:
        report_output = output / report
        balances_csv = report_output / f"Залишки {report}.csv"
        result = report_output / f"Звірка {report}.csv"
        write_reconciliation(balances_csv, accounts, balances, operations, cutoff, result, report=report)
        print(f"Звірка {report}: {result}")
        results.append(result)
    if open_result:
        try:
            os.startfile(results[0] if len(results) == 1 else output)
        except OSError as error:
            print(f"Звірку збережено. Відкрийте результат вручну. {error}")


def preview_directory(settings):
    value = settings.get("results")
    if not value or not Path(value).is_dir():
        raise ValueError("Виберіть доступну папку результатів у вікні або через пункт 3.")
    results = Path(value).resolve()
    if settings.get("source") and results.is_relative_to(Path(settings["source"]).resolve()):
        raise ValueError("Папка результатів має бути поза папкою вихідних книг.")
    return results


def prepare_preview(folder, accounts, settings, settings_file, *, confirmations=None):
    results = preview_directory(settings)
    accounts = store_accounts(accounts, settings_file)
    output = result_directory(results, "sdo-preview-")
    source = results / CURRENT
    if not source.is_dir():
        source = Path(settings["source"]) if settings.get("source") else None
    path = create_preview(folder, accounts, output, confirmations=confirmations, source=source)
    save_settings(settings_file, {
        **settings,
        "accounts": str(accounts),
        "last_preview": str(path.resolve()),
        "preview_statements": str(folder),
        "preview_accounts": str(accounts),
    })
    return path


def run_preview(settings, settings_file):
    if find_pdftotext() is None:
        raise ValueError("Windows не знаходить pdftotext. Перевірте TREASURY_POPPLER або PATH.")
    folder = ask_preview_path("statements", settings)
    if folder is None:
        print("Перегляд скасовано.")
        return
    saved_accounts = settings.get("accounts")
    accounts = Path(saved_accounts) if saved_accounts else None
    if accounts is None or not valid_settings_path("accounts", accounts):
        accounts = ask_preview_path("accounts", settings)
    if accounts is None:
        print("Перегляд скасовано.")
        return
    if not settings.get("results") or not Path(settings["results"]).is_dir():
        results = ask_preview_path("results", settings)
        if results is None:
            print("Перегляд скасовано.")
            return
        settings = {**settings, "results": str(results)}
    refunds = ask_path("CSV підтверджених повернень або Enter, щоб пропустити")
    confirmations = read_refund_confirmations(Path(refunds)) if refunds else None
    path = prepare_preview(folder, accounts, settings, settings_file, confirmations=confirmations)
    print(f"Таблиця перегляду: {path}")
    try:
        os.startfile(path)
    except OSError as error:
        raise OSError(f"Відкрийте збережену таблицю вручну. {error}") from error


def main():
    try:
        print("1. Переглянути виписки")
        print("2. Записати погоджені")
        print("3. Налаштувати шляхи")
        print("4. Записати, перерахувати й звірити")
        mode = input("Оберіть 1, 2, 3 або 4: ").strip()
        path = settings_path()
        settings = load_settings(path)
        if mode == "1":
            run_preview(settings, path)
        elif mode in {"2", "4"}:
            test_2026 = False
            if mode == "4":
                choice = input("Enter — робочий запуск 2027, Т — тест виписок 2026: ").strip().casefold()
                if choice not in {"", "т", "t"}:
                    raise ValueError("Натисніть Enter для робочого запуску або введіть «Т» для тесту.")
                test_2026 = bool(choice)
            run_write(settings, full_cycle=(mode == "4"), test_2026=test_2026)
            input("Натисніть Enter, щоб закрити вікно.")
        elif mode == "3":
            configure_paths(path, settings)
            input("Натисніть Enter, щоб закрити вікно.")
        else:
            raise ValueError("Потрібно обрати 1, 2, 3 або 4.")
    except (OSError, ValueError, KeyError, csv.Error, EOFError,
            InvalidFileException, BadZipFile, RuntimeError, CalledProcessError) as error:
        print(f"Операцію зупинено: {error}")
        return 1
    return 0


if __name__ == "__main__":
    from console_display import prepare_console

    prepare_console()
    raise SystemExit(main())
