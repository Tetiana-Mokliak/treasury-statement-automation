"""Зібрати й перерахувати копію форми 2м, 4-1м або 4-2м у настільному Excel для Windows."""

import argparse
import csv
import ntpath
import re
from contextlib import contextmanager, nullcontext
from pathlib import Path
from shutil import copy2
from time import monotonic, sleep
from urllib.parse import unquote
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from result_paths import staging_directory

FORM = "Звіт 2м"
ANNUAL = Path("Форма 2м за 2027 рік.xlsx")
ESTIMATE = Path("Кошторис", "Кошторис за рік.xlsx")
BRANCHES = ("Надходження", "Касові видатки")
SPECIAL_FORM = "Звіт 4-2"
SPECIAL_ANNUAL = Path("4-2 за 2027.xlsx")
SPECIAL_ESTIMATE = Path("Кошторис ІД", "Кошторис ІД.xlsx")
SPECIAL_BRANCHES = ("Надходження ІД", "Касові видатки ІД")
REPORTS = {
    "2м": (FORM, ANNUAL, ESTIMATE, BRANCHES, "I8"),
    "4-1м": (
        "Звіт 4-1",
        Path("4-1 за 2027.xlsx"),
        Path("Кошторис СФ", "Кошторис СФ.xlsx"),
        ("Надходження СФ", "Касові видатки СФ"),
        "O24",
    ),
    "4-2м": (SPECIAL_FORM, SPECIAL_ANNUAL, SPECIAL_ESTIMATE, SPECIAL_BRANCHES, "O23"),
}
EXCEL_LINK = 1
RELATIONSHIP_ID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"


def monthly_book(branch, month):
    return Path(branch, f"{branch} ({month:02d}).xlsx")


def calculation_order(annual=ANNUAL, estimate=ESTIMATE, branches=BRANCHES):
    yield estimate, ()
    for month in range(1, 13):
        for branch in branches:
            previous = (monthly_book(branch, month - 1),) if month > 1 else ()
            yield monthly_book(branch, month), previous
    yield annual, (estimate, *(monthly_book(branch, 12) for branch in branches))


def repair_copy_links(path, dependencies):
    """Відновити однозначно визначений зв’язок усередині копії XLSX."""
    expected = {item.name.casefold() for item in dependencies}
    with staging_directory(path.parent) as temp:
        staged = Path(temp) / path.name
        with ZipFile(path) as archive:
            changes = {}
            resolved = []
            for member in archive.namelist():
                part = Path(member)
                if part.parent.as_posix() != "xl/externalLinks" or part.suffix != ".xml":
                    continue
                book = ET.fromstring(archive.read(member)).find("{*}externalBook")
                if book is None:
                    continue
                link_id = book.get(RELATIONSHIP_ID)
                relationships = f"xl/externalLinks/_rels/{part.name}.rels"
                if relationships not in archive.namelist():
                    raise ValueError(f"{path.name}: відсутній файл зовнішнього зв’язку.")
                root = ET.fromstring(archive.read(relationships))
                records = root.findall("{*}Relationship")
                matching = [record for record in records if record.get("Id") == link_id]
                if link_id and len(matching) == 1:
                    resolved.append(ntpath.basename(unquote(matching[0].get("Target", ""))).casefold())
                    continue
                if not link_id or len(records) != 1 or matching:
                    raise ValueError(f"{path.name}: неможливо однозначно відновити зовнішній зв’язок.")
                record = records[0]
                target = ntpath.basename(unquote(record.get("Target", "")))
                if (record.get("TargetMode") != "External"
                        or not record.get("Type", "").endswith("/externalLinkPath")
                        or target.casefold() not in expected):
                    raise ValueError(f"{path.name}: неочікувана ціль зовнішнього зв’язку: {target}.")

                resolved.append(target.casefold())
                record.set("Id", link_id)
                changes[relationships] = ET.tostring(root, encoding="utf-8", xml_declaration=True)

            if not changes:
                return
            if len(resolved) != len(expected) or set(resolved) != expected:
                raise ValueError(f"{path.name}: залежності після відновлення неоднозначні.")
            with ZipFile(staged, "w") as output:
                for entry in archive.infolist():
                    data = changes.get(entry.filename)
                    output.writestr(entry, archive.read(entry) if data is None else data)
        staged.replace(path)


def prepare_copy(source, updated, destination, order, *, form=FORM, branches=BRANCHES):
    inputs = {}
    replacements = 0
    for relative, _ in order:
        path = source / form / relative
        replacement = updated / form / relative
        if relative.parts[0] in branches and replacement.exists():
            path = replacement
            replacements += 1
        if not path.is_file():
            raise FileNotFoundError(f"Бракує книги: {path}")
        inputs[relative] = path
    if not replacements:
        raise ValueError(f"У папці рознесення немає оновлених місячних книг для «{form}».")

    destination.mkdir()
    (destination / "ПЕРЕРАХУНОК НЕ ЗАВЕРШЕНО.txt").touch()
    for relative, dependencies in order:
        target = destination / form / relative
        target.parent.mkdir(parents=True, exist_ok=True)
        try:
            copy2(inputs[relative], target)
            repair_copy_links(target, dependencies)
        except Exception as error:
            raise RuntimeError(f"{relative} — підготовка копії. {error}") from error


def rebind_links(book, directory, dependencies):
    links = book.LinkSources(EXCEL_LINK) or ()
    if isinstance(links, str):
        links = (links,)
    targets = {path.name.casefold(): directory / path for path in dependencies}
    names = [ntpath.basename(unquote(link)).casefold() for link in links]
    if len(names) != len(targets) or set(names) != set(targets):
        raise ValueError(f"{book.Name}: зовнішні зв’язки відрізняються від очікуваних: {links}")
    for link, name in zip(links, names):
        target = str(targets[name])
        if ntpath.normcase(ntpath.normpath(link)) != ntpath.normcase(target):
            book.ChangeLink(link, target, EXCEL_LINK)
    if targets:
        rebound = book.LinkSources(EXCEL_LINK)
        book.UpdateLink(rebound, EXCEL_LINK)


def read_balances(book, balance_cell="I8"):
    balances = []
    for sheet in book.Worksheets:
        if not re.fullmatch(r"[0-9]{7}", sheet.Name):
            continue
        cell = sheet.Range(balance_cell)
        if not cell.HasFormula or not sheet.Evaluate(f"ISNUMBER({balance_cell})"):
            raise ValueError(f"КПКВ {sheet.Name}: {balance_cell} не містить числового результату формули.")
        balances.append((sheet.Name, f"{cell.Value2:.2f}"))
    if not balances:
        raise ValueError("У річній формі немає аркушів із кодами КПКВ.")
    return balances


@contextmanager
def excel_session():
    try:
        from win32com.client import DispatchEx
    except ImportError as error:
        raise RuntimeError(
            "Не вдалося завантажити pywin32. Перевірте залежності з requirements.txt."
        ) from error
    try:
        excel = DispatchEx("Excel.Application")
    except Exception as error:
        code = getattr(error, "hresult", 0) or 0
        hint = ("Windows не надала сеанс. Запустіть програму зі свого робочого столу."
                if code & 0xFFFFFFFF == 0x80070520
                else "Перевірте, чи відкривається настільний Excel у вашому сеансі Windows.")
        raise RuntimeError(f"Не вдалося запустити Excel через COM. {hint} {error}") from error
    try:
        try:
            excel.DisplayAlerts = False
            excel.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
            version = excel.Version
        except Exception as error:
            raise RuntimeError(f"Не вдалося налаштувати Excel. {error}") from error
        print(f"Excel {version} готовий до перерахунку.", flush=True)
        yield excel
    finally:
        try:
            excel.Quit()
        except Exception as error:
            print(f"Не вдалося закрити окремий сеанс Excel. {error}", flush=True)


def wait_for_calculation(excel, timeout=120):
    deadline = monotonic() + timeout
    while excel.CalculationState != 0:  # xlDone
        if monotonic() >= deadline:
            raise TimeoutError(f"Excel не завершив обчислення за {timeout} с.")
        sleep(0.2)


def recalculate(source, updated, destination, *, report="2м", session=None, progress=None):
    form, annual, estimate, branches, balance_cell = REPORTS[report]
    order = list(calculation_order(annual, estimate, branches))
    source, updated, destination = (path.resolve() for path in (source, updated, destination))
    if any(destination.is_relative_to(root) for root in (source, updated)):
        raise ValueError("Папка результату має бути поза папками вхідних книг.")

    with (excel_session() if session is None else nullcontext(session)) as excel:
        prepare_copy(source, updated, destination, order, form=form, branches=branches)
        directory = destination / form
        for index, (relative, dependencies) in enumerate(order, 1):
            message = f"{report} [{index}/{len(order)}] {relative}"
            if progress:
                progress(index, len(order), message)
            else:
                print(message, flush=True)
            stage = "відкриття копії"
            try:
                book = excel.Workbooks.Open(str(directory / relative), UpdateLinks=0)
                try:
                    if book.ReadOnly:
                        raise ValueError("Excel відкрив копію лише для читання.")
                    stage = "оновлення зв’язків"
                    rebind_links(book, directory, dependencies)
                    stage = "перерахунок"
                    excel.CalculateFullRebuild()
                    wait_for_calculation(excel)
                    if relative == annual:
                        stage = f"читання залишків у {balance_cell}"
                        balances = read_balances(book, balance_cell)
                    stage = "збереження"
                    book.Save()
                    if not book.Saved:
                        raise RuntimeError("Excel не підтвердив збереження копії.")
                    stage = "закриття"
                finally:
                    book.Close(SaveChanges=False)
            except Exception as error:
                raise RuntimeError(f"{report} — {relative} — {stage}. {error}") from error

    with (destination / f"Залишки {report}.csv").open("w", newline="", encoding="utf-8-sig") as stream:
        writer = csv.writer(stream, delimiter=";")
        writer.writerow(("КПКВ", f"Залишок у {balance_cell}"))
        writer.writerows(balances)
    (destination / "ПЕРЕРАХУНОК НЕ ЗАВЕРШЕНО.txt").unlink()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path, help="Корінь повної копії «Звіт 2027»")
    parser.add_argument("updated", type=Path, help="Папка результатів спільного запису")
    parser.add_argument("destination", type=Path, help="Нова папка для перерахованих книг і CSV")
    parser.add_argument("--form", choices=REPORTS, default="2м", help="Форма для перерахунку")
    args = parser.parse_args()
    try:
        recalculate(args.source, args.updated, args.destination, report=args.form)
    except Exception as error:
        parser.exit(1, f"Перерахунок зупинено: {error}\n")
    output = args.destination / f"Залишки {args.form}.csv"
    print(output)


if __name__ == "__main__":
    main()
