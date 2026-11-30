"""Зібрати й перерахувати копію форми 2м у настільному Excel для Windows."""

import argparse
import csv
import ntpath
import re
from pathlib import Path
from shutil import copy2
from tempfile import TemporaryDirectory
from urllib.parse import unquote
from xml.etree import ElementTree as ET
from zipfile import ZipFile

FORM = "Звіт 2м"
ANNUAL = Path("Форма 2м за 2027 рік.xlsx")
ESTIMATE = Path("Кошторис", "Кошторис за рік.xlsx")
BRANCHES = ("Надходження", "Касові видатки")
EXCEL_LINK = 1
RELATIONSHIP_ID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"


def monthly_book(branch, month):
    return Path(branch, f"{branch} ({month:02d}).xlsx")


def calculation_order():
    yield ESTIMATE, ()
    for month in range(1, 13):
        for branch in BRANCHES:
            previous = (monthly_book(branch, month - 1),) if month > 1 else ()
            yield monthly_book(branch, month), previous
    yield ANNUAL, (ESTIMATE, *(monthly_book(branch, 12) for branch in BRANCHES))


def repair_copy_links(path, previous_month):
    """Відновити однозначно визначений зв’язок усередині копії XLSX."""
    with TemporaryDirectory(dir=path.parent) as temp:
        staged = Path(temp) / path.name
        with ZipFile(path) as archive:
            changes = {}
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
                if link_id and any(record.get("Id") == link_id for record in records):
                    continue
                if not link_id or previous_month is None or len(records) != 1:
                    raise ValueError(f"{path.name}: неможливо однозначно відновити зовнішній зв’язок.")
                record = records[0]
                target = ntpath.basename(unquote(record.get("Target", "")))
                if (record.get("TargetMode") != "External"
                        or not record.get("Type", "").endswith("/externalLinkPath")
                        or target.casefold() != previous_month.name.casefold()):
                    raise ValueError(f"{path.name}: зв’язок не веде до книги {previous_month.name}.")

                record.set("Id", link_id)
                changes[relationships] = ET.tostring(root, encoding="utf-8", xml_declaration=True)

            if not changes:
                return
            with ZipFile(staged, "w") as output:
                for entry in archive.infolist():
                    data = changes.get(entry.filename)
                    output.writestr(entry, archive.read(entry) if data is None else data)
        staged.replace(path)


def prepare_copy(source, updated, destination, order):
    inputs = {}
    replacements = 0
    for relative, _ in order:
        path = source / FORM / relative
        replacement = updated / FORM / relative
        if relative.parts[0] in BRANCHES and replacement.exists():
            path = replacement
            replacements += 1
        if not path.is_file():
            raise FileNotFoundError(f"Бракує книги: {path}")
        inputs[relative] = path
    if not replacements:
        raise ValueError("У папці рознесення немає оновлених місячних книг 2м.")

    destination.mkdir()
    (destination / "ПЕРЕРАХУНОК НЕ ЗАВЕРШЕНО.txt").touch()
    for relative, dependencies in order:
        target = destination / FORM / relative
        target.parent.mkdir(parents=True, exist_ok=True)
        copy2(inputs[relative], target)
        previous_month = dependencies[0] if relative.parts[0] in BRANCHES and dependencies else None
        repair_copy_links(target, previous_month)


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


def read_balances(book):
    balances = []
    for sheet in book.Worksheets:
        if not re.fullmatch(r"[0-9]{7}", sheet.Name):
            continue
        cell = sheet.Range("I8")
        if not cell.HasFormula or not sheet.Evaluate("ISNUMBER(I8)"):
            raise ValueError(f"КПКВ {sheet.Name}: I8 не містить числового результату формули.")
        balances.append((sheet.Name, f"{cell.Value2:.2f}"))
    if not balances:
        raise ValueError("У формі 2м немає аркушів із кодами КПКВ.")
    return balances


def recalculate(source, updated, destination):
    from win32com.client import DispatchEx

    order = list(calculation_order())
    source, updated, destination = (path.resolve() for path in (source, updated, destination))
    if any(destination.is_relative_to(root) for root in (source, updated)):
        raise ValueError("Папка результату має бути поза папками вхідних книг.")

    excel = DispatchEx("Excel.Application")
    try:
        excel.DisplayAlerts = False
        excel.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
        prepare_copy(source, updated, destination, order)
        directory = destination / FORM
        for relative, dependencies in order:
            book = excel.Workbooks.Open(str(directory / relative), UpdateLinks=0)
            try:
                if book.ReadOnly:
                    raise ValueError(f"{relative}: Excel відкрив копію лише для читання.")
                rebind_links(book, directory, dependencies)
                excel.CalculateFullRebuild()
                if relative == ANNUAL:
                    balances = read_balances(book)
                book.Save()
            finally:
                book.Close(SaveChanges=False)
    finally:
        excel.Quit()

    with (destination / "Залишки 2м.csv").open("w", newline="", encoding="utf-8-sig") as stream:
        writer = csv.writer(stream, delimiter=";")
        writer.writerow(("КПКВ", "Залишок у I8"))
        writer.writerows(balances)
    (destination / "ПЕРЕРАХУНОК НЕ ЗАВЕРШЕНО.txt").unlink()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path, help="Корінь повної копії «Звіт 2027»")
    parser.add_argument("updated", type=Path, help="Папка результатів спільного запису")
    parser.add_argument("destination", type=Path, help="Нова папка для перерахованих книг і CSV")
    args = parser.parse_args()
    try:
        recalculate(args.source, args.updated, args.destination)
    except Exception as error:
        parser.exit(1, f"Перерахунок зупинено: {error}\n")
    print(f"{args.destination / 'Залишки 2м.csv'}")


if __name__ == "__main__":
    main()
