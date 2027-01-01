"""Два дні синтетичного запису без запуску Excel і реальних виписок."""

import csv
import sys
import unittest
from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
from zipfile import ZipFile
from xml.etree import ElementTree as ET

from openpyxl import Workbook, load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
import daily_books as daily
from write_all_funds_copy import write_approved


@unittest.skipUnless(sys.platform == "win32", "Блокування робочого комплекту Windows")
class DailyTests(unittest.TestCase):
    def setUp(self):
        temporary = TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.home = Path(temporary.name)
        self.source = self.home / "Вихідні книги"
        self.results = self.home / "Результати"
        self.results.mkdir()
        self.current = self.results / daily.CURRENT
        self.rel = Path("Звіт 4-1/Надходження СФ/Надходження СФ (01).xlsx")
        self.approved = self.home / "Таблиця.csv"
        target = self.source / self.rel
        target.parent.mkdir(parents=True)
        book = Workbook()
        sheet = book.active
        sheet.title = "1234567"
        sheet["A1"], sheet["C1"] = "Дата", "Послуги за основною діяльністю"
        sheet["E1"], sheet["A44"] = "Оренда майна", "Разом за місяць"
        for row in range(3, 7):
            sheet[f"H{row}"] = f"=SUM(C{row}:G{row})"
        book.save(target)
        self.original = target.read_bytes()
        self.fail = False
        self.status = "Збігається"

    def simulate_excel(self, approved, paths, reports, cutoff, **kwargs):
        source, working, _, _ = paths
        out = working / "Запуск"
        out.mkdir()
        write_approved(approved, source, out / "4-1м")
        if self.fail:
            raise RuntimeError("Збій перерахунку")
        for kind in ("Залишки", "Звірка"):
            (out / "4-1м" / f"{kind} 4-1м.csv").write_text(
                f"КПКВ;Статус;Форма мінус виписка\n1234567;{self.status};0.00\n",
                encoding="utf-8")
        return out

    def post(self, day, accept=False):
        with self.approved.open("w", encoding="utf-8-sig", newline="") as stream:
            writer = csv.writer(stream, delimiter=";")
            writer.writerow("Дата за;Форма;КПКВ;Книга;Колонка;КЕКВ;Сума;Тип операції;Зміст;Статус;Погоджено".split(";"))
            writer.writerow([f"{day:02d}.01.2027", "4-1м", "1234567", self.rel.name, "C",
                             "", str(day * 10), "", "Навчання", "До рознесення", "так"])
        paths = self.source, self.results, self.home, self.home
        with patch.object(daily, "calculation_order", return_value=[(Path(*self.rel.parts[1:]), ())]):
            return daily.daily_cycle(
                self.simulate_excel, self.approved, paths, ["4-1м"], date(2027, 1, day),
                confirm=lambda _: True, decide=lambda _: accept, progress=None, notify=lambda _: None)

    def test_accumulate_and_duplicate(self):
        self.post(5)
        first = (self.current / self.rel).read_bytes()
        self.post(6)
        with ZipFile(self.results / daily.BACKUP) as archive:
            self.assertEqual(archive.read(self.rel.as_posix()), first)
        with self.assertRaisesRegex(ValueError, "вже знайдено"):
            self.post(6)
        book = load_workbook(self.current / self.rel)
        self.assertEqual([book.active[f"C{i}"].value for i in (3, 4, 5)], [50, 60, None])
        book.close()
        self.assertEqual((self.source / self.rel).read_bytes(), self.original)
        self.assertEqual([p for p in self.results.iterdir() if p.is_dir()], [self.current])

    def test_error_cancel_recover(self):
        self.post(5)
        first = (self.current / self.rel).read_bytes()
        self.fail = True
        with self.assertRaisesRegex(RuntimeError, "Збій"):
            self.post(6)
        self.assertEqual((self.current / self.rel).read_bytes(), first)
        self.fail = False
        self.status = "Розбіжність"
        self.assertIsNone(self.post(6))
        self.assertEqual((self.current / self.rel).read_bytes(), first)
        self.current.rename(self.results / daily.PREVIOUS)
        self.assertIsNone(self.post(6))
        self.assertEqual((self.current / self.rel).read_bytes(), first)

    def test_busy_and_earlier_date(self):
        self.post(6)
        with daily.exclusive(self.results), self.assertRaises(RuntimeError):
            self.post(7)
        with self.assertRaises(ValueError):
            self.post(5)

    def test_links_after_move(self):
        source = self.home / "Надходження (02).xlsx"
        dependency = Path("Надходження (01).xlsx")
        target = self.home / "copy.xlsx"
        part = "xl/externalLinks/_rels/externalLink1.xml.rels"
        records = ET.Element("Relationships")
        for i, link in enumerate(("Надходження%20(01).xlsx", (self.home / dependency).as_uri())):
            ET.SubElement(records, "Relationship", Id=f"rId{i+1}", TargetMode="External", Target=link)
        with ZipFile(source, "w") as saved:
            saved.writestr(part, ET.tostring(records))
            saved.writestr("xl/externalLinks/externalLink1.xml", b"cache")
        daily.copy_calculated(source, target, self.current, [dependency], Path(source.name))
        with ZipFile(target) as result:
            first, second = ET.fromstring(result.read(part))
            self.assertEqual(first.get("Target"), "Надходження%20(01).xlsx")
            self.assertEqual(second.get("Target"), (self.current / dependency).as_uri())
            self.assertEqual(result.read("xl/externalLinks/externalLink1.xml"), b"cache")
