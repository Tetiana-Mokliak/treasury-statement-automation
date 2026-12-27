import argparse
from pathlib import Path
from zipfile import ZipFile
from io import BytesIO
from datetime import datetime
from decimal import Decimal
import re
import openpyxl
import xlrd

parser = argparse.ArgumentParser(description="Підготовка локальних тестових копій 4-1м")
parser.add_argument("account", help="Власний IBAN")
parser.add_argument("payer", help="Транзитний IBAN платника")
parser.add_argument("--root", type=Path, default=Path(__file__).resolve().parents[1],
                    help="Каталог із підпапками attachments і work")
args = parser.parse_args()
base = args.root.resolve()
root = base / "attachments"
work = base / "work"
def archive(name):
    return ZipFile(next(root.glob(f'*/{name}')))

def cents(value):
    return int(Decimal(str(value).replace(' ', '').replace(',', '.')).quantize(Decimal('.01')) * 100)

with archive('Звіт 4-1.zip') as original:
    form = xlrd.open_workbook(file_contents=original.read('Звіт 4-1/4-1 за 2026.xls'))
    source = form.sheet_by_name('110205')

account = args.account
days = []
for tag in ('104947', '104526'):
    content = next(work.glob(f'*{tag}.txt')).read_text(encoding="utf-8-sig")
    section = next(s for s in content.split('ВИПИСКА З РАХУНКА')[1:]
                   if re.search(r'^Рахунок:\s*' + account, s, re.M))
    rows = re.findall(r'^\s*[0-9]+\s+([0-9]+C)\s+(UA[0-9]{27})[^\f]*?\d{2}\.\d{2}\.\d{4}[ \t]+0,00\s{2,}([0-9]{1,3}(?: [0-9]{3})*,[0-9]{2})\s*$', section, re.M)
    operations = {op: cents(credit) for op, iban, credit in rows if iban == args.payer}
    assert len(operations) == len(rows)
    days.append(sum(operations.values()))
assert all(days)
receipts = cents(source.cell_value(24, 9))
opening = cents(source.cell_value(23, 4))
expense = cents(source.cell_value(29, 10))
closing = cents(source.cell_value(23, 16))
assert opening + receipts - expense == closing
baseline = receipts - sum(days)

with archive('Звіт 2027.zip') as template:
    books = {}
    for title in ('Надходження СФ', 'Касові видатки СФ'):
        path = Path(f'Звіт 2027/Звіт 4-1/{title}/{title} (11).xlsx')
        book = openpyxl.load_workbook(BytesIO(template.read(path.as_posix())))
        sh = book['1011080']
        row = 3 if title == 'Надходження СФ' else 4
        sh.cell(row, 1, datetime(2027, 11, 1))
        sh.cell(row, 2, 'Тестові накопичені суми до обох виписок')
        if row == 3:
            sh['C3'] = baseline / 100
        else:
            values = {str(source.cell_value(i,1)).removesuffix('.0'): cents(source.cell_value(i,10))
                      for i in range(30, source.nrows) if isinstance(source.cell_value(i,10), float)}
            total = 0
            for c in sh[2]:
                v = values.get(str(c.value),0)
                if v and sh.cell(row,c.column).data_type != 'f':
                    assert sh.cell(row,c.column).value is None
                    sh.cell(row,c.column,v / 100)
                    total += v
            assert total == expense
        books[path] = book
    annual = Path('Звіт 2027/Звіт 4-1/4-1 за 2027.xlsx')
    book = openpyxl.load_workbook(BytesIO(template.read(annual.as_posix())))
    assert book['1011080']['E24'].data_type != 'f'
    book['1011080']['E24'] = opening / 100
    books[annual] = book

def save(label):
    for path, book in books.items():
        target = work / label / path
        target.parent.mkdir(parents=True, exist_ok=True)
        book.save(target)

save('Тест 4-1 до імпорту')
sheet = next(book['1011080'] for p, book in books.items() if p.name.startswith('Надходження'))
for row, date, daily in zip((4,5),(25,26),days):
    sheet.cell(row, 1, datetime(2027,11,date))
    sheet.cell(row, 2, 'Тест · плата за навчання за день')
    sheet.cell(row, 3, daily / 100)
save('Тест 4-1 після імпорту')
computed = opening + cents(sheet['C3'].value) - expense
assert computed == closing - sum(days)
for day, row, expected in [(25,4,closing - days[1]),(26,5,closing)]:
    computed += cents(sheet.cell(row,3).value)
    assert computed == expected
    print(day, computed / 100)
