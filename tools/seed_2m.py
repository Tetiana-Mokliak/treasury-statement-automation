import argparse
from pathlib import Path
from collections import defaultdict
from datetime import datetime
from decimal import Decimal
from io import BytesIO
import re
from zipfile import ZipFile
import openpyxl
import xlrd

parser = argparse.ArgumentParser(description="Підготовка локальних тестових копій 2м")
parser.add_argument("--root", type=Path, default=Path(__file__).resolve().parents[1],
                    help="Каталог із підпапками attachments і work")
root = parser.parse_args().root.resolve()
work = root / 'work'
mapping = dict(zip(
    '010116 110201 110202 110204 110205 110103 110502 3140'.split(),
    '1010160 1014030 1014040 1014060 1011080 1014082 1014081 1017520'.split()
))
zero = Decimal('0.00')

def amount(value):
    if value in ('', 'х', 'X'):
        return zero
    return Decimal(str(value).replace(' ', '').replace(',', '.')).quantize(zero)

def archive(name):
    return ZipFile(next((root / 'attachments').glob(f'*/{name}')))

with archive('Звіт 2м.zip') as source:
    filename = next(n for n in source.namelist() if '/Форма' in n)
    form = xlrd.open_workbook(file_contents=source.read(filename))

accounts_path = next((root / 'attachments').glob('*/*СДО.xlsx'))
accounts = openpyxl.load_workbook(accounts_path, read_only=True, data_only=True)
by_iban = {row[0]: str(row[1]) for row in list(accounts['Рахунки'].values)[1:] if row[2] == 0}
accounts.close()

pdf = (work / 'sdo_sample.txt').read_text(encoding="utf-8-sig")
sections = re.split(r'ВИПИСКА З РАХУНКА', pdf)[1:]
movements = defaultdict(dict)
closing = {}
opening = {}
money = r'(?:[0-9]{1,3}(?: [0-9]{3})+|[0-9]+)[.,][0-9]{2}'
for section in sections:
    account = re.search(r'(?m)^Рахунок:\s*(UA[0-9]{27})', section)[1]
    if account not in by_iban:
        continue
    program = by_iban[account]
    opening[program] = amount(re.search(r'Вхідний залишок:\s*('+money+r')', section)[1])
    closing[program] = amount(re.search(r'Вихідний залишок:\s*('+money+r')', section)[1])
    summary, registry = section.split('Реєстр документів:', 1)
    by_kekv = {}
    for line in summary.splitlines():
        fields = re.split(r' {2,}', line.strip())
        if len(fields) == 5 and re.fullmatch(r'[0-9]{4}', fields[0]):
            debit, credit = map(amount, fields[2:4])
            if debit or credit:
                assert not debit
                by_kekv[fields[0]] = credit
    transactions = re.split(r'(?m)^\s*[0-9]+\s+([0-9]+[DC])\s+', registry)
    observed = defaultdict(lambda: zero)
    for operation, body in zip(transactions[1::2], transactions[2::2]):
        first = body.splitlines()[0].strip()
        debit, credit = map(amount, re.split(r' {2,}', first)[-2:])
        codes = set(re.findall(r'КЕКВ\s*([0-9]{4})', body))
        assert operation.endswith('C') and not debit and len(codes) == 1
        observed[codes.pop()] += credit
    assert observed == by_kekv
    assert opening[program] + sum(by_kekv.values(), zero) == closing[program]
    movements[program] = by_kekv

with archive('Звіт 2027.zip') as template:
    for name in ('Надходження', 'Касові видатки'):
        member = f'Звіт 2027/Звіт 2м/{name}/{name} (11).xlsx'
        book = openpyxl.load_workbook(BytesIO(template.read(member)))
        for old, program in mapping.items():
            source = form.sheet_by_name(old)
            target = book[program]
            code_columns = {str(c.value):c.column for c in target[2]
                            if c.value and target.cell(4, c.column).data_type != 'f'}
            source_values = {str(source.cell_value(i, 1)).removesuffix(".0"): amount(source.cell_value(i, 6 if name == 'Надходження' else 7))
                             for i in range(19, source.nrows)
                             if re.fullmatch(r"[0-9]{4}(?:\.0)?", str(source.cell_value(i, 1)))}
            change = movements[program] if name == 'Надходження' else {}
            assert set(change) <= code_columns.keys()
            values = {key: source_values.get(key, zero) - change.get(key, zero) for key in code_columns}
            expected = amount(source.cell_value(18, 6 if name == 'Надходження' else 7))
            delta = expected - sum(values.values(), zero) - sum(change.values(), zero)
            if delta:
                print("Розбіжність підсумку джерела:", name, program, delta)
            if program in opening:
                assert amount(source.cell_value(18,9)) == closing[program]
            assert target['A4'].value is None and target['B4'].value is None
            target['A4'] = datetime(2027, 11, 1)
            target['B4'] = 'Стартові суми для тесту · джерело: форма 2м 2026'
            for code, value in values.items():
                if value:
                    cell = target.cell(4, code_columns[code])
                    assert cell.value is None, cell.coordinate
                    cell.value = value
        destination = work / 'Тест 2м' / member
        destination.parent.mkdir(parents=True, exist_ok=True)
        book.save(destination)
    for member in template.namelist():
        if '/Звіт 2м/' in member and member.endswith('.xlsx') and '~$' not in member:
            destination = work / 'Тест 2м' / member
            if not destination.exists():
                destination.parent.mkdir(parents=True, exist_ok=True)
                destination.write_bytes(template.read(member))
print('Підготовлено 8 КПКВ, арифметика реєстру і вихідні залишки 7 КПКВ збігаються.')

from shutil import copytree
baseline = work / 'Тест 2м'
after = work / 'Тест 2м після імпорту'
copytree(baseline, after, dirs_exist_ok=True)
relative = Path('Звіт 2027/Звіт 2м')
receipt_path = relative / 'Надходження/Надходження (11).xlsx'
expense_path = relative / 'Касові видатки/Касові видатки (11).xlsx'
receipts = openpyxl.load_workbook(after / receipt_path)
expenses = openpyxl.load_workbook(after / expense_path)
for program, changes in movements.items():
    sheet = receipts[program]
    sheet['A5'] = datetime(2027, 11, 26)
    sheet['B5'] = 'Тестовий перенос виписки за 26.11.2026'
    for code, value in changes.items():
        column = next(c.column for c in sheet[2] if str(c.value) == code)
        assert sheet.cell(5, column).value is None
        sheet.cell(5, column).value = value
receipts.save(after / receipt_path)
with_receipts = openpyxl.load_workbook(after / receipt_path)
for program in mapping.values():
    receipt = with_receipts[program]
    expense = expenses[program]
    def total(sheet, rows):
        return sum((amount(c.value) for row in rows for c in sheet[row][2:]
                    if isinstance(c.value, (int,float))), zero)
    before_balance = total(receipt, (4,)) - total(expense, (4,))
    after_balance = total(receipt, (4,5)) - total(expense, (4,))
    if program in closing:
        assert (before_balance, after_balance) == (opening[program], closing[program])
    print(program, before_balance, after_balance, closing.get(program, 'немає виписки'))
