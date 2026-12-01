"""Ознаки повернення коштів минулих років у виписці загального фонду."""

import re

from sdo_mvp import ZERO, date

LATIN_I = str.maketrans({"i": "і", "ï": "ї"})
RETURN = re.compile(r"\bповернення\s+(?:надмірно\s+сплачених\s+)?коштів\b")
PAYMENT_DATE = re.compile(
    r"\bплатіжн\w*\s+інструкці\w*\s*№\s*[^\s(),;]+\s+від\s+"
    r"(\d{2}\.\d{2}\.\d{4})(?!\d)"
)
BUDGET_RETURN = re.compile(r"\bповернення\s+коштів\s+в\s+дохід\s+бюджету\b")
BUDGET_CODE = re.compile(r"(?:^|/)\s*24060300\s*$")


def is_prior_year_return(day, operation, debit, credit, purpose, codes, recipient=""):
    if set(codes) != {"0000"}:
        return False
    purpose = " ".join(purpose.casefold().translate(LATIN_I).split())
    if operation.endswith("C") and debit == ZERO and credit > ZERO and RETURN.search(purpose):
        dates = PAYMENT_DATE.findall(purpose)
        if len(dates) == 1:
            try:
                return date(dates[0]).year < day.year
            except ValueError:
                return False
    return bool(operation.endswith("D") and debit > ZERO and credit == ZERO
                and BUDGET_RETURN.search(purpose)
                and "повернення коштів минулих періодів" in purpose
                and BUDGET_CODE.search(recipient))
