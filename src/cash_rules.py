"""Правила для грошових касових операцій після визначення фонду за IBAN."""

import re

SKIPPED = "Пропущено — відновлення"
PREFIX = re.compile(r"^\s*(?:[0-9]{3}\s+)?[0-9]{7}\s*[;,]\s*([0-9]{4})(?:\s*[;,]\s*|\s*$)")
RESTORATION = re.compile(r"\bвідновлення\s+касових\s+видатків\b")
PARENT_REFUND = re.compile(r"\bповернення\b.*\bбатьківськ\w*\s+плат\w*", re.I)


def normalized(text):
    return " ".join(text.casefold().replace("i", "і").replace("ï", "ї").split())


def is_restoration(purpose):
    prefix = PREFIX.match(purpose)
    return bool((prefix and prefix[1] == "0000") or RESTORATION.search(normalized(purpose)))


def cash_kekv(purpose, codes):
    prefix = PREFIX.match(purpose)
    if not prefix or prefix[1] == "0000":
        raise ValueError("Немає ненульового КЕКВ у структурованому призначенні")
    other = set(codes) | set(re.findall(r"\bКЕКВ\s*[:№=-]?\s*([0-9]{4})\b", purpose, re.I))
    if other - {"", "0000", prefix[1]}:
        raise ValueError("Ненульові КЕКВ суперечать одне одному")
    return prefix[1]
