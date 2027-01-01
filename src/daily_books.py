"""Один робочий комплект за рік. Публікація тільки після звірки."""

import csv
import json
import shutil
from contextlib import contextmanager
from datetime import date
from pathlib import Path
from urllib.parse import unquote
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from recalculate_general_copy import REPORTS, calculation_order
from result_paths import staging_directory

CURRENT = "Актуальні 2027"
BACKUP = "Попередній стан 2027.zip"
STATE = "Стан рознесення.json"
PREVIOUS = ".sdo-previous-2027"


@contextmanager
def exclusive(results):
    import msvcrt

    with (results / ".sdo-2027.lock").open("a+b") as handle:
        handle.seek(0)
        try:
            msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
        except OSError as error:
            raise RuntimeError("Інший щоденний запуск уже працює або папка недоступна.") from error
        yield  # Закриття файла звільняє блокування навіть після збою процесу.


def snapshot(folder):
    files = {}
    for path in folder.rglob("*"):
        if path.is_symlink() or getattr(path, "is_junction", lambda: False)():
            raise ValueError(f"Посилання у робочій папці — {path}")
        if path.is_file():
            if path.name.startswith("~$"):
                raise ValueError(f"Закрийте книгу Excel у папці {path.parent}.")
            stat = path.stat()
            files[path.relative_to(folder)] = (stat.st_size, stat.st_mtime_ns)
    return files


def backup(folder, names, output):
    with ZipFile(output, "x") as archive:
        for name in names:
            archive.write(folder / name, name)
    with ZipFile(output) as archive:
        if archive.testzip() or STATE not in archive.namelist():
            raise RuntimeError("Не вдалося перевірити резервний архів.")


def publish(candidate, results, original):
    current = results / CURRENT
    previous = results / PREVIOUS
    if original is None:
        candidate.rename(current)
        return
    temporary = candidate.parent / BACKUP
    backup(current, original, temporary)
    if snapshot(current) != original:
        raise RuntimeError("Під час обробки книги змінилися. Робочий комплект не оновлено.")
    temporary.replace(results / BACKUP)
    current.rename(previous)
    try:
        candidate.rename(current)
    except BaseException:
        previous.rename(current)
        raise
    try:
        shutil.rmtree(previous)
    except OSError as error:
        raise RuntimeError(
            f"Комплект оновлено. Не повторюйте запис. Закрийте книги та перевірте {previous}."
        ) from error


def copy_calculated(source, target, final, dependencies, relative):
    """Відносні посилання залишаються. Абсолютні мають вести до кінцевого комплекту."""
    expected = {path.name.casefold(): path for path in dependencies}
    if not expected:
        shutil.copyfile(source, target)
        return
    found = set()
    with ZipFile(source) as saved, ZipFile(target, "w") as result:
        for entry in saved.infolist():
            data = saved.read(entry)
            if entry.filename.startswith("xl/externalLinks/_rels/") and entry.filename.endswith(".rels"):
                links = ET.fromstring(data)
                changed = False
                for link in links:
                    if link.get("TargetMode") != "External":
                        continue
                    raw = link.get("Target", "")
                    path = unquote(raw).replace("\\", "/")
                    name = path.rsplit("/", 1)[-1].casefold()
                    if name not in expected:
                        raise ValueError(f"{source.name} — невідома залежність {name}")
                    dependency = expected[name]
                    found.add(name)
                    if path.lower().startswith("file:") or Path(path).is_absolute():
                        link.set("Target", (final / dependency).as_uri())
                        changed = True
                    elif (source.parent / path).resolve() != (source.parents[len(relative.parts) - 1] / dependency).resolve():
                        raise ValueError(f"{source.name} — перевірте відносний зв’язок {raw}")
                if changed:
                    data = ET.tostring(links, encoding="utf-8", xml_declaration=True)
            result.writestr(entry, data)
    if set(expected) != found:
        raise ValueError(f"{source.name} — не знайдено всі залежності")


def daily_cycle(execute, approved, paths, reports, cutoff, *, decide, confirm, progress, notify):
    source, results, folder, accounts = paths
    current = results / CURRENT
    previous = results / PREVIOUS
    if cutoff.year != 2027 or not reports:
        raise ValueError("Для щоденного режиму потрібні робочі записи 2027 року.")
    if current.is_symlink() or current.resolve() != current or source.is_relative_to(current):
        raise ValueError("Оберіть окрему папку результатів поза вихідними книгами.")
    with exclusive(results), staging_directory(results) as stage:
        if previous.exists():
            if current.exists() or not (previous / STATE).is_file():
                raise RuntimeError(f"Перевірте залишок перерваного запуску в {previous}.")
            previous.rename(current)
            notify("Відновлено останній комплект після перерваної заміни.")
        active = current.exists()
        origin = current if active else source
        history = {}
        original = None
        if active:
            if not (current / STATE).is_file():
                raise ValueError(f"Папка {current} не створена щоденним режимом. Не змінено.")
            history = json.loads((current / STATE).read_text(encoding="utf-8"))
            if history.get("version") != 1 or cutoff < date.fromisoformat(history["through"]):
                raise ValueError("Перевірте версію комплекту й дату останньої звірки.")
            original = snapshot(current)
        elif (results / BACKUP).exists():
            raise ValueError("Робочого комплекту немає, але є резервний ZIP. Спочатку відновіть книги.")
        notify(f"База щоденного запису — {origin}")
        work = stage / "Обробка"
        work.mkdir()
        out = execute(approved, (origin, work, folder, accounts), reports, cutoff,
                      test=False, reconcile=True, confirm=confirm, progress=progress, notify=notify)
        if out is None:
            return None
        warnings = []
        for report in reports:
            with (out / report / f"Звірка {report}.csv").open(encoding="utf-8-sig") as stream:
                rows = list(csv.DictReader(stream, delimiter=";"))
            if not rows:
                raise ValueError(f"Порожня звірка {report}.")
            for row in rows:
                if row["Статус"] != "Збігається":
                    warnings.append(f"{report} {row['КПКВ']} — {row['Статус']} {row['Форма мінус виписка']}")
        if (out / "Контроль виписок.csv").exists():
            warnings.insert(0, "Є попередження щодо послідовності виписок.")
        if warnings:
            for warning in warnings:
                notify(warning)
            if not decide(warnings):
                notify("Оновлення скасовано. Тимчасові копії не збережено.")
                return None
        candidate = stage / CURRENT
        candidate.mkdir()
        # Зберігаємо книги інших форм та локальні файли попереднього комплекту.
        if active:
            shutil.copytree(current, candidate, dirs_exist_ok=True)
        for report, (form, annual, estimate, branches, _) in REPORTS.items():
            if report in reports:
                new = out / report
                for rel, dependencies in calculation_order(annual, estimate, branches):
                    target = candidate / form / rel
                    target.parent.mkdir(parents=True, exist_ok=True)
                    copy_calculated(new / form / rel, target, current / form, dependencies, rel)
                for kind in ("Звірка", "Залишки"):
                    name = f"{kind} {report}.csv"
                    (candidate / report).mkdir(exist_ok=True)
                    shutil.copyfile(new / name, candidate / report / name)
                history[report] = cutoff.isoformat()
            elif not active and (origin / form).is_dir():
                for rel, _ in calculation_order(annual, estimate, branches):
                    target = candidate / form / rel
                    target.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copyfile(origin / form / rel, target)
        checks = "Контроль виписок.csv"
        if (out / checks).exists():
            shutil.copyfile(out / checks, candidate / checks)
        else:
            (candidate / checks).unlink(missing_ok=True)
        history.update(version=1, through=cutoff.isoformat())
        (candidate / STATE).write_text(json.dumps(history, ensure_ascii=False, indent=2), encoding="utf-8")
        publish(candidate, results, original)
        return current
