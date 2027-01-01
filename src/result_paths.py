"""Робочі папки з успадкуванням прав вибраного каталогу Windows."""

from contextlib import contextmanager
from secrets import token_hex
from shutil import rmtree


def result_directory(parent, prefix):
    for _ in range(10):
        path = parent / (prefix + token_hex(6))
        try:
            # Звичайний mkdir успадковує ACL. Режим 0o700 обмежує доступ у Windows.
            path.mkdir()
        except FileExistsError:
            continue
        return path
    raise FileExistsError(f"Не вдалося вибрати вільну назву папки у {parent}")


@contextmanager
def staging_directory(parent):
    path = result_directory(parent, ".sdo-")
    try:
        yield path
    finally:
        rmtree(path)
