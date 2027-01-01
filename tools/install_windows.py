"""Установлення та перевірка локального середовища програми Windows."""

import subprocess
import sys
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
PYTHON = ROOT / ".venv" / "Scripts" / "python.exe"


def check():
    import tkinter
    import openpyxl
    import xlrd
    import win32com.client

    sys.path.insert(0, str(ROOT / "src"))
    from read_sdo_pdf import find_pdftotext
    from launch_preview import REPORTS
    import cycle_window

    print(f"Python {sys.version.split()[0]}, Tk {tkinter.TkVersion}, "
          f"openpyxl {openpyxl.__version__}, xlrd {xlrd.__version__}. Форм — {len(REPORTS)}.")
    warnings = []
    executable = find_pdftotext()
    if executable:
        try:
            subprocess.run([executable, "-v"], check=True, timeout=15)
        except (OSError, subprocess.SubprocessError) as error:
            warnings.append(f"Poppler не запускається. {error}")
    else:
        warnings.append("Потрібен Poppler. Перегляньте docs/windows.md.")
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Excel.Application\CLSID"):
            print("Excel зареєстровано. Для перевірки перерахунку запустіть тест.")
    except OSError:
        warnings.append("Перевірте встановлення настільного Excel у Windows.")
    for text in warnings:
        print("Увага!", text)
    if warnings:
        raise SystemExit(2)
    print("Залежності доступні. Запустіть Treasury.cmd.")


def install():
    if sys.version_info < (3, 11):
        raise SystemExit("Потрібен Python 3.11 або новіший.")
    if not PYTHON.exists():
        subprocess.run([sys.executable, "-m", "venv", str(ROOT / ".venv")], check=True)
    packages = ROOT / "wheels"
    import sysconfig
    tag = f"cp{sys.version_info.major}{sys.version_info.minor}"
    platform = sysconfig.get_platform().replace("-", "_")
    offline = []
    if any(packages.glob(f"pywin32-*-{tag}-{tag}-{platform}.whl")):
        offline = ["--no-index", "--find-links", str(packages)]
    else:
        print("Для цього Python залежності буде отримано через pip.")
    subprocess.run([str(PYTHON), "-m", "pip", "install", "--disable-pip-version-check",
                    *offline, "-r", str(ROOT / "requirements.txt")], check=True)
    subprocess.run([str(PYTHON), "-m", "pip", "check"], check=True)
    subprocess.run([str(PYTHON), "-B", str(Path(__file__).resolve()), "--check"], check=True)


if __name__ == "__main__":
    try:
        if "--check" in sys.argv:
            check()
        else:
            install()
    except (ImportError, OSError, subprocess.CalledProcessError) as error:
        print("Перевірку не завершено.", error)
        raise SystemExit(1)
