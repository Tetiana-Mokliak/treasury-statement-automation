"""Налаштування джерел казначейських виписок у вікні Windows."""

import os
import sys
import tkinter as tk
from pathlib import Path
from subprocess import CalledProcessError
from tkinter import filedialog, messagebox, ttk
from zipfile import BadZipFile

sys.path.insert(0, str(Path(__file__).resolve().parent / "src"))


class SourcesWindow:
    def __init__(self, root, backend):
        self.root = root
        self.backend = backend
        self.settings_file = backend.settings_path()
        self.settings = backend.load_settings(self.settings_file)

        root.title("Казначейські виписки")
        root.minsize(650, 370)
        style = ttk.Style(root)
        style.configure("TButton", padding=(10, 6))
        style.configure("Accent.TButton", font=("Segoe UI", 10, "bold"))
        panel = ttk.Frame(root, padding=24)
        panel.pack(fill="both", expand=True)
        panel.columnconfigure(0, weight=1)

        self.statements_text = tk.StringVar()
        self.accounts_text = tk.StringVar()
        self.status = tk.StringVar()
        ttk.Label(panel, text="Казначейські виписки", font=("Segoe UI", 17, "bold")).grid(
            row=0, column=0, columnspan=2, sticky="w", pady=(0, 18)
        )
        ttk.Label(panel, text="Папка з виписками PDF").grid(row=1, column=0, sticky="w")
        ttk.Button(panel, text="Вибрати папку…", command=self.choose_statements).grid(
            row=1, column=1, sticky="e"
        )
        ttk.Label(panel, textvariable=self.statements_text, wraplength=440).grid(
            row=2, column=0, columnspan=2, sticky="w", pady=(4, 12)
        )
        ttk.Label(panel, text="Довідник рахунків Excel").grid(row=3, column=0, sticky="w")
        ttk.Button(panel, text="Підключити довідник…", command=self.choose_accounts).grid(
            row=3, column=1, sticky="e"
        )
        ttk.Label(panel, textvariable=self.accounts_text, wraplength=440).grid(
            row=4, column=0, columnspan=2, sticky="w", pady=(4, 16)
        )
        self.paths = {}
        for row, key in enumerate(("source", "results"), 5):
            self.paths[key] = tk.StringVar()
            ttk.Label(panel, textvariable=self.paths[key], wraplength=390).grid(
                row=row, column=0, sticky="w", pady=6
            )
            ttk.Button(panel, text="Вибрати…", command=lambda k=key: self.choose_path(k)).grid(
                row=row, column=1, sticky="e"
            )
        self.import_button = ttk.Button(panel, text="1. Імпортувати й переглянути", command=self.import_statements)
        self.import_button.grid(row=7, column=0, columnspan=2, sticky="w", pady=(0, 8))
        ttk.Label(panel, textvariable=self.status, wraplength=440).grid(
            row=8, column=0, columnspan=2, sticky="w"
        )
        self.cycle_button = ttk.Button(panel, text="4. Записати, перерахувати й звірити…", style="Accent.TButton",
                                       command=self.open_cycle)
        self.cycle_button.grid(row=7, column=1, sticky="e", pady=(0, 8))
        ttk.Button(panel, text="Відкрити останній перегляд", command=self.open_preview).grid(
            row=9, column=0, sticky="w", pady=(8, 0))
        ttk.Button(panel, text="Відкрити актуальні книги", command=self.open_daily).grid(
            row=9, column=1, sticky="e", pady=(8, 0))
        self.refresh()

    def open_preview(self):
        path = Path(self.settings.get("last_preview", ""))
        if path.is_file() and path.suffix.lower() == ".xlsx":
            os.startfile(path)
        else:
            self.status.set("Спочатку створіть перегляд виписок.")

    def open_daily(self):
        from daily_books import CURRENT
        folder = self.settings.get("results")
        if folder and (Path(folder) / CURRENT).is_dir():
            os.startfile(Path(folder) / CURRENT)
        else:
            self.status.set("У вибраній папці ще немає щоденного комплекту.")

    def open_cycle(self):
        from cycle_window import CycleWindow
        CycleWindow(self.root, self.backend)

    def choose_path(self, key):
        folder = filedialog.askdirectory(
            parent=self.root, title=self.backend.SETTINGS_FIELDS[key], mustexist=True
        )
        if not folder:
            return
        try:
            changes = {key: str(Path(folder).resolve())}
            proposed = {**self.backend.load_settings(self.settings_file), **changes}
            if proposed.get("results") and Path(proposed["results"]).is_dir():
                self.backend.preview_directory(proposed)
            self.save(**changes)
        except (OSError, ValueError) as error:
            messagebox.showerror("Папку не збережено", str(error), parent=self.root)

    def refresh(self):
        for key, text in self.paths.items():
            value = self.settings.get(key) or "не вибрано"
            text.set(f"{self.backend.SETTINGS_FIELDS[key]} — {value}")
        self.statements_text.set(self.settings.get("statements") or "Папку ще не вибрано.")
        accounts = self.settings.get("accounts")
        if accounts and self.backend.valid_settings_path("accounts", Path(accounts)):
            label = self.settings.get("accounts_display_name") or "довідник XLSX"
            self.accounts_text.set(f"Підключено {label}")
        else:
            self.accounts_text.set("Підключіть довідник XLSX.")

    def save(self, **changes):
        settings = {**self.backend.load_settings(self.settings_file), **changes}
        self.backend.save_settings(self.settings_file, settings)
        self.settings = settings
        self.refresh()

    def choose_statements(self):
        folder = filedialog.askdirectory(
            parent=self.root, title="Вибрати папку з виписками PDF", mustexist=True
        )
        if not folder:
            return
        try:
            self.save(statements=str(Path(folder).resolve()))
        except (OSError, ValueError) as error:
            messagebox.showerror("Папку не збережено", str(error), parent=self.root)
            return
        self.status.set("Папку з виписками збережено.")

    def choose_accounts(self):
        filename = filedialog.askopenfilename(
            parent=self.root, title="Підключити довідник рахунків",
            filetypes=[("Довідник Excel", "*.xlsx")],
        )
        if not filename:
            return
        source = Path(filename)
        try:
            if not self.backend.valid_settings_path("accounts", source):
                raise ValueError("Виберіть доступний файл довідника XLSX.")
            stored = self.backend.store_accounts(source, self.settings_file)
            self.save(accounts=str(stored), accounts_display_name=source.name)
        except (OSError, ValueError, KeyError, BadZipFile) as error:
            messagebox.showerror(
                "Довідник не підключено",
                f"Перевірте, чи вибрано довідник з аркушем «Рахунки».\n\n{error}",
                parent=self.root,
            )
            return
        self.status.set("Локальну копію довідника збережено.")


    def import_statements(self):
        self.import_button.state(["disabled"])
        try:
            settings = self.backend.load_settings(self.settings_file)
            folder = settings.get("statements")
            if not folder or not Path(folder).is_dir():
                raise ValueError("Натисніть «Вибрати папку…» та вкажіть папку з виписками PDF.")
            accounts = settings.get("accounts")
            if not accounts or not self.backend.valid_settings_path("accounts", Path(accounts)):
                raise ValueError("Натисніть «Підключити довідник…» та виберіть файл XLSX.")
            if self.backend.find_pdftotext() is None:
                raise ValueError("Для читання PDF потрібен Poppler із командою pdftotext.")
            self.status.set("Читаємо виписки…")
            self.root.update_idletasks()
            path = self.backend.prepare_preview(
                Path(folder), Path(accounts), settings, self.settings_file
            )
        except (OSError, ValueError, KeyError, BadZipFile, CalledProcessError) as error:
            self.status.set("Імпорт зупинено.")
            messagebox.showerror("Не вдалося імпортувати виписки", str(error), parent=self.root)
            return
        finally:
            self.import_button.state(["!disabled"])
        self.settings = self.backend.load_settings(self.settings_file)
        self.status.set(f"Перегляд збережено: {path}")
        try:
            os.startfile(path)
        except OSError:
            messagebox.showinfo("Перегляд збережено", str(path), parent=self.root)


def main():
    root = tk.Tk()
    try:
        import launch_preview

        root.report_callback_exception = lambda kind, error, trace: messagebox.showerror(
            "Помилка", str(error), parent=root
        )
        SourcesWindow(root, launch_preview)
    except (ImportError, OSError, ValueError) as error:
        messagebox.showerror("Не вдалося відкрити програму", str(error), parent=root)
        root.destroy()
        return
    root.mainloop()


if __name__ == "__main__":
    from console_display import prepare_console

    prepare_console()
    main()
