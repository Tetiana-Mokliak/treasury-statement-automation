"""Налаштування джерел казначейських виписок у вікні Windows."""

import sys
import tkinter as tk
from pathlib import Path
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
        root.minsize(500, 270)
        panel = ttk.Frame(root, padding=24)
        panel.pack(fill="both", expand=True)
        panel.columnconfigure(0, weight=1)

        self.statements_text = tk.StringVar()
        self.accounts_text = tk.StringVar()
        self.status = tk.StringVar()
        ttk.Label(panel, text="Джерела виписок", font=("Segoe UI", 17, "bold")).grid(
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
        ttk.Label(panel, textvariable=self.status, wraplength=440).grid(
            row=5, column=0, columnspan=2, sticky="w"
        )
        self.refresh()

    def refresh(self):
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
    main()
