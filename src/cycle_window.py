"""Графічний запуск спільного циклу запису, перерахунку й звірки."""

import csv
import os
import tkinter as tk
from collections import Counter
from functools import partial
from pathlib import Path
from queue import Empty, Queue
from tempfile import TemporaryDirectory
from threading import Event, Thread
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

from daily_books import CURRENT, daily_cycle


class CycleWindow:
    def __init__(self, parent, backend):
        self.backend = backend
        settings = backend.load_settings(backend.settings_path())
        self.window = win = tk.Toplevel(parent)
        win.title("Запис, перерахунок і звірка")
        win.transient(parent)
        win.protocol("WM_DELETE_WINDOW", self.close)
        win.columnconfigure(0, weight=1)
        win.rowconfigure(2, weight=1)
        self.running = False
        self.queue = Queue()
        self.output = None
        self.test = tk.BooleanVar(value=False)
        self.compare = tk.BooleanVar(value=True)
        self.daily = tk.BooleanVar(value=False)
        self.cutoff = tk.StringVar()
        self.fields = {}
        form = self.form = ttk.Frame(win, padding=(16, 10))
        form.grid(row=0, column=0, sticky="ew")
        form.columnconfigure(1, weight=1)
        self.mode = ttk.Checkbutton(form, text="Тест 2026 → 2027", variable=self.test,
                                    command=self.change_mode)
        self.mode.grid(row=0, column=0, sticky="w")
        self.rule = ttk.Label(form, wraplength=510)
        self.rule.grid(row=0, column=1, columnspan=2, sticky="w")
        labels = {"table": "Перегляд XLSX", "statements": "Папка PDF",
                  "accounts": "Довідник XLSX", "source": "Вихідні книги", "results": "Результати"}
        for i, (key, label) in enumerate(labels.items(), 1):
            value = settings.get(key, "")
            if key == "table":
                value = settings.get("last_preview", "")
            elif key in ("statements", "accounts"):
                value = settings.get("preview_" + key, value)
            field = self.fields[key] = tk.StringVar(value=value)
            ttk.Label(form, text=label).grid(row=i, column=0, sticky="w")
            entry = ttk.Entry(form, textvariable=field, width=54)
            entry.grid(row=i, column=1, sticky="ew", padx=8, pady=3)
            entry.xview_moveto(1)
            ttk.Button(form, text="Вибрати…", command=lambda k=key: self.browse(k)).grid(
                row=i, column=2)
        self.defaults = {key: field.get() for key, field in self.fields.items()}
        ttk.Label(form, text="Дата звірки").grid(row=6, column=0, sticky="w")
        line = ttk.Frame(form)
        line.grid(row=6, column=1, columnspan=2, sticky="w", padx=8)
        ttk.Entry(line, textvariable=self.cutoff, width=13).pack(side="left")
        ttk.Label(line, text=" ДД.ММ.РРРР   ").pack(side="left")
        self.check = ttk.Checkbutton(line, text="Звірити залишки", variable=self.compare)
        self.check.pack(side="left")
        self.daily_box = ttk.Checkbutton(
            form, text="Щоденний режим · продовжувати комплект «Актуальні 2027»",
            variable=self.daily)
        self.daily_box.grid(row=7, column=0, columnspan=3, sticky="w", pady=(6, 0))
        self.change_mode()
        self.bar = ttk.Progressbar(win)
        self.bar.grid(row=1, column=0, sticky="ew", padx=16)
        self.log = ScrolledText(win, width=84, height=10, wrap="word", state="disabled")
        self.log.grid(row=2, column=0, sticky="nsew", padx=16, pady=8)
        actions = ttk.Frame(win, padding=(16, 0, 16, 12))
        actions.grid(row=3, column=0, sticky="ew")
        self.start = ttk.Button(actions, text="Перевірити пакет", command=self.begin)
        self.start.pack(side="left")
        self.open_button = ttk.Button(actions, text="Відкрити результати", state="disabled",
                                      command=self.open_output)
        self.open_button.pack(side="right")
        self.note("Збережіть зміни в XLSX. Перевірте джерела й дату. Перед записом буде підтвердження.")
        win.grab_set()

    def close(self):
        if self.running:
            messagebox.showinfo("Обробка триває", "Дочекайтеся завершення обробки.", parent=self.window)
        else:
            self.window.destroy()

    def change_mode(self):
        test = self.test.get()
        self.rule.configure(text=(
            "Виберіть тестові книги й XLSX. Записуються лише рядки «так». Дата звірки — 2026 рік."
            if test else "2027 рік. Записуються всі рядки «До рознесення», крім позначених «Виключити»."
        ))
        if test:
            self.daily.set(False)
        self.daily_box.state(["disabled" if test else "!disabled"])
        self.check.state(["!disabled" if test else "disabled"])
        if hasattr(self, "last_mode") and self.last_mode != test:
            for key in ("table", "source"):
                self.fields[key].set("" if test else self.defaults[key])
            self.cutoff.set("")
            self.compare.set(not test)
        self.last_mode = test

    def browse(self, key):
        if key in ("table", "accounts"):
            path = filedialog.askopenfilename(parent=self.window, filetypes=[("Excel", "*.xlsx")])
        else:
            path = filedialog.askdirectory(parent=self.window, mustexist=True)
        if path:
            self.fields[key].set(path)

    def note(self, text):
        self.log.configure(state="normal")
        self.log.insert("end", text + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def open_output(self):
        if self.output:
            os.startfile(self.output)

    def begin(self):
        if self.running:
            return
        values = {key: field.get().strip() for key, field in self.fields.items()}
        if not all(values.values()):
            messagebox.showwarning("Неповні дані", "Виберіть усі файли й папки.", parent=self.window)
            return
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")
        self.running = True
        self.output = None
        self.bar.configure(value=0)
        self.start.state(["disabled"])
        self.open_button.state(["disabled"])
        self.window.geometry(f"{self.window.winfo_width()}x{self.window.winfo_height()}")
        self.form.grid_remove()
        self.note("Перевіряємо таблицю та джерела…")
        args = values, self.cutoff.get().strip(), self.test.get(), self.compare.get(), self.daily.get()
        Thread(target=self.worker, args=args).start()
        self.window.after(80, self.poll)

    def poll(self):
        try:
            while True:
                event, data = self.queue.get_nowait()
                if event == "confirm":
                    prompt, done, answer = data
                    try:
                        answer.append(messagebox.askyesno(
                            "Підтвердження запису", prompt, default="no", parent=self.window))
                    finally:
                        done.set()
                elif event == "progress":
                    index, total, message = data
                    self.bar.configure(maximum=total, value=index)
                    self.note(message)
                elif event == "output":
                    self.output = data
                elif event == "done":
                    self.running = False
                    self.form.grid()
                    if self.output:
                        self.open_button.state(["!disabled"])
                    self.start.state(["!disabled"])
                    if data:
                        self.note("Зупинено. " + data)
                        messagebox.showerror("Обробку зупинено", data, parent=self.window)
                    return
                else:
                    self.note(data)
        except Empty:
            self.window.after(80, self.poll)

    def worker(self, values, raw_date, test, compare, daily):
        error = None
        try:
            import pythoncom
            pythoncom.CoInitialize()
            try:
                self.process(values, raw_date, test, compare, daily)
            finally:
                pythoncom.CoUninitialize()
        except Exception as exc:
            error = str(exc) or type(exc).__name__
        finally:
            self.queue.put(("done", error))

    def process(self, values, raw_date, test, compare, daily):
        api = self.backend
        if daily and (test or not compare):
            raise ValueError("Щоденний режим потребує робочої звірки 2027 року.")
        table = Path(values["table"]).resolve()
        if not table.is_file() or table.suffix.lower() != ".xlsx":
            raise ValueError("Виберіть збережений перегляд XLSX.")
        paths = api.full_cycle_paths({
            **values, "preview_statements": values["statements"], "preview_accounts": values["accounts"]
        }, table)
        cutoff = api.date(raw_date)
        if cutoff.year != (2026 if test else 2027):
            raise ValueError("Рік дати звірки не відповідає режиму.")
        def notify(text):
            self.queue.put(("note", text))

        with TemporaryDirectory(prefix="sdo-approved-") as temp:
            approved = Path(temp) / "approved.csv"
            api.export_approved_table(table, approved, batch=not test, test_2026=test)
            rows = list(api.read_approved(approved))
            if not rows:
                raise ValueError("Немає погоджених рядків для запису.")
            if max(row[0] for row in rows) > cutoff.replace(year=2027):
                raise ValueError("Дата звірки раніша за останній погоджений запис.")
            with approved.open(encoding="utf-8-sig", newline="") as stream:
                review = [row for row in csv.DictReader(stream, delimiter=";")
                          if row["Статус"] in ("Ручна перевірка", "Потребує перевірки")]
            for row in review:
                notify(f"Ручна перевірка · {row['Дата за']} · {row['КПКВ']} · {row.get('Причина', '')}")
            counts = Counter(row[2].parts[0] for row in rows)
            reports = [r for r, setup in api.REPORTS.items() if setup[0] in counts]
            summary = ", ".join(f"{r} — {counts[api.REPORTS[r][0]]}" for r in reports)
            notify(f"Рядків до запису — {len(rows)}. {summary}")

            def ask(prompt):
                done, answer = Event(), []
                self.queue.put(("confirm", (prompt, done, answer)))
                done.wait()
                return bool(answer and answer[0])

            def confirm(issues):
                warning = ""
                if issues:
                    warning = f"Попереджень щодо виписок — {len(issues)}. {issues[0][-1]}\n"
                rule = ("Лише рядки з «так»." if test else
                        "Усі готові рядки, крім «Виключити», включно з порожніми позначками.")
                action = ("Звірити за наявними PDF. Перевірте повноту бази та операцій."
                          if compare else "Без абсолютної звірки.")
                current = paths[1] / CURRENT
                actual = current if daily and current.exists() else paths[0]
                mode = f"Щоденне оновлення — {current}\n" if daily else "Окремі копії\n"
                prompt = (f"{'Тест 2026 → 2027' if test else 'Робочий запис 2027'} · {cutoff:%d.%m.%Y}\n"
                          f"{mode}{table}\nКниги — {actual}\nРезультати — {paths[1]}\n"
                          f"PDF — {paths[2]}\nДовідник — {paths[3]}\n\n"
                          f"{rule}\n{summary}. Ручна перевірка — {len(review)}.\n{warning}{action}\n"
                          f"Рядків до запису — {len(rows)}. Записати й перерахувати?")
                return ask(prompt)

            def decide(warnings):
                details = sorted(warnings, key=lambda line: "Немає даних" in line)
                return ask("Увага! Не всі залишки підтверджено.\n" +
                           "\n".join(details[:6]) + f"\nУсього попереджень — {len(details)}.\n"
                           "Оновити робочий комплект попри попередження?")

            def progress(index, total, message):
                self.queue.put(("progress", (index, total, message)))

            def confirm_accounts(alerts):
                for line in alerts:
                    if not ask(line + "\n\nЗвірка цього рахунку неповна. "
                               "Для виправлення вибери «Ні», онови довідник і сформуй новий перегляд.\n"
                               "Продовжити щоденне оновлення попри це попередження?"):
                        return False
                return True

            if daily:
                execute = partial(api.execute_cycle, confirm_accounts=confirm_accounts)
                out = daily_cycle(execute, approved, paths, reports, cutoff,
                                  confirm=confirm, decide=decide, progress=progress, notify=notify)
                if out:
                    self.queue.put(("output", out))
            else:
                out = api.execute_cycle(
                    approved, paths, reports, cutoff, test=test, reconcile=compare,
                    confirm=confirm, progress=progress, notify=notify,
                    on_output=lambda path: self.queue.put(("output", path)))
        if out and compare:
            for report in reports:
                with (out / report / f"Звірка {report}.csv").open(
                        encoding="utf-8-sig", newline="") as stream:
                    results = list(csv.DictReader(stream, delimiter=";"))
                statuses = Counter(row["Статус"] for row in results)
                notify(report + " · " + ", ".join(f"{key} — {n}" for key, n in statuses.items()))
                for row in results:
                    if row["Статус"] == "Розбіжність":
                        notify(f"КПКВ {row['КПКВ']} · форма мінус виписка {row['Форма мінус виписка']} грн")
        if out:
            notify("Обробку завершено. " + str(out))
