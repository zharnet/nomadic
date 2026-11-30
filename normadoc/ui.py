"""Окно приложения и диалоги выбора файлов."""

import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from . import profile
from .formatting import DocumentError, check_document, format_copy


class NormaDocWindow(ttk.Frame):
    def __init__(self, root: tk.Tk):
        super().__init__(root, padding=10)
        self.root = root
        self.source: Path | None = None
        self.file_text = tk.StringVar()
        self.status = tk.StringVar(value="Выберите документ DOCX.")
        self._build()

    def _build(self):
        self.pack(fill="both", expand=True)
        self.columnconfigure(0, weight=1)
        self.rowconfigure(2, weight=1)

        ttk.Label(self, text=profile.PROFILE_NAME).grid(row=0, column=0, sticky="w")
        file_row = ttk.Frame(self)
        file_row.grid(row=1, column=0, sticky="ew", pady=(8, 10))
        file_row.columnconfigure(1, weight=1)
        ttk.Label(file_row, text="Документ").grid(row=0, column=0, padx=(0, 6))
        ttk.Entry(file_row, textvariable=self.file_text, state="readonly").grid(
            row=0, column=1, sticky="ew"
        )
        ttk.Button(file_row, text="Выбрать файл…", command=self._choose).grid(
            row=0, column=2, padx=4
        )
        self.check_button = ttk.Button(file_row, text="Проверить", command=self._check)
        self.check_button.grid(row=0, column=3)
        self.check_button.state(["disabled"])

        table = ttk.LabelFrame(self, text="Результаты проверки", padding=5)
        table.grid(row=2, column=0, sticky="nsew")
        table.rowconfigure(0, weight=1)
        table.columnconfigure(0, weight=1)
        self.results = ttk.Treeview(table, columns=("where", "what", "actual", "target"), show="headings")
        self.results.grid(row=0, column=0, sticky="nsew")
        for key, title, width in (
            ("where", "Место", 89),
            ("what", "Параметр", 158),
            ("actual", "Сейчас", 210),
            ("target", "Требуется", 170),
        ):
            self.results.heading(key, text=title, anchor="w")
            self.results.column(key, width=width, minwidth=75)
        scroll = ttk.Scrollbar(table, orient="vertical", command=self.results.yview)
        scroll.grid(row=0, column=1, sticky="ns")
        self.results.configure(yscrollcommand=scroll.set)

        footer = ttk.Frame(self)
        footer.grid(row=3, column=0, sticky="ew", pady=(8, 0))
        footer.columnconfigure(0, weight=1)
        ttk.Label(footer, textvariable=self.status, wraplength=420).grid(row=0, column=0, sticky="w")
        self.save_button = ttk.Button(footer, text="Исправить и сохранить…", command=self._save)
        self.save_button.grid(row=0, column=1, sticky="e")
        self.save_button.state(["disabled"])

    def _choose(self):
        selected = filedialog.askopenfilename(
            parent=self.root, title="Выберите исходный документ", filetypes=[("Документы Word", "*.docx")]
        )
        if selected:
            self.source = Path(selected)
            self.file_text.set(str(self.source))
            self.status.set("Документ выбран.")
            self.results.delete(*self.results.get_children())
            self.check_button.state(["!disabled"])
            self.save_button.state(["disabled"])

    def _check(self):
        self.results.delete(*self.results.get_children())
        self.save_button.state(["disabled"])
        try:
            issues = check_document(self.source)
        except DocumentError as exc:
            self.status.set("Проверка остановлена.")
            messagebox.showerror("Ошибка проверки", str(exc), parent=self.root)
            return
        for issue in issues:
            self.results.insert("", "end", values=(issue.location, issue.parameter, issue.actual, issue.expected))

        if issues:
            self.save_button.state(["!disabled"])
            self.status.set(f"Найдено отклонений: {len(issues)}.")
        else:
            self.status.set("Отклонений не найдено.")

    def _save(self):
        selected = filedialog.asksaveasfilename(
            parent=self.root,
            title="Сохранить исправленную копию",
            initialdir=self.source.parent,
            initialfile=f"{self.source.stem}_исправлено.docx",
            defaultextension=".docx",
            filetypes=[("Документы Word", "*.docx")],
            confirmoverwrite=False,
        )
        if not selected:
            return

        target = Path(selected)
        try:
            changes = format_copy(self.source, target)
        except DocumentError as exc:
            self.status.set("Исправленная копия не сохранена.")
            messagebox.showerror("Ошибка сохранения", str(exc), parent=self.root)
            return
        self.status.set(f"Копия сохранена. Исправлено отклонений: {len(changes)}.")


def run():
    root = tk.Tk()
    root.title("НормаДок")
    root.geometry("840x510")
    root.minsize(690, 390)
    NormaDocWindow(root)
    root.mainloop()
