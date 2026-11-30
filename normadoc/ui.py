"""Окно приложения и диалоги выбора файлов."""

import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from . import profile
from .formatting import DocumentError, check_document, format_copy


class NormaDocWindow(ttk.Frame):
    def __init__(self, root: tk.Tk):
        super().__init__(root, padding=23)
        self.root = root
        self.source: Path | None = None
        self.file_text = tk.StringVar(value="Файл не выбран")
        self.status = tk.StringVar(value="Выберите документ в формате DOCX.")
        self.result = tk.StringVar(value="Результаты проверки")
        self._configure_theme()
        self._build()

    def _configure_theme(self):
        style = ttk.Style(self.root)
        style.theme_use("clam")
        style.configure("TFrame", background="#f7f8fa")
        style.configure("TLabel", background="#f7f8fa", foreground="#242e3a")
        style.configure("Heading.TLabel", font=("TkDefaultFont", 20, "bold"))
        style.configure("Result.TLabel", font=("TkDefaultFont", 11, "bold"))
        style.configure("TButton", padding=(10, 7))
        style.configure("Action.TButton", background="#245574", foreground="white")
        style.map(
            "Action.TButton",
            background=[("disabled", "#d9dfe5"), ("active", "#193f57")],
            foreground=[("disabled", "#65717d"), ("active", "white")],
        )
        style.configure("Treeview", rowheight=27, fieldbackground="white", background="white")
        style.configure("Treeview.Heading", padding=(7, 6), font=("TkDefaultFont", 10, "bold"))

    def _build(self):
        self.pack(fill="both", expand=True)
        self.columnconfigure(0, weight=1)
        self.rowconfigure(5, weight=1)

        ttk.Label(self, text="НормаДок", style="Heading.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(self, text="Проверка оформления курсовой работы").grid(
            row=1, column=0, sticky="w", pady=(1, 13)
        )
        ttk.Label(self, text=f"Профиль  {profile.PROFILE_NAME}").grid(row=2, column=0, sticky="w")

        source_row = ttk.Frame(self)
        source_row.grid(row=3, column=0, sticky="ew", pady=(9, 17))
        source_row.columnconfigure(0, weight=1)
        ttk.Entry(source_row, textvariable=self.file_text, state="readonly").grid(
            row=0, column=0, sticky="ew", ipady=5
        )
        ttk.Button(source_row, text="Выбрать файл…", command=self._choose).grid(
            row=0, column=1, padx=8
        )
        self.check_button = ttk.Button(source_row, text="Проверить", command=self._check)
        self.check_button.grid(row=0, column=2)
        self.check_button.state(["disabled"])

        ttk.Label(self, textvariable=self.result, style="Result.TLabel").grid(
            row=4, column=0, sticky="w", pady=(0, 7)
        )
        table = ttk.Frame(self)
        table.grid(row=5, column=0, sticky="nsew")
        table.rowconfigure(0, weight=1)
        table.columnconfigure(0, weight=1)
        self.results = ttk.Treeview(table, columns=("where", "what", "actual", "target"), show="headings")
        self.results.grid(row=0, column=0, sticky="nsew")
        for key, title, width in (
            ("where", "Место", 105),
            ("what", "Параметр", 190),
            ("actual", "Сейчас", 250),
            ("target", "Требуется", 240),
        ):
            self.results.heading(key, text=title, anchor="w")
            self.results.column(key, width=width, minwidth=83)
        self.results.tag_configure("even", background="#f0f4f7")
        scroll = ttk.Scrollbar(table, orient="vertical", command=self.results.yview)
        scroll.grid(row=0, column=1, sticky="ns")
        self.results.configure(yscrollcommand=scroll.set)

        footer = ttk.Frame(self)
        footer.grid(row=6, column=0, sticky="ew", pady=(13, 0))
        footer.columnconfigure(0, weight=1)
        ttk.Label(footer, textvariable=self.status, wraplength=480).grid(row=0, column=0, sticky="w")
        self.save_button = ttk.Button(
            footer, text="Исправить и сохранить…", style="Action.TButton", command=self._save
        )
        self.save_button.grid(row=0, column=1, sticky="e")
        self.save_button.state(["disabled"])

    def _choose(self):
        selected = filedialog.askopenfilename(
            parent=self.root, title="Выберите исходный документ", filetypes=[("Документы Word", "*.docx")]
        )
        if selected:
            self.set_source(Path(selected))

    def set_source(self, path: Path):
        """Отображает путь и сбрасывает предыдущую проверку."""
        self.source = path
        self.file_text.set(str(path))
        self.result.set("Результаты проверки")
        self.status.set("Документ выбран. Нажмите «Проверить».")
        self.results.delete(*self.results.get_children())
        self.check_button.state(["!disabled"])
        self.save_button.state(["disabled"])

    def _check(self):
        self.results.delete(*self.results.get_children())
        self.save_button.state(["disabled"])
        try:
            issues = check_document(self.source)
        except DocumentError as exc:
            self.result.set("Результаты проверки")
            self.status.set("Проверка остановлена.")
            messagebox.showerror("Ошибка проверки", str(exc), parent=self.root)
            return
        for index, issue in enumerate(issues):
            self.results.insert(
                "", "end",
                values=(issue.location, issue.parameter, issue.actual, issue.expected),
                tags=("even",) if index % 2 == 0 else (),
            )
        self.result.set(f"Найдено отклонений: {len(issues)}")
        if issues:
            self.save_button.state(["!disabled"])
            self.status.set("Можно сохранить документ с исправленным оформлением.")
        else:
            self.status.set("Документ соответствует проверенным правилам.")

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
        self.status.set(f"Копия сохранена: {target.name}. Исправлено отклонений: {len(changes)}.")


def run():
    root = tk.Tk()
    root.title("НормаДок")
    root.geometry("960x690")
    root.minsize(720, 470)
    NormaDocWindow(root)
    root.mainloop()
