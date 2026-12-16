import os
import tkinter as tk
from tkinter import messagebox, ttk
from typing import Dict, Optional
import openpyxl
from openpyxl.utils import get_column_letter


class ExcelPreviewDialog(tk.Toplevel):
    """Модальное окно для визуального предпросмотра листов и столбцов таблицы Excel."""

    MAX_PREVIEW_ROWS = 300  # Ограничение строк для мгновенной отрисовки

    def __init__(self, parent: tk.Misc, excel_path: str, highlighted_cols: Optional[Dict[str, str]] = None):
        super().__init__(parent)
        self.excel_path = excel_path
        self.highlighted_cols = highlighted_cols or {}
        self.wb: Optional[openpyxl.Workbook] = None

        self.title(f"Предпросмотр таблицы — {os.path.basename(excel_path)}")
        self.geometry("950x580")
        self.minsize(700, 420)
        self.transient(parent)
        self.grab_set()

        self._build_ui()
        self._load_workbook()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    def _build_ui(self) -> None:
        # Верхняя панель управления
        top_bar = ttk.Frame(self, padding=(10, 8))
        top_bar.pack(fill="x")

        ttk.Label(top_bar, text="Лист книги:").pack(side="left", padx=(0, 6))
        self.sheet_var = tk.StringVar()
        self.sheet_combo = ttk.Combobox(top_bar, textvariable=self.sheet_var, state="readonly", width=28)
        self.sheet_combo.pack(side="left", padx=(0, 15))
        self.sheet_combo.bind("<<ComboboxSelected>>", lambda _e: self._render_sheet())

        self.info_label = ttk.Label(top_bar, text="", foreground="#555555")
        self.info_label.pack(side="left")

        ttk.Button(top_bar, text="Закрыть", command=self._on_close).pack(side="right")

        # Подсказка по привязанным столбцам
        if self.highlighted_cols:
            legend_text = "Привязанные столбцы:  " + "   |   ".join(
                f"[{col}] — {desc}" for col, desc in self.highlighted_cols.items()
            )
            legend_lbl = ttk.Label(self, text=legend_text, foreground="#1f6feb", padding=(10, 0, 10, 6))
            legend_lbl.pack(anchor="w")

        # Контейнер таблицы со скроллбарами
        table_frame = ttk.Frame(self, padding=(10, 0, 10, 10))
        table_frame.pack(fill="both", expand=True)

        self.tree = ttk.Treeview(table_frame, show="headings", selectmode="browse")
        y_scroll = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        x_scroll = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)

        y_scroll.pack(side="right", fill="y")
        x_scroll.pack(side="bottom", fill="x")
        self.tree.pack(side="left", fill="both", expand=True)

        self.tree.tag_configure("odd", background="#f7f9fc")
        self.tree.tag_configure("even", background="#ffffff")

    def _load_workbook(self) -> None:
        try:
            self.wb = openpyxl.load_workbook(self.excel_path, data_only=True, read_only=True)
            sheets = self.wb.sheetnames
            if not sheets:
                raise ValueError("В книге Excel нет ни одного листа.")
            self.sheet_combo["values"] = sheets
            self.sheet_var.set(sheets[0])
            self._render_sheet()
        except Exception as e:
            messagebox.showerror("Ошибка чтения Excel", f"Не удалось открыть файл:\n{e}", parent=self)
            self._on_close()

    def _render_sheet(self) -> None:
        if not self.wb:
            return

        sheet_name = self.sheet_var.get()
        sheet = self.wb[sheet_name]

        # Очищаем старую таблицу
        for item in self.tree.get_children():
            self.tree.delete(item)

        rows_data = []
        max_cols = 0
        for row_idx, row in enumerate(sheet.iter_rows(values_only=True), start=1):
            if row_idx > self.MAX_PREVIEW_ROWS:
                break
            row_list = ["" if val is None else str(val).replace("\n", " ").strip() for val in row]
            # Обрезаем пустые ячейки справа
            while row_list and row_list[-1] == "":
                row_list.pop()
            max_cols = max(max_cols, len(row_list))
            rows_data.append((row_idx, row_list))

        max_cols = max(max_cols, 1)
        col_ids = ["row_num"] + [get_column_letter(i) for i in range(1, max_cols + 1)]
        self.tree["columns"] = col_ids

        # Настройка колонки номеров строк
        self.tree.heading("row_num", text="№")
        self.tree.column("row_num", width=48, minwidth=40, anchor="center", stretch=False)

        # Настройка колонок A, B, C...
        for i in range(1, max_cols + 1):
            letter = get_column_letter(i)
            header_title = f"{letter} ({self.highlighted_cols[letter]})" if letter in self.highlighted_cols else letter
            col_width = 220 if letter in self.highlighted_cols else 140
            self.tree.heading(letter, text=header_title)
            self.tree.column(letter, width=col_width, minwidth=80, anchor="w", stretch=False)

        for idx, (row_num, cells) in enumerate(rows_data):
            padded_cells = cells + [""] * (max_cols - len(cells))
            tag = "even" if idx % 2 == 0 else "odd"
            self.tree.insert("", "end", values=[row_num] + padded_cells, tags=(tag,))

        total_rows = sheet.max_row or len(rows_data)
        shown_note = f" (показаны первые {self.MAX_PREVIEW_ROWS})" if total_rows > self.MAX_PREVIEW_ROWS else ""
        self.info_label.configure(text=f"Строк в листе: {total_rows}{shown_note} | Столбцов: {max_cols}")

    def _on_close(self) -> None:
        if self.wb:
            try:
                self.wb.close()
            except Exception:
                pass
        self.destroy()
