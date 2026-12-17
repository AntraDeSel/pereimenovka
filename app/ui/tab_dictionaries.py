import os
import re
import tkinter as tk
from tkinter import messagebox, ttk
import openpyxl
from openpyxl.utils import column_index_from_string

from app.combined_cell_parser import CombinedCellExtractor
from app.config_manager import ConfigManager
from app.nomination_generator import NominationGenerator
from app.text_utils import TextUtils
from app.ui.clipboard import ClipboardHelper
from app.ui.theme import AppTheme


class DictionariesTab(ttk.Frame):
    """Объединённая вкладка справочника номинаций, форматов, столбцов Excel и шаблона имени."""

    DEFAULT_TEMPLATE = "{fe} {nom} № {zay} {name}"

    def __init__(self, parent: ttk.Notebook, config_manager: ConfigManager):
        super().__init__(parent, padding=12)
        self.cfg = config_manager

        self.search_var = tk.StringVar()
        self.nom_count_var = tk.StringVar()

        self.col_fe = tk.StringVar(value=self.cfg.config.get("col_fe", ""))
        self.col_zay = tk.StringVar(value=self.cfg.config.get("col_zay", "B"))
        self.col_name = tk.StringVar(value=self.cfg.config.get("col_name", "C"))
        self.template_var = tk.StringVar(
            value=self.cfg.config.get("filename_template", self.DEFAULT_TEMPLATE)
        )
        self.preview_var = tk.StringVar()

        # Переменные для обучения на одной строке при совпадении столбцов
        self.sample_raw_var = tk.StringVar(value=self.cfg.config.get("sample_combined_raw", ""))
        self.sample_zay_var = tk.StringVar(value=self.cfg.config.get("sample_combined_zay", ""))
        self.sample_name_var = tk.StringVar(value=self.cfg.config.get("sample_combined_name", ""))
        self.sample_test_var = tk.StringVar()

        # Переменные для авто-генерации 5-значного кода по блоку (объявляем ДО _build_ui!)
        self.auto_fe_enabled = tk.BooleanVar(value=bool(self.cfg.config.get("auto_fe_enabled", False)))
        self.auto_fe_base = tk.StringVar(value=str(self.cfg.config.get("auto_fe_base", "10000")))
        self.auto_fe_step = tk.StringVar(value=str(self.cfg.config.get("auto_fe_step", "100")))
        self.auto_fe_increment = tk.BooleanVar(value=bool(self.cfg.config.get("auto_fe_increment", True)))
        self.auto_fe_preview_var = tk.StringVar()

        self._build_ui()
        self._update_template_preview()
        self._on_columns_changed()

    def _update_fe_preview(self) -> None:
        self._update_template_preview()
        if not self.auto_fe_enabled.get():
            self.auto_fe_preview_var.set("Авто-генерация выключена (берётся из столбца Excel)")
            return
        try:
            base = int(self.auto_fe_base.get().strip() or "10000")
            step = int(self.auto_fe_step.get().strip() or "100")
            inc = 1 if self.auto_fe_increment.get() else 0
            b1 = str(max(0, base + 1 * step + inc)).zfill(5)[-5:]
            b2 = str(max(0, base + 2 * step + inc)).zfill(5)[-5:]
            self.auto_fe_preview_var.set(f"Пример: 1 блок → {b1} | 2 блок → {b2}")
        except ValueError:
            self.auto_fe_preview_var.set("Введите целые числа в поля 'База' и 'Шаг'")

    def sync_to_config(self) -> None:
        self.cfg.config["col_fe"] = self.col_fe.get().strip().upper()
        self.cfg.config["col_zay"] = self.col_zay.get().strip().upper() or "B"
        self.cfg.config["col_name"] = self.col_name.get().strip().upper() or "C"
        self.cfg.config["filename_template"] = self.template_var.get().strip() or self.DEFAULT_TEMPLATE
        self.cfg.config["sample_combined_raw"] = self.sample_raw_var.get().strip()
        self.cfg.config["sample_combined_zay"] = self.sample_zay_var.get().strip()
        self.cfg.config["sample_combined_name"] = self.sample_name_var.get().strip()
        self.cfg.config["auto_fe_enabled"] = self.auto_fe_enabled.get()
        self.cfg.config["auto_fe_base"] = self.auto_fe_base.get().strip() or "10000"
        self.cfg.config["auto_fe_step"] = self.auto_fe_step.get().strip() or "100"
        self.cfg.config["auto_fe_increment"] = self.auto_fe_increment.get()

    def _build_ui(self) -> None:
        self.columnconfigure(0, weight=3)
        self.columnconfigure(1, weight=2)
        self.rowconfigure(0, weight=1)

        self._build_nominations_panel()
        self._build_right_panel()

    def _build_nominations_panel(self) -> None:
        left_frame = ttk.LabelFrame(self, text=" Справочник сокращений номинаций ", padding=10)
        left_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 10))

        search_bar = ttk.Frame(left_frame, style="Card.TFrame")
        search_bar.pack(fill="x", pady=(0, 6))

        ttk.Label(search_bar, text="🔍 Поиск:").pack(side="left", padx=(0, 6))
        search_entry = ttk.Entry(search_bar, textvariable=self.search_var)
        search_entry.pack(side="left", fill="x", expand=True)
        ClipboardHelper.bind_entry(search_entry)
        self.search_var.trace_add("write", lambda *_: self._refresh_nom_tree())

        ttk.Label(search_bar, textvariable=self.nom_count_var, style="Muted.TLabel").pack(side="right", padx=(8, 0))

        tree_container = ttk.Frame(left_frame, style="Card.TFrame")
        tree_container.pack(fill="both", expand=True, pady=(0, 8))

        self.nom_tree = ttk.Treeview(tree_container, columns=("phrase", "code"), show="headings", selectmode="browse")
        self.nom_tree.heading("phrase", text="Название номинации (как в Excel)")
        self.nom_tree.heading("code", text="Код")
        self.nom_tree.column("phrase", width=330)
        self.nom_tree.column("code", width=90, anchor="center")

        scroll = ttk.Scrollbar(tree_container, orient="vertical", command=self.nom_tree.yview)
        self.nom_tree.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        self.nom_tree.pack(side="left", fill="both", expand=True)

        self.nom_tree.bind("<<TreeviewSelect>>", self._on_nom_select)
        self.nom_tree.bind("<Control-KeyPress>", self._on_tree_keypress)
        self.nom_tree.bind("<Delete>", lambda _e: self._delete_nom())

        edit_frame = ttk.Frame(left_frame, style="Card.TFrame")
        edit_frame.pack(fill="x")
        edit_frame.columnconfigure(0, weight=1)

        ttk.Label(edit_frame, text="Название номинации:").grid(row=0, column=0, sticky="w")
        ttk.Label(edit_frame, text="Код:").grid(row=0, column=1, sticky="w", padx=(8, 0))

        self.phrase_entry = ttk.Entry(edit_frame)
        self.phrase_entry.grid(row=1, column=0, sticky="ew", pady=(2, 8))
        ClipboardHelper.bind_entry(self.phrase_entry)

        self.code_entry = ttk.Entry(edit_frame, width=10)
        self.code_entry.grid(row=1, column=1, sticky="ew", padx=(8, 0), pady=(2, 8))
        ClipboardHelper.bind_entry(self.code_entry)

        btn_row = ttk.Frame(edit_frame, style="Card.TFrame")
        btn_row.grid(row=2, column=0, columnspan=2, sticky="ew")

        ttk.Button(btn_row, text="Сохранить", command=self._save_nom).pack(side="left", fill="x", expand=True, padx=(0, 4))
        ttk.Button(btn_row, text="✨ Из Excel", command=self._auto_generate_from_excel).pack(side="left", padx=4)
        ttk.Button(btn_row, text="Из буфера", command=self._paste_bulk_noms).pack(side="left", padx=4)
        ttk.Button(btn_row, text="Удалить", command=self._delete_nom).pack(side="right", padx=(4, 0))

        self._refresh_nom_tree()

    def _refresh_nom_tree(self) -> None:
        self.nom_tree.delete(*self.nom_tree.get_children())
        query = self.search_var.get().strip().lower()
        shown = 0
        for k, v in sorted(self.cfg.nominations.items()):
            if not query or query in k or query in v.lower():
                self.nom_tree.insert("", "end", values=(k, v))
                shown += 1
        total = len(self.cfg.nominations)
        self.nom_count_var.set(f"{shown}/{total}" if query else f"Всего: {total}")

    def _on_nom_select(self, _event) -> None:
        sel = self.nom_tree.selection()
        if sel:
            vals = self.nom_tree.item(sel[0], "values")
            self.phrase_entry.delete(0, "end")
            self.phrase_entry.insert(0, vals[0])
            self.code_entry.delete(0, "end")
            self.code_entry.insert(0, vals[1])

    def _save_nom(self) -> None:
        phrase = self.phrase_entry.get().strip()
        code = self.code_entry.get().strip()
        if not phrase or not code:
            messagebox.showwarning("Внимание", "Заполните оба поля: название номинации и код!")
            return
        self.cfg.set_nomination(phrase, code)
        self._refresh_nom_tree()
        self.phrase_entry.delete(0, "end")
        self.code_entry.delete(0, "end")

    def _delete_nom(self) -> None:
        sel = self.nom_tree.selection()
        if not sel:
            return
        phrase = self.nom_tree.item(sel[0], "values")[0]
        self.cfg.remove_nomination(phrase)
        self._refresh_nom_tree()

    def _auto_generate_from_excel(self) -> None:
        excel_path = self.cfg.config.get("excel_path", "").strip()
        if not excel_path or not os.path.isfile(excel_path):
            messagebox.showwarning(
                "Таблица не выбрана",
                "Сначала выберите файл Excel (.xlsx) на вкладке '1. Обработка файлов'!",
            )
            return

        try:
            generator = NominationGenerator(self.cfg.nominations)
            new_pairs = generator.scan_excel_and_generate(
                excel_path=excel_path,
                col_zay=self.col_zay.get().strip() or "B",
                sheet_name=self.cfg.config.get("sheet_name", ""),
            )

        except Exception as e:
            messagebox.showerror("Ошибка анализа Excel", f"Не удалось проанализировать таблицу:\n{e}")
            return

        if not new_pairs:
            messagebox.showinfo(
                "Новых номинаций нет",
                "Все номинации из таблицы Excel уже присутствуют в справочнике!",
            )
            return

        preview_lines = "\n".join(f"• {phrase}  →  {code}" for phrase, code in new_pairs[:15])
        if len(new_pairs) > 15:
            preview_lines += f"\n... и ещё {len(new_pairs) - 15}"

        if messagebox.askyesno(
            "Найдены новые номинации",
            f"Система подобрала аббревиатуры для {len(new_pairs)} новых номинаций:\n\n"
            f"{preview_lines}\n\nДобавить их в справочник?",
        ):
            for phrase, code in new_pairs:
                self.cfg.nominations[phrase] = code
            self.cfg.save_nominations()
            self._refresh_nom_tree()
            messagebox.showinfo(
                "Готово",
                f"Добавлено номинаций: {len(new_pairs)}. Вы можете отредактировать любой код вручную.",
            )

    def _on_tree_keypress(self, event: tk.Event) -> "str | None":
        if event.keycode == 86:
            self._paste_bulk_noms()
            return "break"
        return None

    def _paste_bulk_noms(self) -> None:
        try:
            clip_text = self.clipboard_get()
        except tk.TclError:
            return

        added = 0
        for line in clip_text.splitlines():
            line = line.strip()
            if not line:
                continue
            parts = re.split(r"\t+|\s*[:=]\s*", line, maxsplit=1)
            if len(parts) == 2:
                clean_k = parts[0].strip().lower()
                clean_v = parts[1].strip().upper()
                if clean_k and clean_v:
                    self.cfg.nominations[clean_k] = clean_v
                    added += 1

        if added > 0:
            self.cfg.save_nominations()
            self._refresh_nom_tree()
            messagebox.showinfo("Импорт из буфера", f"Успешно добавлено/обновлено номинаций: {added}")
        else:
            messagebox.showwarning(
                "Формат буфера",
                "Не удалось распознать пары 'Номинация — Код'.\n"
                "Скопируйте два столбца из Excel или строки вида:\nОдиночное дефиле : ОД",
            )

    def _build_right_panel(self) -> None:
        right_container = ttk.Frame(self)
        right_container.grid(row=0, column=1, sticky="nsew")
        right_container.rowconfigure(0, weight=1)
        right_container.columnconfigure(0, weight=1)

        # 1. Разрешённые форматы (row=0)
        ext_frame = ttk.LabelFrame(right_container, text=" Разрешённые форматы ", padding=8)
        ext_frame.grid(row=0, column=0, sticky="nsew", pady=(0, 8))

        list_box_frame = ttk.Frame(ext_frame, style="Card.TFrame")
        list_box_frame.pack(fill="both", expand=True, pady=(0, 4))

        self.ext_listbox = tk.Listbox(
            list_box_frame,
            font=(AppTheme.FONT_MONO, 10),
            selectmode="browse",
            height=3,
            relief="solid",
            borderwidth=1,
            highlightthickness=0,
        )
        ext_scroll = ttk.Scrollbar(list_box_frame, orient="vertical", command=self.ext_listbox.yview)
        self.ext_listbox.configure(yscrollcommand=ext_scroll.set)
        ext_scroll.pack(side="right", fill="y")
        self.ext_listbox.pack(side="left", fill="both", expand=True)
        self.ext_listbox.bind("<Control-KeyPress>", self._on_listbox_keypress)
        self.ext_listbox.bind("<Delete>", lambda _e: self._del_ext())

        ttk.Label(ext_frame, text="Добавить форматы (через пробел или Ctrl+V):", style="Muted.TLabel").pack(anchor="w")
        self.new_ext_entry = ttk.Entry(ext_frame)
        self.new_ext_entry.pack(fill="x", pady=(2, 4))
        ClipboardHelper.bind_entry(self.new_ext_entry)

        ext_btns = ttk.Frame(ext_frame, style="Card.TFrame")
        ext_btns.pack(fill="x")
        ttk.Button(ext_btns, text="Добавить", command=self._add_ext).pack(side="left", fill="x", expand=True, padx=(0, 4))
        ttk.Button(ext_btns, text="Удалить", command=self._del_ext).pack(side="right", fill="x", expand=True, padx=(4, 0))

        self._refresh_ext_list()

        # 2. Столбцы Excel (row=1)
        col_frame = ttk.LabelFrame(right_container, text=" Столбцы таблицы Excel ", padding=8)
        col_frame.grid(row=1, column=0, sticky="ew", pady=(0, 8))

        ttk.Label(col_frame, text="5-значный номер (необяз.):").grid(row=0, column=0, sticky="w", pady=2)
        e_fe = ttk.Entry(col_frame, textvariable=self.col_fe, width=6, justify="center")
        e_fe.grid(row=0, column=1, padx=8, pady=2)
        ClipboardHelper.bind_entry(e_fe)

        ttk.Label(col_frame, text="Номер заявки (№):").grid(row=1, column=0, sticky="w", pady=2)
        e_zay = ttk.Entry(col_frame, textvariable=self.col_zay, width=6, justify="center")
        e_zay.grid(row=1, column=1, padx=8, pady=2)
        ClipboardHelper.bind_entry(e_zay)

        ttk.Label(col_frame, text="Название номера:").grid(row=2, column=0, sticky="w", pady=2)
        e_name = ttk.Entry(col_frame, textvariable=self.col_name, width=6, justify="center")
        e_name.grid(row=2, column=1, padx=8, pady=2)
        ClipboardHelper.bind_entry(e_name)

        self.col_fe.trace_add("write", lambda *_: self._update_template_preview())
        self.col_zay.trace_add("write", lambda *_: self._on_columns_changed())
        self.col_name.trace_add("write", lambda *_: self._on_columns_changed())

        # 2.1. Блок обучения при совпадении столбцов (row=2, показывается динамически)
        self.combined_frame = ttk.LabelFrame(
            right_container,
            text=" Разбор объединённой ячейки (по примеру) ",
            padding=8,
        )
        self.combined_frame.columnconfigure(1, weight=1)

        raw_hdr = ttk.Frame(self.combined_frame, style="Card.TFrame")
        raw_hdr.grid(row=0, column=0, columnspan=2, sticky="ew")
        ttk.Label(raw_hdr, text="1. Строка из таблицы:", style="Muted.TLabel").pack(side="left")
        ttk.Button(raw_hdr, text="Взять из Excel", width=14, command=self._load_sample_from_excel).pack(side="right")

        e_raw = ttk.Entry(self.combined_frame, textvariable=self.sample_raw_var)
        e_raw.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(2, 5))
        ClipboardHelper.bind_entry(e_raw)

        ttk.Label(self.combined_frame, text="2. Что здесь номер:").grid(row=2, column=0, sticky="w", pady=2, padx=(0, 6))
        e_szay = ttk.Entry(self.combined_frame, textvariable=self.sample_zay_var)
        e_szay.grid(row=2, column=1, sticky="ew", pady=2)
        ClipboardHelper.bind_entry(e_szay)

        ttk.Label(self.combined_frame, text="3. Что здесь название:").grid(row=3, column=0, sticky="w", pady=2, padx=(0, 6))
        e_sname = ttk.Entry(self.combined_frame, textvariable=self.sample_name_var)
        e_sname.grid(row=3, column=1, sticky="ew", pady=2)
        ClipboardHelper.bind_entry(e_sname)

        ttk.Label(
            self.combined_frame,
            textvariable=self.sample_test_var,
            font=(AppTheme.FONT_MONO, 8, "bold"),
            foreground=AppTheme.ACCENT,
            wraplength=310,
        ).grid(row=4, column=0, columnspan=2, sticky="w", pady=(4, 0))

        for var in (self.sample_raw_var, self.sample_zay_var, self.sample_name_var):
            var.trace_add("write", lambda *_: self._update_combined_preview())

        # 2.2. Блок авто-генерации 5-значного кода по номеру блока (row=3)
        fe_frame = ttk.LabelFrame(right_container, text=" Авто-генерация 5-значного кода (по блоку) ", padding=8)
        fe_frame.grid(row=3, column=0, sticky="ew", pady=(0, 8))

        ttk.Checkbutton(
            fe_frame,
            text="Генерировать {fe} по блоку (если столбец пуст)",
            variable=self.auto_fe_enabled,
            command=self._update_fe_preview,
        ).grid(row=0, column=0, columnspan=4, sticky="w", pady=(0, 4))

        ttk.Label(fe_frame, text="База:").grid(row=1, column=0, sticky="w")
        e_base = ttk.Entry(fe_frame, textvariable=self.auto_fe_base, width=7, justify="center")
        e_base.grid(row=1, column=1, padx=(4, 12))
        ClipboardHelper.bind_entry(e_base)

        ttk.Label(fe_frame, text="Шаг блока:").grid(row=1, column=2, sticky="w")
        e_step = ttk.Entry(fe_frame, textvariable=self.auto_fe_step, width=6, justify="center")
        e_step.grid(row=1, column=3, padx=(4, 0))
        ClipboardHelper.bind_entry(e_step)

        ttk.Checkbutton(
            fe_frame,
            text="Прибавлять порядковый номер внутри блока (+1, +2...)",
            variable=self.auto_fe_increment,
            command=self._update_fe_preview,
        ).grid(row=2, column=0, columnspan=4, sticky="w", pady=(4, 2))

        ttk.Label(
            fe_frame,
            textvariable=self.auto_fe_preview_var,
            font=(AppTheme.FONT_MONO, 8, "bold"),
            foreground=AppTheme.ACCENT,
        ).grid(row=3, column=0, columnspan=4, sticky="w")

        for v in (self.auto_fe_base, self.auto_fe_step):
            v.trace_add("write", lambda *_: self._update_fe_preview())

        self._update_fe_preview()

        # 3. Конструктор шаблона имени (row=4)
        tpl_frame = ttk.LabelFrame(right_container, text=" Конструктор имени файла ", padding=8)
        tpl_frame.grid(row=4, column=0, sticky="ew")

        ttk.Label(tpl_frame, text="Нажмите на тег для вставки в шаблон:", style="Muted.TLabel").pack(anchor="w")
        tags_bar = ttk.Frame(tpl_frame, style="Card.TFrame")
        tags_bar.pack(fill="x", pady=(3, 5))
        for tag_text in ["{fe}", "{nom}", "{zay}", "{name}"]:
            ttk.Button(
                tags_bar,
                text=f"+ {tag_text}",
                width=9,
                command=lambda t=tag_text: self._insert_template_tag(t),
            ).pack(side="left", padx=(0, 3))

        self.tpl_entry = ttk.Entry(tpl_frame, textvariable=self.template_var, font=(AppTheme.FONT_MONO, 9))
        self.tpl_entry.pack(fill="x", pady=(0, 6))
        ClipboardHelper.bind_entry(self.tpl_entry)
        self.template_var.trace_add("write", lambda *_: self._update_template_preview())

        ttk.Label(tpl_frame, text="Пример итогового файла:", style="Muted.TLabel").pack(anchor="w")
        preview_lbl = ttk.Label(
            tpl_frame,
            textvariable=self.preview_var,
            font=(AppTheme.FONT_MONO, 9, "bold"),
            foreground=AppTheme.SUCCESS,
            wraplength=310,
        )
        preview_lbl.pack(anchor="w", pady=(2, 6))

        tpl_btns = ttk.Frame(tpl_frame, style="Card.TFrame")
        tpl_btns.pack(fill="x")
        ttk.Button(tpl_btns, text="Сохранить настройки", style="Primary.TButton", command=self._save_all_settings).pack(
            side="left", fill="x", expand=True, padx=(0, 4)
        )
        ttk.Button(tpl_btns, text="Сброс", width=8, command=self._reset_template).pack(side="right", fill="y")

    def _on_columns_changed(self) -> None:
        c_zay = self.col_zay.get().strip().upper()
        c_name = self.col_name.get().strip().upper()
        if c_zay and c_zay == c_name:
            self.combined_frame.grid(row=2, column=0, sticky="ew", pady=(0, 8))
            self._update_combined_preview()
        else:
            self.combined_frame.grid_remove()

    def _load_sample_from_excel(self) -> None:
        excel_path = self.cfg.config.get("excel_path", "").strip()
        if not excel_path or not os.path.isfile(excel_path):
            messagebox.showwarning("Файл не выбран", "Сначала выберите таблицу Excel на вкладке '1. Обработка файлов'!")
            return

        col_letter = self.col_zay.get().strip().upper() or "B"
        try:
            col_idx = column_index_from_string(col_letter) - 1
            wb = openpyxl.load_workbook(excel_path, data_only=True, read_only=True)
            try:
                sheet = wb.active
                for row in sheet.iter_rows(values_only=True):
                    if col_idx < len(row) and row[col_idx] is not None:
                        val = re.sub(r"\s+", " ", str(row[col_idx])).strip()
                        if re.search(r"\d+", val) and re.search(r"[а-яёa-z]{3,}", val, re.I):
                            if not re.search(r"\bблок\b", val, re.I):
                                self.sample_raw_var.set(val)
                                m_num = re.search(r"\d+", val)
                                if m_num and not self.sample_zay_var.get().strip():
                                    self.sample_zay_var.set(m_num.group(0))
                                return
                messagebox.showinfo(
                    "Не найдено",
                    f"В столбце {col_letter} не найдено строк, содержащих одновременно номер и текст.",
                )
            finally:
                wb.close()
        except Exception as e:
            messagebox.showerror("Ошибка чтения Excel", str(e))

    def _update_combined_preview(self) -> None:
        raw = self.sample_raw_var.get().strip()
        szay = self.sample_zay_var.get().strip()
        sname = self.sample_name_var.get().strip()
        if not raw or not szay:
            self.sample_test_var.set("Укажите строку-пример и выделите в ней номер и название.")
            return
        extractor = CombinedCellExtractor(sample_raw=raw, sample_zay=szay, sample_name=sname)
        parsed_num, parsed_name = extractor.extract(raw)
        if parsed_num is not None:
            self.sample_test_var.set(f"Проверка: № = {str(parsed_num).zfill(3)} | Название = '{parsed_name}'")
        else:
            self.sample_test_var.set(
                "Не удалось сопоставить пример. Проверьте, что номер и название взяты точно из строки."
            )

    def _insert_template_tag(self, tag: str) -> None:
        self.tpl_entry.insert(tk.INSERT, tag)
        self.tpl_entry.focus_set()

    def _reset_template(self) -> None:
        self.template_var.set(self.DEFAULT_TEMPLATE)

    def _update_template_preview(self) -> None:
        has_fe = bool(self.col_fe.get().strip()) or self.auto_fe_enabled.get()
        sample_fe = "10101" if has_fe else ""
        preview_base = TextUtils.format_filename_template(
            template=self.template_var.get(),
            fe=sample_fe,
            nom="ОД",
            zay="015",
            name="Название выступления",
        )
        self.preview_var.set(f"{preview_base}.mp3")

    def _refresh_ext_list(self) -> None:
        self.ext_listbox.delete(0, "end")
        for ext in self.cfg.formats:
            self.ext_listbox.insert("end", ext)

    def _add_ext(self) -> None:
        raw = self.new_ext_entry.get().strip()
        if not raw:
            return
        items = re.split(r"[\s,;]+", raw)
        self.cfg.add_formats(items)
        self._refresh_ext_list()
        self.new_ext_entry.delete(0, "end")

    def _del_ext(self) -> None:
        sel = self.ext_listbox.curselection()
        if not sel:
            return
        ext = self.ext_listbox.get(sel[0])
        self.cfg.remove_format(ext)
        self._refresh_ext_list()

    def _on_listbox_keypress(self, event: tk.Event) -> "str | None":
        if event.keycode == 86:
            try:
                clip_text = self.clipboard_get()
                items = re.split(r"[\s,;]+", clip_text.strip())
                self.cfg.add_formats(items)
                self._refresh_ext_list()
            except tk.TclError:
                pass
            return "break"
        return None

    def _save_all_settings(self) -> None:
        self.sync_to_config()
        self.cfg.save_config()
        messagebox.showinfo("Сохранено", "Настройки столбцов и шаблон имени успешно сохранены!")