import re
import tkinter as tk
from tkinter import messagebox, ttk
from app.config_manager import ConfigManager
from app.excel_parser import ExcelParser
from app.text_utils import TextUtils
from app.ui.clipboard import ClipboardHelper
from app.ui.tooltip import attach_tooltip, create_colored_button


class DictionariesTab(ttk.Frame):
    """Объединённая вкладка справочника номинаций, форматов, столбцов Excel и шаблона имени."""

    DEFAULT_TEMPLATE_WITH_FE = "{fe} {nom} № {zay} {name}"
    DEFAULT_TEMPLATE_NO_FE = "{nom} № {zay} {name}"
    DEFAULT_FE_DIGITS = 5

    def __init__(self, parent: ttk.Notebook, config_manager: ConfigManager):
        super().__init__(parent, padding=10)
        self.cfg = config_manager

        self.fe_mode_var = tk.StringVar(value=self.cfg.config.get("fe_mode", "auto"))
        self.col_fe = tk.StringVar(value=self.cfg.config.get("col_fe", ""))
        self.col_zay = tk.StringVar(value=self.cfg.config.get("col_zay", "B"))
        self.col_name = tk.StringVar(value=self.cfg.config.get("col_name", "C"))
        self.fe_digits_var = tk.IntVar(value=int(self.cfg.config.get("fe_digits", self.DEFAULT_FE_DIGITS)))
        self.template_var = tk.StringVar(
            value=self.cfg.config.get("filename_template", self.DEFAULT_TEMPLATE_WITH_FE)
        )
        self.preview_var = tk.StringVar()

        self._build_ui()
        self._on_fe_mode_change(initial=True)

    def sync_to_config(self) -> None:
        self.cfg.config["fe_mode"] = self.fe_mode_var.get()
        self.cfg.config["col_fe"] = self.col_fe.get().strip().upper()
        self.cfg.config["col_zay"] = self.col_zay.get().strip().upper() or "B"
        self.cfg.config["col_name"] = self.col_name.get().strip().upper() or "C"
        self.cfg.config["fe_digits"] = int(self.fe_digits_var.get() or self.DEFAULT_FE_DIGITS)
        self.cfg.config["filename_template"] = self.template_var.get().strip() or self.DEFAULT_TEMPLATE_NO_FE

    def _build_ui(self) -> None:
        self.columnconfigure(0, weight=3)
        self.columnconfigure(1, weight=2)
        self.rowconfigure(0, weight=1)

        self._build_nominations_panel()
        self._build_right_panel()

    # ==========================================
    # ЛЕВАЯ ПАНЕЛЬ: СПРАВОЧНИК НОМИНАЦИЙ
    # ==========================================
    def _build_nominations_panel(self) -> None:
        left_frame = ttk.LabelFrame(self, text=" Справочник сокращений номинаций (регистр не важен) ", padding=10)
        left_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 10))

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
        attach_tooltip(
            self.nom_tree,
            "Кликните по строке, чтобы отредактировать её ниже.\n"
            "Можно нажать Ctrl+V прямо по таблице, чтобы вставить список из Excel.",
        )

        edit_frame = ttk.Frame(left_frame, style="Card.TFrame")
        edit_frame.pack(fill="x")
        edit_frame.columnconfigure(0, weight=1)

        ttk.Label(edit_frame, text="Название номинации:").grid(row=0, column=0, sticky="w")
        ttk.Label(edit_frame, text="Код:").grid(row=0, column=1, sticky="w", padx=(8, 0))

        self.phrase_entry = ttk.Entry(edit_frame)
        self.phrase_entry.grid(row=1, column=0, sticky="ew", pady=(2, 8))
        ClipboardHelper.bind_entry(self.phrase_entry)
        attach_tooltip(self.phrase_entry, "Фраза заголовка из Excel, например: 'Одиночное дефиле классическое' (без слова 'блок').")

        self.code_entry = ttk.Entry(edit_frame, width=10)
        self.code_entry.grid(row=1, column=1, sticky="ew", padx=(8, 0), pady=(2, 8))
        ClipboardHelper.bind_entry(self.code_entry)
        attach_tooltip(self.code_entry, "Короткий буквенный код номинации для имени файла, например: ОДН, COV, ВОК.")

        btn_row = ttk.Frame(edit_frame, style="Card.TFrame")
        btn_row.grid(row=2, column=0, columnspan=2, sticky="ew")

        btn_save_nom = create_colored_button(
            btn_row,
            text="✓ Сохранить запись",
            command=self._save_nom,
            bg="#16a34a",
            hover_bg="#15803d",
            padx=10,
            pady=5,
        )
        btn_save_nom.pack(side="left", fill="x", expand=True, padx=(0, 4))
        attach_tooltip(btn_save_nom, "Добавить новую номинацию в справочник или обновить выбранную.")

        btn_paste_nom = create_colored_button(
            btn_row,
            text="📋 Из буфера (Ctrl+V)",
            command=self._paste_bulk_noms,
            bg="#4f46e5",
            hover_bg="#4338ca",
            padx=10,
            pady=5,
        )
        btn_paste_nom.pack(side="left", padx=4)
        attach_tooltip(
            btn_paste_nom,
            "Массовый импорт из буфера обмена.\n"
            "Скопируйте два столбца из Excel (Название и Код) или строки вида 'Дефиле : ОД'.",
        )

        btn_del_nom = create_colored_button(
            btn_row,
            text="✕ Удалить",
            command=self._delete_nom,
            bg="#dc2626",
            hover_bg="#b91c1c",
            padx=10,
            pady=5,
        )
        btn_del_nom.pack(side="right", padx=(4, 0))
        attach_tooltip(btn_del_nom, "Удалить выбранную в таблице номинацию из справочника.")

        self._refresh_nom_tree()

    def _refresh_nom_tree(self) -> None:
        for item in self.nom_tree.get_children():
            self.nom_tree.delete(item)
        for k, v in sorted(self.cfg.nominations.items()):
            self.nom_tree.insert("", "end", values=(k, v))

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

    def _on_tree_keypress(self, event: tk.Event) -> str | None:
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
            if len(parts) == 2 and parts[0].strip() and parts[1].strip():
                self.cfg.set_nomination(parts[0], parts[1])
                added += 1

        if added > 0:
            self._refresh_nom_tree()
            messagebox.showinfo("Импорт из буфера", f"Успешно добавлено/обновлено номинаций: {added}")
        else:
            messagebox.showwarning(
                "Формат буфера",
                "Не удалось распознать пары 'Номинация — Код'.\n"
                "Скопируйте два столбца из Excel или строки вида:\nОдиночное дефиле : ОД",
            )

    # ==========================================
    # ПРАВАЯ ПАНЕЛЬ: ФОРМАТЫ, СТОЛБЦЫ И ШАБЛОН ИМЕНИ
    # ==========================================
    def _build_right_panel(self) -> None:
        right_container = ttk.Frame(self)
        right_container.grid(row=0, column=1, sticky="nsew")
        right_container.rowconfigure(0, weight=1)
        right_container.columnconfigure(0, weight=1)

        # 1. Блок расширений
        ext_frame = ttk.LabelFrame(right_container, text=" Разрешённые форматы ", padding=8)
        ext_frame.grid(row=0, column=0, sticky="nsew", pady=(0, 8))

        list_box_frame = ttk.Frame(ext_frame, style="Card.TFrame")
        list_box_frame.pack(fill="both", expand=True, pady=(0, 6))

        self.ext_listbox = tk.Listbox(
            list_box_frame,
            font=("Consolas", 10),
            selectmode="browse",
            height=3,
            bg="#f8fafc",
            relief="solid",
            bd=1,
        )
        ext_scroll = ttk.Scrollbar(list_box_frame, orient="vertical", command=self.ext_listbox.yview)
        self.ext_listbox.configure(yscrollcommand=ext_scroll.set)
        ext_scroll.pack(side="right", fill="y")
        self.ext_listbox.pack(side="left", fill="both", expand=True)
        self.ext_listbox.bind("<Control-KeyPress>", self._on_listbox_keypress)
        attach_tooltip(self.ext_listbox, "Список допустимых расширений. Файлы других форматов попадут в папку карантина.")

        ttk.Label(ext_frame, text="Добавить форматы (через пробел или Ctrl+V):").pack(anchor="w")
        self.new_ext_entry = ttk.Entry(ext_frame)
        self.new_ext_entry.pack(fill="x", pady=(2, 6))
        ClipboardHelper.bind_entry(self.new_ext_entry)

        ext_btns = ttk.Frame(ext_frame, style="Card.TFrame")
        ext_btns.pack(fill="x")

        btn_add_ext = create_colored_button(
            ext_btns,
            text="+ Добавить",
            command=self._add_ext,
            bg="#2563eb",
            hover_bg="#1d4ed8",
            padx=8,
            pady=4,
        )
        btn_add_ext.pack(side="left", fill="x", expand=True, padx=(0, 4))

        btn_del_ext = create_colored_button(
            ext_btns,
            text="✕ Удалить",
            command=self._del_ext,
            bg="#dc2626",
            hover_bg="#b91c1c",
            padx=8,
            pady=4,
        )
        btn_del_ext.pack(side="right", fill="x", expand=True, padx=(4, 0))

        self._refresh_ext_list()

        # 2. Блок режима кода выступления {fe}
        fe_frame = ttk.LabelFrame(right_container, text=" Код выступления {fe} ", padding=8)
        fe_frame.grid(row=1, column=0, sticky="ew", pady=(0, 8))

        modes = [
            ("auto", "Генерировать автоматически (по блокам и порядку)"),
            ("excel", "Брать готовый код из столбца таблицы Excel"),
            ("none", "Не использовать код выступления (без {fe})"),
        ]
        for val, text in modes:
            rb = ttk.Radiobutton(
                fe_frame,
                text=text,
                value=val,
                variable=self.fe_mode_var,
                command=self._on_fe_mode_change,
            )
            rb.pack(anchor="w", pady=1)

        fe_params_row = ttk.Frame(fe_frame, style="Card.TFrame")
        fe_params_row.pack(fill="x", pady=(6, 0))

        self.lbl_col_fe = ttk.Label(fe_params_row, text="Столбец кода:")
        self.lbl_col_fe.pack(side="left")
        self.entry_col_fe = ttk.Entry(fe_params_row, textvariable=self.col_fe, width=5, justify="center")
        self.entry_col_fe.pack(side="left", padx=(4, 14))
        ClipboardHelper.bind_entry(self.entry_col_fe)

        self.lbl_digits = ttk.Label(fe_params_row, text="Цифр (авто):")
        self.lbl_digits.pack(side="left")
        self.digits_combo = ttk.Combobox(
            fe_params_row,
            textvariable=self.fe_digits_var,
            values=[3, 4, 5, 6, 7, 8],
            state="readonly",
            width=4,
            justify="center",
        )
        self.digits_combo.pack(side="left", padx=(4, 0))
        self.digits_combo.bind("<<ComboboxSelected>>", lambda _e: self._update_template_preview())

        # 3. Блок основных столбцов Excel
        col_frame = ttk.LabelFrame(right_container, text=" Основные столбцы таблицы Excel ", padding=8)
        col_frame.grid(row=2, column=0, sticky="ew", pady=(0, 8))

        ttk.Label(col_frame, text="Номер заявки (№, вкл. римские):").grid(row=0, column=0, sticky="w", pady=2)
        e_zay = ttk.Entry(col_frame, textvariable=self.col_zay, width=6, justify="center")
        e_zay.grid(row=0, column=1, sticky="w", padx=8, pady=2)
        ClipboardHelper.bind_entry(e_zay)

        ttk.Label(col_frame, text="Название номера:").grid(row=1, column=0, sticky="w", pady=2)
        e_name = ttk.Entry(col_frame, textvariable=self.col_name, width=6, justify="center")
        e_name.grid(row=1, column=1, sticky="w", padx=8, pady=2)
        ClipboardHelper.bind_entry(e_name)

        # 4. Конструктор шаблона имени файла
        tpl_frame = ttk.LabelFrame(right_container, text=" Конструктор имени файла ", padding=8)
        tpl_frame.grid(row=3, column=0, sticky="ew")

        tags_bar = ttk.Frame(tpl_frame, style="Card.TFrame")
        tags_bar.pack(fill="x", pady=(0, 5))

        for tag_text, hint in [
            ("{fe}", "Вставить тег кода выступления"),
            ("{nom}", "Вставить тег кода номинации (например, ОД)"),
            ("{zay}", "Вставить тег трёхзначного номера заявки (например, 015)"),
            ("{name}", "Вставить тег названия выступления из Excel"),
        ]:
            tag_btn = create_colored_button(
                tags_bar,
                text=f"+ {tag_text}",
                command=lambda t=tag_text: self._insert_template_tag(t),
                bg="#0284c7",
                hover_bg="#0369a1",
                font=("Consolas", 8, "bold"),
                padx=6,
                pady=2,
            )
            tag_btn.pack(side="left", padx=(0, 4))
            attach_tooltip(tag_btn, hint)

        self.tpl_entry = ttk.Entry(tpl_frame, textvariable=self.template_var, font=("Consolas", 9))
        self.tpl_entry.pack(fill="x", pady=(0, 5))
        ClipboardHelper.bind_entry(self.tpl_entry)
        self.template_var.trace_add("write", lambda *_: self._update_template_preview())

        ttk.Label(tpl_frame, text="Пример итогового имени файла:", style="Muted.TLabel").pack(anchor="w")
        preview_lbl = ttk.Label(
            tpl_frame,
            textvariable=self.preview_var,
            font=("Consolas", 9, "bold"),
            foreground="#0f766e",
            wraplength=330,
        )
        preview_lbl.pack(anchor="w", pady=(2, 8))

        tpl_btns = ttk.Frame(tpl_frame, style="Card.TFrame")
        tpl_btns.pack(fill="x")

        btn_save_cfg = create_colored_button(
            tpl_btns,
            text="💾 Сохранить настройки",
            command=self._save_all_settings,
            bg="#16a34a",
            hover_bg="#15803d",
            padx=10,
            pady=5,
        )
        btn_save_cfg.pack(side="left", fill="x", expand=True, padx=(0, 4))

        btn_reset_tpl = create_colored_button(
            tpl_btns,
            text="↺ Сброс",
            command=self._reset_template,
            bg="#64748b",
            hover_bg="#475569",
            padx=8,
            pady=5,
        )
        btn_reset_tpl.pack(side="right")

    def _on_fe_mode_change(self, initial: bool = False) -> None:
        mode = self.fe_mode_var.get()
        self.entry_col_fe.configure(state="normal" if mode == "excel" else "disabled")
        self.digits_combo.configure(state="readonly" if mode == "auto" else "disabled")

        if not initial:
            cur_tpl = self.template_var.get().strip()
            if mode == "none" and "{fe}" in cur_tpl.lower():
                cleaned = re.sub(r"{fe}\s*", "", cur_tpl, flags=re.IGNORECASE).strip()
                self.template_var.set(cleaned or self.DEFAULT_TEMPLATE_NO_FE)
            elif mode in ("auto", "excel") and "{fe}" not in cur_tpl.lower():
                self.template_var.set(f"{{fe}} {cur_tpl}".strip())

        self._update_template_preview()

    def _insert_template_tag(self, tag: str) -> None:
        self.tpl_entry.insert(tk.INSERT, tag)
        self.tpl_entry.focus_set()

    def _reset_template(self) -> None:
        mode = self.fe_mode_var.get()
        self.template_var.set(self.DEFAULT_TEMPLATE_NO_FE if mode == "none" else self.DEFAULT_TEMPLATE_WITH_FE)
        self.fe_digits_var.set(self.DEFAULT_FE_DIGITS)
        self._update_template_preview()

    def _update_template_preview(self) -> None:
        mode = self.fe_mode_var.get()
        if mode == "auto":
            sample_fe = TextUtils.format_fe_code(block=1, sub=1, num=1, digits=int(self.fe_digits_var.get() or 5))
        elif mode == "excel":
            sample_fe = "A-101"
        else:
            sample_fe = ""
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

    def _on_listbox_keypress(self, event: tk.Event) -> str | None:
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
        mode = self.fe_mode_var.get()
        try:
            col_fe_clean = ExcelParser._clean_col_letter(self.col_fe.get(), "Столбец кода выступления")
            if mode == "excel" and not col_fe_clean:
                messagebox.showerror("Не указан столбец", "Укажите букву столбца Excel, из которого нужно брать код выступления!")
                return
            ExcelParser._clean_col_letter(self.col_zay.get() or "B", "Столбец номера заявки")
            ExcelParser._clean_col_letter(self.col_name.get() or "C", "Столбец названия номера")
        except ValueError as exc:
            messagebox.showerror("Некорректный столбец Excel", str(exc))
            return

        self.sync_to_config()
        self.cfg.save_config()
        messagebox.showinfo("Сохранено", "Настройки успешно сохранены!")