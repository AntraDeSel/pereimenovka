import os
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from tkinterdnd2 import DND_FILES

from app.config_manager import ConfigManager
from app.excel_parser import ExcelParser
from app.processors import MainFilesProcessor, PreviewProcessor
from app.ui.audit_dialog import AuditDialog
from app.ui.clipboard import ClipboardHelper
from app.ui.excel_preview import ExcelPreviewDialog
from app.ui.tooltip import attach_tooltip, create_colored_button


class ProcessTab(ttk.Frame):
    """Вкладка запуска обработки с поддержкой перетаскивания файлов и папок."""

    def __init__(self, parent: ttk.Notebook, config_manager: ConfigManager):
        super().__init__(parent, padding=10)
        self.cfg = config_manager

        self.excel_path = tk.StringVar(value=self.cfg.config.get("excel_path", ""))
        self.files_dir = tk.StringVar(value=self.cfg.config.get("files_dir", ""))
        self.error_dir = tk.StringVar(value=self.cfg.config.get("error_dir", ""))
        self.preview_dir = tk.StringVar(value=self.cfg.config.get("preview_dir", ""))

        self.do_files = tk.BooleanVar(value=True)
        self.do_previews = tk.BooleanVar(value=True)
        self.dry_run = tk.BooleanVar(value=True)

        self._build_ui()
        self._update_run_button_appearance()

    def sync_to_config(self) -> None:
        self.cfg.config["excel_path"] = self.excel_path.get().strip()
        self.cfg.config["files_dir"] = self.files_dir.get().strip()
        self.cfg.config["error_dir"] = self.error_dir.get().strip()
        self.cfg.config["preview_dir"] = self.preview_dir.get().strip()

    def _build_ui(self) -> None:
        paths_frame = ttk.LabelFrame(self, text=" Пути (перетащите файлы/папки мышкой прямо в поля ниже) ", padding=10)
        paths_frame.pack(fill="x", pady=(0, 10))
        paths_frame.columnconfigure(1, weight=1)

        self.entry_excel = self._create_drop_row(
            paths_frame,
            0,
            "Таблица Excel (.xlsx):",
            self.excel_path,
            is_file=True,
            entry_tip="Путь к таблице расписания/таймингов (.xlsx). Можно перетащить файл сюда мышкой.",
        )
        self.entry_files = self._create_drop_row(
            paths_frame,
            1,
            "Папка с файлами (files):",
            self.files_dir,
            is_file=False,
            entry_tip="Папка с основными треками и видео участников (подпапки также сканируются).",
        )
        self.entry_error = self._create_drop_row(
            paths_frame,
            2,
            "Папка для ошибок (error_files):",
            self.error_dir,
            is_file=False,
            entry_tip="Сюда будут перемещены файлы с неверным форматом, без номера заявки или отсутствующие в Excel.",
        )
        self.entry_preview = self._create_drop_row(
            paths_frame,
            3,
            "Папка с превью (Preview):",
            self.preview_dir,
            is_file=False,
            entry_tip="Папка с картинками/превью выступлений. Имена синхронизируются по номеру заявки из Excel.",
        )

        opts_frame = ttk.LabelFrame(self, text=" Режим работы ", padding=10)
        opts_frame.pack(fill="x", pady=(0, 10))

        chk_files = ttk.Checkbutton(
            opts_frame,
            text="Переименовать основные файлы (files)",
            variable=self.do_files,
            command=self._toggle_inputs,
        )
        chk_files.grid(row=0, column=0, sticky="w", padx=(0, 25))
        attach_tooltip(chk_files, "Включить обработку основной папки с файлами выступлений и перемещение проблемных в карантин.")

        chk_prev = ttk.Checkbutton(
            opts_frame,
            text="Переименовать превью (Preview)",
            variable=self.do_previews,
            command=self._toggle_inputs,
        )
        chk_prev.grid(row=0, column=1, sticky="w")
        attach_tooltip(chk_prev, "Включить переименование файлов в папке превью по номерам заявок из таблицы Excel.")

        ttk.Separator(opts_frame, orient="horizontal").grid(row=1, column=0, columnspan=2, sticky="ew", pady=8)

        mode_row = ttk.Frame(opts_frame, style="Card.TFrame")
        mode_row.grid(row=2, column=0, columnspan=2, sticky="ew")

        chk_dry = ttk.Checkbutton(
            mode_row,
            text="ТЕСТОВЫЙ РЕЖИМ (безопасная проверка — файлы на диске НЕ изменяются)",
            variable=self.dry_run,
            command=self._update_run_button_appearance,
        )
        chk_dry.pack(side="left")
        attach_tooltip(
            chk_dry,
            "Когда галочка стоит — программа только покажет в журнале, как переименуются файлы.\n"
            "Снимите галочку, чтобы применить изменения на диске.",
        )

        self.mode_badge = tk.Label(
            mode_row,
            text="БЕЗОПАСНЫЙ ТЕСТ",
            font=("Segoe UI", 8, "bold"),
            padx=10,
            pady=3,
        )
        self.mode_badge.pack(side="right")

        btn_frame = ttk.Frame(self)
        btn_frame.pack(fill="x", pady=(0, 10))

        self.run_btn = create_colored_button(
            btn_frame,
            text="▶ ЗАПУСТИТЬ ТЕСТОВУЮ ПРОВЕРКУ",
            command=self._on_run_click,
            bg="#2563eb",
            hover_bg="#1d4ed8",
            font=("Segoe UI", 10, "bold"),
            pady=9,
        )
        self.run_btn.pack(side="left", fill="x", expand=True)
        attach_tooltip(
            self.run_btn,
            "Запустить разбор таблицы Excel и обработку выбранных папок.\n"
            "Синий цвет — безопасный тест; зелёный — реальное переименование.",
        )

        audit_btn = create_colored_button(
            btn_frame,
            text="🔍 Аудит файлов",
            command=self._open_audit_dialog,
            bg="#4f46e5",
            hover_bg="#4338ca",
            font=("Segoe UI", 10, "bold"),
            padx=16,
            pady=9,
        )
        audit_btn.pack(side="left", padx=(10, 0))
        attach_tooltip(
            audit_btn,
            "Открыть таблицу проверки комплектности: каким заявкам не хватает\n"
            "музыки, превью или у каких файлов неверное расширение.",
        )

        clear_btn = create_colored_button(
            btn_frame,
            text="Очистить журнал",
            command=self.clear_log,
            bg="#64748b",
            hover_bg="#475569",
            font=("Segoe UI", 9, "bold"),
            padx=14,
            pady=9,
        )
        clear_btn.pack(side="right", padx=(10, 0))
        attach_tooltip(clear_btn, "Очистить окно логов ниже перед новым запуском.")

        log_frame = ttk.LabelFrame(self, text=" Журнал выполнения ", padding=6)
        log_frame.pack(fill="both", expand=True)

        self.log_text = tk.Text(
            log_frame,
            wrap="word",
            font=("Consolas", 9),
            state="disabled",
            bg="#0f172a",
            fg="#e2e8f0",
            relief="flat",
            padx=8,
            pady=6,
        )
        ClipboardHelper.bind_text(self.log_text)
        scrollbar = ttk.Scrollbar(log_frame, orient="vertical", command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=scrollbar.set)

        scrollbar.pack(side="right", fill="y")
        self.log_text.pack(side="left", fill="both", expand=True)

        self.log_text.tag_config("info", foreground="#e2e8f0")
        self.log_text.tag_config("header", foreground="#60a5fa", font=("Consolas", 9, "bold"))
        self.log_text.tag_config("ok", foreground="#34d399")
        self.log_text.tag_config("warn", foreground="#fbbf24")
        self.log_text.tag_config("error", foreground="#f87171")

    def _update_run_button_appearance(self) -> None:
        if self.dry_run.get():
            self.run_btn.configure(
                text="▶ ЗАПУСТИТЬ ТЕСТОВУЮ ПРОВЕРКУ",
                bg="#2563eb",
                activebackground="#1d4ed8",
            )
            self.run_btn.bind("<Enter>", lambda _e: self.run_btn.configure(bg="#1d4ed8") if self.run_btn["state"] != "disabled" else None)
            self.run_btn.bind("<Leave>", lambda _e: self.run_btn.configure(bg="#2563eb") if self.run_btn["state"] != "disabled" else None)
            self.mode_badge.configure(text="БЕЗОПАСНЫЙ ТЕСТ", bg="#dbeafe", fg="#1e40af")
        else:
            self.run_btn.configure(
                text="⚡ ЗАПУСТИТЬ РЕАЛЬНОЕ ПЕРЕИМЕНОВАНИЕ",
                bg="#16a34a",
                activebackground="#15803d",
            )
            self.run_btn.bind("<Enter>", lambda _e: self.run_btn.configure(bg="#15803d") if self.run_btn["state"] != "disabled" else None)
            self.run_btn.bind("<Leave>", lambda _e: self.run_btn.configure(bg="#16a34a") if self.run_btn["state"] != "disabled" else None)
            self.mode_badge.configure(text="БОЕВОЙ РЕЖИМ (ИЗМЕНЕНИЕ ФАЙЛОВ)", bg="#dcfce7", fg="#166534")

    def _create_drop_row(
        self,
        parent: ttk.LabelFrame,
        row: int,
        label: str,
        var: tk.StringVar,
        is_file: bool,
        entry_tip: str,
    ) -> ttk.Entry:
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky="w", pady=4, padx=(0, 8))
        entry = ttk.Entry(parent, textvariable=var)
        entry.grid(row=row, column=1, sticky="ew", pady=4, padx=(0, 6))
        ClipboardHelper.bind_entry(entry)
        attach_tooltip(entry, entry_tip)

        entry.drop_target_register(DND_FILES)
        entry.dnd_bind("<<Drop>>", lambda e, v=var, f=is_file: self._on_drop(e, v, f))

        btn_box = ttk.Frame(parent, style="Card.TFrame")
        btn_box.grid(row=row, column=2, pady=4, sticky="ew")

        cmd = (lambda: self._browse_file(var)) if is_file else (lambda: self._browse_folder(var))
        browse_btn = create_colored_button(
            btn_box,
            text="Обзор...",
            command=cmd,
            bg="#475569",
            hover_bg="#334155",
            font=("Segoe UI", 9),
            padx=10,
            pady=4,
        )
        browse_btn.pack(side="left", fill="x", expand=True)
        attach_tooltip(browse_btn, "Выбрать " + ("файл Excel через проводник." if is_file else "папку через проводник."))

        if is_file:
            preview_btn = create_colored_button(
                btn_box,
                text="👁 Таблица",
                command=self._open_excel_preview,
                bg="#0284c7",
                hover_bg="#0369a1",
                font=("Segoe UI", 9, "bold"),
                padx=10,
                pady=4,
            )
            preview_btn.pack(side="left", padx=(5, 0))
            attach_tooltip(
                preview_btn,
                "Открыть предпросмотр выбранной Excel-таблицы,\n"
                "чтобы проверить буквы столбцов (№ заявки, название, код).",
            )

        return entry

    def _open_excel_preview(self) -> None:
        path = self.excel_path.get().strip()
        if not path or not os.path.isfile(path):
            messagebox.showwarning("Файл не выбран", "Сначала выберите или перетащите файл таблицы Excel (.xlsx)!")
            return

        highlighted = {}
        if self.cfg.config.get("fe_mode") == "excel":
            col_fe = self.cfg.config.get("col_fe", "").strip().upper()
            if col_fe:
                highlighted[col_fe] = "Код"
        highlighted[self.cfg.config.get("col_zay", "B").upper()] = "Заявка"
        highlighted[self.cfg.config.get("col_name", "C").upper()] = "Название"

        ExcelPreviewDialog(self, path, highlighted_cols=highlighted)

    def _open_audit_dialog(self) -> None:
        self._auto_fill_error_dir()
        self.sync_to_config()
        self.cfg.save_config()

        excel = self.excel_path.get().strip()
        if not excel or not os.path.isfile(excel):
            messagebox.showwarning("Файл не выбран", "Сначала выберите таблицу Excel (.xlsx)!")
            return

        f_dir = self.files_dir.get().strip()
        if not f_dir or not os.path.isdir(f_dir):
            messagebox.showwarning("Папка не выбрана", "Укажите корректную папку с основными файлами (files)!")
            return

        AuditDialog(
            parent=self,
            cfg=self.cfg,
            excel_path=excel,
            files_dir=f_dir,
            preview_dir=self.preview_dir.get().strip(),
            error_dir=self.error_dir.get().strip(),
        )

    def _toggle_inputs(self) -> None:
        files_state = "normal" if self.do_files.get() else "disabled"
        self.entry_files.configure(state=files_state)
        self.entry_error.configure(state=files_state)
        self.entry_preview.configure(state="normal" if self.do_previews.get() else "disabled")

    def _on_drop(self, event, target_var: tk.StringVar, expect_file: bool) -> None:
        raw = event.data.strip()
        if raw.startswith("{") and raw.endswith("}"):
            raw = raw[1:-1]
        path = os.path.normpath(raw.split("} {")[0])
        if (expect_file and os.path.isfile(path)) or (not expect_file and os.path.isdir(path)):
            target_var.set(path)
            self._auto_fill_error_dir()
            self.sync_to_config()
            self.cfg.save_config()
        else:
            messagebox.showwarning("Неверный объект", "Перетащите сюда " + ("файл .xlsx" if expect_file else "папку!"))

    def _browse_file(self, var: tk.StringVar) -> None:
        path = filedialog.askopenfilename(title="Выберите таблицу Excel", filetypes=[("Excel files", "*.xlsx *.xlsm")])
        if path:
            var.set(os.path.normpath(path))
            self.sync_to_config()
            self.cfg.save_config()

    def _browse_folder(self, var: tk.StringVar) -> None:
        path = filedialog.askdirectory(title="Выберите папку")
        if path:
            var.set(os.path.normpath(path))
            self._auto_fill_error_dir()
            self.sync_to_config()
            self.cfg.save_config()

    def _auto_fill_error_dir(self) -> None:
        f_dir = self.files_dir.get().strip()
        if f_dir and not self.error_dir.get().strip():
            self.error_dir.set(os.path.join(os.path.dirname(f_dir), "error_files"))

    def log(self, message: str, tag: str = "info") -> None:
        def _append():
            self.log_text.configure(state="normal")
            self.log_text.insert("end", message + "\n", tag)
            self.log_text.see("end")
            self.log_text.configure(state="disabled")
        self.after(0, _append)

    def clear_log(self) -> None:
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")

    def _on_run_click(self) -> None:
        self._auto_fill_error_dir()
        self.sync_to_config()
        self.cfg.save_config()

        if not self.do_files.get() and not self.do_previews.get():
            messagebox.showwarning("Внимание", "Выберите хотя бы одно действие (основные файлы или превью)!")
            return
        if not self.cfg.nominations:
            messagebox.showerror("Ошибка", "Справочник номинаций пуст! Заполните его на вкладке '2. Справочники и настройки'.")
            return

        excel = self.excel_path.get().strip()
        if not excel or not os.path.isfile(excel):
            messagebox.showerror("Ошибка", "Укажите корректный файл таблицы Excel (.xlsx)!")
            return
        if self.do_files.get() and not os.path.isdir(self.files_dir.get().strip()):
            messagebox.showerror("Ошибка", "Укажите корректную папку с основными файлами!")
            return
        if self.do_previews.get() and not os.path.isdir(self.preview_dir.get().strip()):
            messagebox.showerror("Ошибка", "Укажите корректную папку с превью!")
            return

        if not self.dry_run.get():
            if not messagebox.askyesno(
                "Подтверждение",
                "Тестовый режим ВЫКЛЮЧЕН.\nФайлы на диске будут реально переименованы.\n\nПродолжить?",
            ):
                return

        self.run_btn.configure(state="disabled")
        self.clear_log()
        threading.Thread(target=self._run_pipeline, daemon=True).start()

    def _run_pipeline(self) -> None:
        try:
            is_dry = self.dry_run.get()
            mode_str = "ТЕСТОВЫЙ ПРОГОН (без изменений)" if is_dry else "БОЕВОЙ РЕЖИМ (реальное переименование)"
            self.log(f"=== ЗАПУСК: {mode_str} ===", "header")

            parser = ExcelParser(
                nominations_dict=self.cfg.nominations,
                fe_mode=self.cfg.config.get("fe_mode", "auto"),
                col_fe=self.cfg.config.get("col_fe", ""),
                col_zay=self.cfg.config.get("col_zay", "B"),
                col_name=self.cfg.config.get("col_name", "C"),
                filename_template=self.cfg.config.get("filename_template", "{fe} {nom} № {zay} {name}"),
                fe_digits=int(self.cfg.config.get("fe_digits", 5)),
                logger=self.log,
            )
            rename_map = parser.parse(self.excel_path.get().strip())

            f_stats = {"ok": 0, "skipped_or_err": 0}
            if self.do_files.get():
                main_proc = MainFilesProcessor(
                    target_dir=self.files_dir.get().strip(),
                    rename_map=rename_map,
                    allowed_formats=self.cfg.formats,
                    dry_run=is_dry,
                    error_dir=self.error_dir.get().strip(),
                    logger=self.log,
                )
                f_stats = main_proc.process()

            p_stats = {"ok": 0, "skipped_or_err": 0}
            if self.do_previews.get():
                prev_proc = PreviewProcessor(
                    target_dir=self.preview_dir.get().strip(),
                    rename_map=rename_map,
                    dry_run=is_dry,
                    logger=self.log,
                )
                p_stats = prev_proc.process()

            self.log("\n" + "=" * 55, "header")
            self.log(" ИТОГИ ОБРАБОТКИ:", "header")
            if self.do_files.get():
                self.log(f"  • Основных файлов переименовано : {f_stats['ok']}", "ok")
                self.log(
                    f"  • Отправлено в карантин (ошибки): {f_stats['skipped_or_err']}",
                    "error" if f_stats["skipped_or_err"] else "info",
                )
            if self.do_previews.get():
                self.log(f"  • Превью переименовано          : {p_stats['ok']}", "ok")
                self.log(
                    f"  • Превью пропущено/ошибок       : {p_stats['skipped_or_err']}",
                    "warn" if p_stats["skipped_or_err"] else "info",
                )
            self.log("=" * 55, "header")
        except Exception as e:
            err_text = str(e)
            self.log(f"\n[КРИТИЧЕСКАЯ ОШИБКА]: {err_text}", "error")
            self.after(0, lambda msg=err_text: messagebox.showerror("Ошибка", msg))
        finally:
            self.after(0, lambda: self.run_btn.configure(state="normal"))