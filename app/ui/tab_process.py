import json
import os
import shutil
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import List, Optional, Tuple

try:
    from tkinterdnd2 import DND_FILES
    HAS_DND = True
except ImportError:
    DND_FILES = None
    HAS_DND = False

from app.config_manager import ConfigManager
from app.excel_parser import ExcelParser
from app.processors import HistoryRecord, MainFilesProcessor, PreviewProcessor
from app.ui.clipboard import ClipboardHelper
from app.ui.excel_preview import ExcelPreviewDialog
from app.ui.theme import AppTheme


class ProcessTab(ttk.Frame):
    """Вкладка запуска обработки с поддержкой Drag&Drop, фильтрации лога и отката."""

    def __init__(self, parent: ttk.Notebook, config_manager: ConfigManager):
        super().__init__(parent, padding=12)
        self.cfg = config_manager
        self.history_path = os.path.join(self.cfg.base_dir, "last_rename_history.json")

        self.excel_path = tk.StringVar(value=self.cfg.config.get("excel_path", ""))
        self.files_dir = tk.StringVar(value=self.cfg.config.get("files_dir", ""))
        self.error_dir = tk.StringVar(value=self.cfg.config.get("error_dir", ""))
        self.preview_dir = tk.StringVar(value=self.cfg.config.get("preview_dir", ""))

        self.do_files = tk.BooleanVar(value=True)
        self.do_previews = tk.BooleanVar(value=True)
        self.dry_run = tk.BooleanVar(value=True)
        self.auto_gen_noms = tk.BooleanVar(value=True)
        self.log_filter = tk.StringVar(value="all")
        self.status_var = tk.StringVar(value="Готов к работе")

        self._log_buffer: List[Tuple[str, str]] = []
        self._build_ui()
        self._update_undo_state()

    def sync_to_config(self) -> None:
        self.cfg.config["excel_path"] = self.excel_path.get().strip()
        self.cfg.config["files_dir"] = self.files_dir.get().strip()
        self.cfg.config["error_dir"] = self.error_dir.get().strip()
        self.cfg.config["preview_dir"] = self.preview_dir.get().strip()

    def _build_ui(self) -> None:
        # 1. Карточка путей
        paths_frame = ttk.LabelFrame(self, text=" 1. Источники данных (перетащите файлы или папки мышкой) ", padding=10)
        paths_frame.pack(fill="x", pady=(0, 10))
        paths_frame.columnconfigure(1, weight=1)

        self._create_drop_row(paths_frame, 0, "Таблица Excel (.xlsx):", self.excel_path, is_file=True)
        self.files_widgets = self._create_drop_row(paths_frame, 1, "Папка с файлами (files):", self.files_dir, is_file=False)
        self.error_widgets = self._create_drop_row(paths_frame, 2, "Папка карантина (error_files):", self.error_dir, is_file=False)
        self.preview_widgets = self._create_drop_row(paths_frame, 3, "Папка с превью (Previev):", self.preview_dir, is_file=False)

        # 2. Карточка режимов
        opts_frame = ttk.LabelFrame(self, text=" 2. Параметры выполнения ", padding=10)
        opts_frame.pack(fill="x", pady=(0, 10))

        ttk.Checkbutton(
            opts_frame, text="Переименовать основные файлы (files)",
            variable=self.do_files, command=self._toggle_inputs
        ).grid(row=0, column=0, sticky="w", padx=(0, 25))

        ttk.Checkbutton(
            opts_frame, text="Переименовать превью (Previev)",
            variable=self.do_previews, command=self._toggle_inputs
        ).grid(row=0, column=1, sticky="w")

        ttk.Separator(opts_frame, orient="horizontal").grid(row=1, column=0, columnspan=2, sticky="ew", pady=8)

        ttk.Checkbutton(
            opts_frame, text="ТЕСТОВЫЙ РЕЖИМ (безопасная проверка — файлы на диске НЕ изменяются)",
            variable=self.dry_run
        ).grid(row=2, column=0, columnspan=2, sticky="w")

        ttk.Checkbutton(
            opts_frame,
            text="Автоматически создавать аббревиатуры для новых номинаций из Excel",
            variable=self.auto_gen_noms,
        ).grid(row=3, column=0, columnspan=2, sticky="w", pady=(4, 0))

        # 3. Панель действий
        btn_frame = ttk.Frame(self)
        btn_frame.pack(fill="x", pady=(0, 8))

        self.run_btn = ttk.Button(
            btn_frame, text="▶ ЗАПУСТИТЬ ОБРАБОТКУ", style="Primary.TButton", command=self._on_run_click
        )
        self.run_btn.pack(side="left", fill="x", expand=True)

        self.undo_btn = ttk.Button(btn_frame, text="↩ Откатить (Undo)", command=self._on_undo_click)
        self.undo_btn.pack(side="left", padx=(8, 0), fill="y")

        ttk.Button(btn_frame, text="📂 Карантин", command=self._open_error_folder).pack(side="left", padx=(8, 0), fill="y")
        ttk.Button(btn_frame, text="Очистить лог", command=self.clear_log).pack(side="right", padx=(8, 0), fill="y")

        # 4. Прогресс-бар
        prog_frame = ttk.Frame(self)
        prog_frame.pack(fill="x", pady=(0, 8))
        self.progress_bar = ttk.Progressbar(prog_frame, mode="determinate", maximum=100)
        self.progress_bar.pack(side="left", fill="x", expand=True, padx=(0, 10))
        ttk.Label(prog_frame, textvariable=self.status_var, style="Main.TLabel", width=26, anchor="e").pack(side="right")

        # 5. Журнал выполнения с фильтрами
        log_frame = ttk.LabelFrame(self, text=" Журнал выполнения ", padding=6)
        log_frame.pack(fill="both", expand=True)

        filter_bar = ttk.Frame(log_frame, style="Card.TFrame")
        filter_bar.pack(fill="x", pady=(0, 4))
        ttk.Label(filter_bar, text="Фильтр:", style="Muted.TLabel").pack(side="left", padx=(2, 8))
        for val, text in [("all", "Все записи"), ("error", "Только ошибки / карантин"), ("ok", "Только успешные")]:
            ttk.Radiobutton(
                filter_bar, text=text, value=val, variable=self.log_filter, command=self._rerender_log
            ).pack(side="left", padx=(0, 12))

        text_box = ttk.Frame(log_frame, style="Card.TFrame")
        text_box.pack(fill="both", expand=True)

        self.log_text = tk.Text(
            text_box,
            wrap="word",
            font=(AppTheme.FONT_MONO, 9),
            state="disabled",
            bg=AppTheme.LOG_BG,
            fg=AppTheme.LOG_FG,
            relief="flat",
            padx=8,
            pady=6,
        )
        scrollbar = ttk.Scrollbar(text_box, orient="vertical", command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=scrollbar.set)

        scrollbar.pack(side="right", fill="y")
        self.log_text.pack(side="left", fill="both", expand=True)

        self.log_text.tag_config("info", foreground="#C9D1D9")
        self.log_text.tag_config("header", foreground="#58A6FF", font=(AppTheme.FONT_MONO, 9, "bold"))
        self.log_text.tag_config("ok", foreground="#3FB950")
        self.log_text.tag_config("warn", foreground="#D29922")
        self.log_text.tag_config("error", foreground="#F85149")

    def _create_drop_row(
        self, parent: ttk.LabelFrame, row: int, label: str, var: tk.StringVar, is_file: bool
    ) -> Tuple[ttk.Entry, ttk.Button]:
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky="w", pady=4, padx=(0, 8))
        entry = ttk.Entry(parent, textvariable=var)
        entry.grid(row=row, column=1, sticky="ew", pady=4, padx=(0, 6))
        ClipboardHelper.bind_entry(entry)

        if HAS_DND:
            entry.drop_target_register(DND_FILES)
            entry.dnd_bind("<<Drop>>", lambda e, v=var, f=is_file, ent=entry: self._on_drop(e, v, f, ent))

        btn_box = ttk.Frame(parent, style="Card.TFrame")
        btn_box.grid(row=row, column=2, pady=4, sticky="ew")

        cmd = (lambda: self._browse_file(var)) if is_file else (lambda: self._browse_folder(var))
        browse_btn = ttk.Button(btn_box, text="Обзор...", width=9, command=cmd)
        browse_btn.pack(side="left", fill="x", expand=True)

        if is_file:
            ttk.Button(btn_box, text="Таблица 👁", width=11, command=self._open_excel_preview).pack(
                side="left", padx=(5, 0)
            )

        return entry, browse_btn

    def _toggle_inputs(self) -> None:
        f_state = "normal" if self.do_files.get() else "disabled"
        for w in (*self.files_widgets, *self.error_widgets):
            w.configure(state=f_state)

        p_state = "normal" if self.do_previews.get() else "disabled"
        for w in self.preview_widgets:
            w.configure(state=p_state)

    def _on_drop(self, event, target_var: tk.StringVar, expect_file: bool, entry: ttk.Entry) -> None:
        if str(entry.cget("state")) == "disabled":
            return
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

    def _open_excel_preview(self) -> None:
        path = self.excel_path.get().strip()
        if not path or not os.path.isfile(path):
            messagebox.showwarning("Файл не выбран", "Сначала выберите или перетащите файл таблицы Excel (.xlsx)!")
            return

        highlighted = {}
        col_fe = self.cfg.config.get("col_fe", "").strip().upper()
        if col_fe:
            highlighted[col_fe] = "5-значный код"

        c_zay = self.cfg.config.get("col_zay", "B").strip().upper()
        c_name = self.cfg.config.get("col_name", "C").strip().upper()
        if c_zay == c_name:
            highlighted[c_zay] = "Заявка + Название"
        else:
            highlighted[c_zay] = "Заявка"
            highlighted[c_name] = "Название"

        ExcelPreviewDialog(self, path, highlighted_cols=highlighted)

    def _open_error_folder(self) -> None:
        self._auto_fill_error_dir()
        err_path = self.error_dir.get().strip()
        if err_path and os.path.isdir(err_path):
            os.startfile(err_path)
        else:
            messagebox.showinfo("Карантин пуст", "Папка карантина ещё не создана или в ней нет файлов.")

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

    def _should_show_tag(self, tag: str) -> bool:
        flt = self.log_filter.get()
        if flt == "all":
            return True
        if flt == "error":
            return tag in ("error", "warn", "header")
        if flt == "ok":
            return tag in ("ok", "header")
        return True

    def log(self, message: str, tag: str = "info") -> None:
        def _append():
            self._log_buffer.append((message, tag))
            if self._should_show_tag(tag):
                self.log_text.configure(state="normal")
                self.log_text.insert("end", message + "\n", tag)
                self.log_text.see("end")
                self.log_text.configure(state="disabled")
        self.after(0, _append)

    def _rerender_log(self) -> None:
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        for msg, tag in self._log_buffer:
            if self._should_show_tag(tag):
                self.log_text.insert("end", msg + "\n", tag)
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def clear_log(self) -> None:
        self._log_buffer.clear()
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")
        self.progress_bar["value"] = 0
        self.status_var.set("Готов к работе")

    def _update_progress(self, current: int, total: int, stage: str) -> None:
        if total <= 0:
            return
        pct = int((current / total) * 100)
        self.after(0, lambda: (
            self.progress_bar.configure(value=pct),
            self.status_var.set(f"{stage}: {current}/{total} ({pct}%)"),
        ))

    def _update_undo_state(self) -> None:
        has_history = os.path.isfile(self.history_path)
        self.undo_btn.configure(state="normal" if has_history else "disabled")

    def _save_history(self, records: List[HistoryRecord]) -> None:
        if not records:
            return
        try:
            with open(self.history_path, "w", encoding="utf-8") as f:
                json.dump(records, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def _on_undo_click(self) -> None:
        if not os.path.isfile(self.history_path):
            return
        if not messagebox.askyesno("Откат изменений", "Вернуть файлы из последнего боевого запуска на исходные места?"):
            return
        try:
            with open(self.history_path, "r", encoding="utf-8") as f:
                records: List[HistoryRecord] = json.load(f)
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось прочитать журнал отката:\n{e}")
            return

        self.clear_log()
        self.log("=== ОТКАТ ПОСЛЕДНЕГО ПЕРЕИМЕНОВАНИЯ ===", "header")
        restored = 0
        for rec in reversed(records):
            old_p, new_p = rec.get("old", ""), rec.get("new", "")
            if new_p and os.path.exists(new_p) and not os.path.exists(old_p):
                try:
                    os.makedirs(os.path.dirname(old_p), exist_ok=True)
                    shutil.move(new_p, old_p)
                    self.log(f"  [ВОЗВРАТ] {os.path.basename(new_p)}  --->  {os.path.basename(old_p)}", "ok")
                    restored += 1
                except Exception as e:
                    self.log(f"  [Ошибка возврата] {os.path.basename(new_p)}: {e}", "error")

        os.remove(self.history_path)
        self._update_undo_state()
        self.log(f"\nВосстановлено файлов: {restored}", "header")

    def _on_run_click(self) -> None:
        self._auto_fill_error_dir()
        self.sync_to_config()
        self.cfg.save_config()

        if not self.do_files.get() and not self.do_previews.get():
            messagebox.showwarning("Внимание", "Выберите хотя бы одно действие (основные файлы или превью)!")
            return
        if not self.cfg.nominations and not self.auto_gen_noms.get():
            messagebox.showerror(
                "Ошибка",
                "Справочник номинаций пуст! Заполните его на вкладке '2. Справочники' или включите авто-генерацию.",
            )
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
                "Подтверждение", "Тестовый режим ВЫКЛЮЧЕН.\nФайлы на диске будут реально переименованы.\n\nПродолжить?"
            ):
                return

        self.run_btn.configure(state="disabled")
        self.undo_btn.configure(state="disabled")
        self.clear_log()
        threading.Thread(target=self._run_pipeline, daemon=True).start()

    def _refresh_dicts_tab_safe(self) -> None:
        try:
            top = self.winfo_toplevel()
            if hasattr(top, "tab_dicts"):
                top.tab_dicts._refresh_nom_tree()
        except Exception:
            pass

    def _run_pipeline(self) -> None:
        try:
            is_dry = self.dry_run.get()
            mode_str = "ТЕСТОВЫЙ ПРОГОН (без изменений)" if is_dry else "БОЕВОЙ РЕЖИМ (реальное переименование)"
            self.log(f"=== ЗАПУСК: {mode_str} ===", "header")
            self.after(0, lambda: self.status_var.set("Чтение Excel..."))

            def _save_generated_nom(phrase: str, code: str) -> None:
                self.cfg.set_nomination(phrase, code)
                self.after(0, self._refresh_dicts_tab_safe)

            try:
                fe_base_val = int(self.cfg.config.get("auto_fe_base", "10000"))
                fe_step_val = int(self.cfg.config.get("auto_fe_step", "100"))
            except ValueError:
                fe_base_val, fe_step_val = 10000, 100

            # --- Этап 1: Разбор таблицы Excel ---
            parser = ExcelParser(
                nominations_dict=self.cfg.nominations,
                col_fe=self.cfg.config.get("col_fe", ""),
                col_zay=self.cfg.config.get("col_zay", "B"),
                col_name=self.cfg.config.get("col_name", "C"),
                filename_template=self.cfg.config.get("filename_template", "{fe} {nom} № {zay} {name}"),
                auto_generate_noms=self.auto_gen_noms.get(),
                on_new_nomination=_save_generated_nom,
                sample_raw=self.cfg.config.get("sample_combined_raw", ""),
                sample_zay=self.cfg.config.get("sample_combined_zay", ""),
                sample_name=self.cfg.config.get("sample_combined_name", ""),
                auto_fe_enabled=bool(self.cfg.config.get("auto_fe_enabled", False)),
                auto_fe_base=fe_base_val,
                auto_fe_step=fe_step_val,
                auto_fe_increment=bool(self.cfg.config.get("auto_fe_increment", True)),
                logger=self.log,
            )

            rename_map = parser.parse(self.excel_path.get().strip())

            full_history: List[HistoryRecord] = []

            # --- Этап 2: Обработка основных файлов ---
            f_stats = {"ok": 0, "skipped_or_err": 0}
            main_proc: Optional[MainFilesProcessor] = None
            if self.do_files.get():
                main_proc = MainFilesProcessor(
                    target_dir=self.files_dir.get().strip(),
                    rename_map=rename_map,
                    allowed_formats=self.cfg.formats,
                    dry_run=is_dry,
                    error_dir=self.error_dir.get().strip(),
                    logger=self.log,
                    progress_cb=lambda c, t: self._update_progress(c, t, "Файлы"),
                )
                f_stats = main_proc.process()
                full_history.extend(main_proc.history)

            # --- Этап 3: Обработка превью ---
            p_stats = {"ok": 0, "skipped_or_err": 0}
            prev_proc: Optional[PreviewProcessor] = None
            if self.do_previews.get():
                prev_proc = PreviewProcessor(
                    target_dir=self.preview_dir.get().strip(),
                    rename_map=rename_map,
                    dry_run=is_dry,
                    logger=self.log,
                    progress_cb=lambda c, t: self._update_progress(c, t, "Превью"),
                )
                p_stats = prev_proc.process()
                full_history.extend(prev_proc.history)

            # --- Этап 4: Обратная сверка заявок из Excel ---
            self.log("\n--- Этап 4: Проверка полноты заявок из Excel ---", "header")
            all_excel_ids = sorted(parser.entries_info.keys())

            if self.do_files.get() and main_proc is not None:
                missing_main = [z for z in all_excel_ids if z not in main_proc.matched_ids]
                if missing_main:
                    self.log(f"  [!] Заявки БЕЗ основного файла ({len(missing_main)} шт.):", "warn")
                    for z_id in missing_main:
                        info = parser.entries_info[z_id]
                        z_str = str(z_id).zfill(3)
                        if z_id in main_proc.problem_ids:
                            detail = f"файл в карантине: {main_proc.problem_ids[z_id]}"
                            tag = "error"
                        elif info["error"]:
                            detail = f"ошибка таблицы: {info['error']}"
                            tag = "error"
                        else:
                            detail = "файл отсутствует в папке"
                            tag = "warn"
                        self.log(
                            f"      • № {z_str} (Блок {info['block']}, {info['nom'] or '???'}) «{info['name']}» — {detail}",
                            tag,
                        )
                else:
                    self.log("  [OK] Для всех заявок из Excel найдены основные файлы!", "ok")

            if self.do_previews.get() and prev_proc is not None:
                missing_prev = [z for z in all_excel_ids if z not in prev_proc.matched_ids]
                if missing_prev:
                    self.log(f"  [!] Заявки БЕЗ превью ({len(missing_prev)} шт.):", "warn")
                    for z_id in missing_prev:
                        info = parser.entries_info[z_id]
                        z_str = str(z_id).zfill(3)
                        reason = prev_proc.problem_ids.get(z_id, "превью отсутствует в папке")
                        self.log(
                            f"      • № {z_str} (Блок {info['block']}, {info['nom'] or '???'}) «{info['name']}» — {reason}",
                            "warn",
                        )
                else:
                    self.log("  [OK] Для всех заявок из Excel найдены файлы превью!", "ok")

            if not is_dry and full_history:
                self._save_history(full_history)

            # --- Итоги ---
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
            self.after(0, lambda: (self.progress_bar.configure(value=100), self.status_var.set("Завершено ✓")))

        except Exception as e:
            err_text = str(e)
            self.log(f"\n[КРИТИЧЕСКАЯ ОШИБКА]: {err_text}", "error")
            self.after(0, lambda: self.status_var.set("Ошибка выполнения"))
            self.after(0, lambda msg=err_text: messagebox.showerror("Ошибка", msg))
        finally:
            self.after(0, lambda: (self.run_btn.configure(state="normal"), self._update_undo_state()))