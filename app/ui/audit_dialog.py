import os
import tkinter as tk
from dataclasses import dataclass, field
from tkinter import messagebox, ttk
from typing import Dict, List, Set

from app.config_manager import ConfigManager
from app.excel_parser import ExcelParser, ZayavkaRecord
from app.text_utils import TextUtils
from app.ui.tooltip import attach_tooltip, create_colored_button


@dataclass
class AuditRow:
    zay_num: int
    zay_padded: str
    fe_code: str
    nom_code: str
    name: str
    status_tag: str          # "ok" | "missing_music" | "bad_file" | "missing_preview"
    status_label: str
    music_files: List[str] = field(default_factory=list)
    preview_files: List[str] = field(default_factory=list)
    details: str = ""


class AuditDialog(tk.Toplevel):
    """Окно проверки комплектности файлов (музыка/видео и превью) по таблице Excel."""

    def __init__(
        self,
        parent: tk.Misc,
        cfg: ConfigManager,
        excel_path: str,
        files_dir: str,
        preview_dir: str,
        error_dir: str,
    ):
        super().__init__(parent)
        self.cfg = cfg
        self.excel_path = excel_path
        self.files_dir = files_dir
        self.preview_dir = preview_dir
        self.error_dir = error_dir or (
            os.path.join(os.path.dirname(files_dir), "error_files") if files_dir else ""
        )

        self.check_preview_var = tk.BooleanVar(value=bool(preview_dir and os.path.isdir(preview_dir)))
        self.filter_var = tk.StringVar(value="all")
        self.search_var = tk.StringVar()
        self.all_rows: List[AuditRow] = []

        self.title(f"Аудит файлов и превью — {os.path.basename(excel_path)}")
        self.geometry("1150x660")
        self.minsize(900, 500)
        self.transient(parent)
        self.grab_set()

        self._build_ui()
        self.run_audit()

    def _build_ui(self) -> None:
        # Верхняя панель параметров
        top_bar = ttk.Frame(self, padding=(12, 10))
        top_bar.pack(fill="x")

        chk_prev = ttk.Checkbutton(
            top_bar,
            text="Проверять наличие картинок / превью",
            variable=self.check_preview_var,
            command=self.run_audit,
        )
        chk_prev.pack(side="left", padx=(0, 15))
        attach_tooltip(
            chk_prev,
            "Включите, если к каждой заявке в папке превью должна быть картинка.\n"
            "Заявки без картинки будут подсвечены синим цветом.",
        )

        btn_refresh = create_colored_button(
            top_bar,
            text="↻ Перепроверить папки",
            command=self.run_audit,
            bg="#2563eb",
            hover_bg="#1d4ed8",
            padx=12,
            pady=4,
        )
        btn_refresh.pack(side="left", padx=(0, 15))

        ttk.Label(top_bar, text="Поиск:").pack(side="left", padx=(0, 4))
        search_entry = ttk.Entry(top_bar, textvariable=self.search_var, width=22)
        search_entry.pack(side="left")
        self.search_var.trace_add("write", lambda *_: self._apply_filter())

        ttk.Button(top_bar, text="Закрыть", command=self.destroy).pack(side="right")

        # Панель фильтров и легенда цветов
        filter_bar = ttk.Frame(self, padding=(12, 0, 12, 8))
        filter_bar.pack(fill="x")

        filters = [
            ("all", "Все записи"),
            ("problems", "Только проблемы"),
            ("missing_music", "Нет музыки / файла"),
            ("bad_file", "Проблема с файлом"),
            ("missing_preview", "Нет картинки"),
        ]
        for val, text in filters:
            rb = ttk.Radiobutton(
                filter_bar,
                text=text,
                value=val,
                variable=self.filter_var,
                command=self._apply_filter,
            )
            rb.pack(side="left", padx=(0, 12))

        # Цветовая легенда справа
        legend_frame = ttk.Frame(filter_bar)
        legend_frame.pack(side="right")

        for bg_col, fg_col, label_txt in [
            ("#fee2e2", "#991b1b", " Красный: нет музыки / ошибка Excel "),
            ("#fef3c7", "#92400e", " Жёлтый: неверный формат / дубль "),
            ("#dbeafe", "#1e40af", " Синий: нет картинки "),
        ]:
            lbl = tk.Label(
                legend_frame,
                text=label_txt,
                bg=bg_col,
                fg=fg_col,
                font=("Segoe UI", 8, "bold"),
                padx=6,
                pady=2,
            )
            lbl.pack(side="left", padx=(6, 0))

        # Сводка статистики
        self.summary_label = ttk.Label(self, text="", font=("Segoe UI", 9, "bold"), padding=(12, 0, 12, 6))
        self.summary_label.pack(anchor="w")

        # Таблица результатов
        table_frame = ttk.Frame(self, padding=(12, 0, 12, 12))
        table_frame.pack(fill="both", expand=True)

        cols = ("zay", "fe", "nom", "name", "status", "music", "preview", "details")
        self.tree = ttk.Treeview(table_frame, columns=cols, show="headings", selectmode="browse")

        headings = {
            "zay": ("№", 60, "center"),
            "fe": ("Код", 75, "center"),
            "nom": ("Ном.", 65, "center"),
            "name": ("Название номера (Excel)", 230, "w"),
            "status": ("Статус", 155, "w"),
            "music": ("Файл выступления", 220, "w"),
            "preview": ("Превью / картинка", 190, "w"),
            "details": ("Комментарий / причина", 260, "w"),
        }
        for col_id, (title, width, anchor) in headings.items():
            self.tree.heading(col_id, text=title)
            self.tree.column(col_id, width=width, minwidth=45, anchor=anchor, stretch=False)

        y_scroll = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        x_scroll = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)

        y_scroll.pack(side="right", fill="y")
        x_scroll.pack(side="bottom", fill="x")
        self.tree.pack(side="left", fill="both", expand=True)

        # Цветовые теги строк
        self.tree.tag_configure("ok", background="#ffffff", foreground="#111827")
        self.tree.tag_configure("missing_music", background="#fee2e2", foreground="#7f1d1d")
        self.tree.tag_configure("bad_file", background="#fef3c7", foreground="#78350f")
        self.tree.tag_configure("missing_preview", background="#dbeafe", foreground="#1e3a8a")

    def _scan_main_files(self) -> Dict[int, List[tuple[str, bool]]]:
        """Возвращает {zay_id: [(имя_файла, валиден_ли_формат), ...]}."""
        found: Dict[int, List[tuple[str, bool]]] = {}
        if not self.files_dir or not os.path.isdir(self.files_dir):
            return found

        allowed_exts: Set[str] = {
            ext.strip().lower() if ext.strip().startswith(".") else f".{ext.strip().lower()}"
            for ext in self.cfg.formats
        }
        abs_err = os.path.abspath(self.error_dir) if self.error_dir else ""

        for root, _, files in os.walk(self.files_dir):
            if abs_err and os.path.abspath(root).startswith(abs_err):
                continue
            for filename in files:
                name_part, ext = os.path.splitext(filename)
                zay_id = TextUtils.extract_main_zayavka_id(name_part)
                if zay_id is not None:
                    is_valid_ext = ext.lower() in allowed_exts
                    found.setdefault(zay_id, []).append((filename, is_valid_ext))
        return found

    def _scan_preview_files(self) -> Dict[int, List[str]]:
        """Возвращает {zay_id: [имя_превью, ...]}."""
        found: Dict[int, List[str]] = {}
        if not self.preview_dir or not os.path.isdir(self.preview_dir):
            return found

        for root, _, files in os.walk(self.preview_dir):
            for filename in files:
                name_part, _ = os.path.splitext(filename)
                zay_id = TextUtils.extract_preview_id(name_part)
                if zay_id is not None:
                    found.setdefault(zay_id, []).append(filename)
        return found

    def run_audit(self) -> None:
        if self.check_preview_var.get() and (not self.preview_dir or not os.path.isdir(self.preview_dir)):
            messagebox.showwarning(
                "Папка превью не задана",
                "Галочка проверки картинок включена, но папка с превью не указана или не существует.\n"
                "Укажите папку превью на главной вкладке или снимите галочку.",
                parent=self,
            )
            self.check_preview_var.set(False)

        try:
            parser = ExcelParser(
                nominations_dict=self.cfg.nominations,
                col_fe=self.cfg.config.get("col_fe", ""),
                col_zay=self.cfg.config.get("col_zay", "B"),
                col_name=self.cfg.config.get("col_name", "C"),
                filename_template=self.cfg.config.get("filename_template", "{fe} {nom} № {zay} {name}"),
                fe_digits=self.cfg.config.get("fe_digits", "{block}{sub:02d}{num:02d}"),
            )
            records: Dict[int, ZayavkaRecord] = parser.parse_detailed(self.excel_path)
        except Exception as exc:
            messagebox.showerror("Ошибка чтения Excel", str(exc), parent=self)
            self.destroy()
            return

        main_map = self._scan_main_files()
        prev_map = self._scan_preview_files() if self.check_preview_var.get() else {}
        check_prev = self.check_preview_var.get()

        rows: List[AuditRow] = []
        counts = {"ok": 0, "missing_music": 0, "bad_file": 0, "missing_preview": 0}

        for zay_id in sorted(records.keys()):
            rec = records[zay_id]
            m_items = main_map.get(zay_id, [])
            p_items = prev_map.get(zay_id, [])

            valid_music = [fn for fn, ok in m_items if ok]
            invalid_music = [fn for fn, ok in m_items if not ok]

            if rec.error_msg:
                tag = "missing_music"
                status = "Ошибка в Excel"
                details = rec.error_msg
            elif not m_items:
                tag = "missing_music"
                status = "Нет музыки / файла"
                details = "В папке files не найден файл для этой заявки"
            elif invalid_music and not valid_music:
                tag = "bad_file"
                status = "Проблема с файлом"
                details = f"Недопустимый формат файла: {', '.join(invalid_music)}"
            elif len(valid_music) > 1 or invalid_music:
                tag = "bad_file"
                status = "Проблема с файлом"
                details = f"Найдено несколько файлов ({len(m_items)} шт.) — возможен конфликт/дубль"
            elif check_prev and not p_items:
                tag = "missing_preview"
                status = "Нет картинки"
                details = "Музыка на месте, но в папке превью отсутствует картинка"
            else:
                tag = "ok"
                status = "Всё в порядке"
                details = "Готово к переименованию"

            counts[tag] += 1
            rows.append(
                AuditRow(
                    zay_num=rec.zay_num,
                    zay_padded=rec.zay_padded,
                    fe_code=rec.fe_code or "—",
                    nom_code=rec.nom_code or "—",
                    name=rec.raw_name,
                    status_tag=tag,
                    status_label=status,
                    music_files=[fn for fn, _ in m_items],
                    preview_files=p_items,
                    details=details,
                )
            )

        self.all_rows = rows
        self.summary_label.configure(
            text=(
                f"Всего заявок в Excel: {len(rows)}   |   "
                f"OK: {counts['ok']}   |   "
                f"Нет музыки / ошибки Excel: {counts['missing_music']}   |   "
                f"Проблема с файлом: {counts['bad_file']}   |   "
                f"Нет картинки: {counts['missing_preview']}"
            )
        )
        self._apply_filter()

    def _apply_filter(self) -> None:
        for item in self.tree.get_children():
            self.tree.delete(item)
        flt = self.filter_var.get()
        query = self.search_var.get().strip().lower()
        for row in self.all_rows:
            if flt == "problems" and row.status_tag == "ok":
                continue
            if flt in ("missing_music", "bad_file", "missing_preview") and row.status_tag != flt:
                continue
            if query:
                haystack = f"{row.zay_padded} {row.fe_code} {row.nom_code} {row.name} {row.details}".lower()
                if query not in haystack:
                    continue
            music_txt = ", ".join(row.music_files) if row.music_files else "—"
            prev_txt = (
                (", ".join(row.preview_files) if row.preview_files else "—")
                if self.check_preview_var.get()
                else "(откл.)"
            )
            self.tree.insert(
                "",
                "end",
                values=(
                    row.zay_padded,
                    row.fe_code,
                    row.nom_code,
                    row.name,
                    row.status_label,
                    music_txt,
                    prev_txt,
                    row.details,
                ),
                tags=(row.status_tag,),
            )