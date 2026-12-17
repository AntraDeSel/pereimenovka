import os
import shutil
from abc import ABC, abstractmethod
from typing import Callable, Dict, Iterable, List, Optional, Set, Tuple
from app.text_utils import TextUtils

LogCallback = Callable[[str, str], None]
ProgressCallback = Callable[[int, int], None]
RenameMap = Dict[int, Tuple[Optional[str], Optional[str]]]
HistoryRecord = Dict[str, str]
IncidentRecord = Dict[str, str]


class BaseFileProcessor(ABC):
    """Абстрактный базовый класс для обработчиков папок."""

    def __init__(
        self,
        target_dir: str,
        rename_map: RenameMap,
        dry_run: bool,
        logger: Optional[LogCallback] = None,
        progress_cb: Optional[ProgressCallback] = None,
    ):
        self.target_dir = target_dir
        self.rename_map = rename_map
        self.dry_run = dry_run
        self.logger = logger or (lambda msg, tag="info": None)
        self.progress_cb = progress_cb or (lambda cur, total: None)
        self.stats = {"ok": 0, "skipped_or_err": 0}
        self.history: List[HistoryRecord] = []
        self.matched_ids: Set[int] = set()
        self.problem_ids: Dict[int, str] = {}
        self.incidents: List[IncidentRecord] = []

    @staticmethod
    def _is_same_path(path_a: str, path_b: str) -> bool:
        return os.path.normcase(os.path.abspath(path_a)) == os.path.normcase(os.path.abspath(path_b))

    @abstractmethod
    def process(self) -> Dict[str, int]:
        pass


class MainFilesProcessor(BaseFileProcessor):
    """Переименовывает основные файлы выступлений и отправляет проблемные в папку карантина."""

    def __init__(
        self,
        target_dir: str,
        rename_map: RenameMap,
        allowed_formats: List[str],
        dry_run: bool,
        error_dir: Optional[str] = None,
        known_nom_codes: Optional[Iterable[str]] = None,
        logger: Optional[LogCallback] = None,
        progress_cb: Optional[ProgressCallback] = None,
    ):
        super().__init__(target_dir, rename_map, dry_run, logger, progress_cb)
        self.allowed_exts: Set[str] = {
            ext.strip().lower() if ext.strip().startswith(".") else f".{ext.strip().lower()}"
            for ext in allowed_formats
        }
        self.known_nom_codes = set(known_nom_codes) if known_nom_codes else set()
        clean_err = error_dir.strip() if error_dir else ""
        self.error_dir = clean_err if clean_err else os.path.join(os.path.dirname(target_dir), "error_files")

    def _move_to_error(
        self,
        file_path: str,
        filename: str,
        reason: str,
        folder_label: str,
        zay_id: Optional[int] = None,
    ) -> None:
        self.logger(f"  [КАРАНТИН -> {os.path.basename(self.error_dir)}] {folder_label}{filename} | {reason}", "error")
        self.stats["skipped_or_err"] += 1
        self.incidents.append({
            "stage": "Основные файлы (Карантин)",
            "zay": str(zay_id).zfill(3) if zay_id is not None else "—",
            "file": f"{folder_label}{filename}",
            "reason": reason,
        })
        if zay_id is not None:
            self.problem_ids[zay_id] = f"{filename} ({reason})"

        if self.dry_run:
            return

        os.makedirs(self.error_dir, exist_ok=True)
        dest_path = os.path.join(self.error_dir, filename)
        if os.path.exists(dest_path):
            base, ext = os.path.splitext(filename)
            counter = 1
            while os.path.exists(dest_path):
                dest_path = os.path.join(self.error_dir, f"{base}_{counter}{ext}")
                counter += 1
        try:
            shutil.move(file_path, dest_path)
            self.history.append({"old": file_path, "new": dest_path, "type": "quarantine"})
        except Exception as e:
            self.logger(f"  [Ошибка перемещения] {filename}: {e}", "error")

    def process(self) -> Dict[str, int]:
        self.logger("\n--- Этап 2: Обработка основных файлов ---", "header")
        self.logger(f"  Папка для проблемных файлов: {self.error_dir}", "info")

        all_files = []
        abs_error_dir = os.path.abspath(self.error_dir)
        for root, _, files in os.walk(self.target_dir):
            abs_root = os.path.abspath(root)
            try:
                if os.path.commonpath([abs_root, abs_error_dir]) == abs_error_dir:
                    continue
            except ValueError:
                pass
            for filename in files:
                all_files.append((root, filename))

        total = len(all_files)
        for idx, (root, filename) in enumerate(all_files, start=1):
            self.progress_cb(idx, total)
            old_path = os.path.join(root, filename)
            name_part, ext = os.path.splitext(filename)
            rel_dir = os.path.relpath(root, self.target_dir)
            folder_label = "" if rel_dir == "." else f"[{rel_dir}] "

            zay_id = TextUtils.extract_main_zayavka_id(name_part, known_codes=self.known_nom_codes)

            try:
                if os.path.getsize(old_path) == 0:
                    self._move_to_error(old_path, filename, "Пустой файл (0 байт)", folder_label, zay_id)
                    continue
            except OSError:
                pass

            if ext.lower() not in self.allowed_exts:
                self._move_to_error(old_path, filename, f"Недопустимый формат ({ext or 'нет'})", folder_label, zay_id)
                continue

            if zay_id is None:
                self._move_to_error(old_path, filename, "Не найден номер заявки в имени", folder_label, None)
                continue

            if zay_id not in self.rename_map:
                self._move_to_error(old_path, filename, f"Заявка № {zay_id} не найдена в Excel", folder_label, zay_id)
                continue

            new_base_name, excel_err = self.rename_map[zay_id]
            if excel_err or not new_base_name:
                self._move_to_error(old_path, filename, excel_err or "Ошибка данных Excel", folder_label, zay_id)
                continue

            new_filename = f"{new_base_name}{ext}"
            new_path = os.path.join(root, new_filename)

            if self._is_same_path(old_path, new_path):
                self.matched_ids.add(zay_id)
                continue

            if os.path.exists(new_path):
                self._move_to_error(old_path, filename, f"Конфликт: '{new_filename}' уже существует", folder_label, zay_id)
                continue

            prefix = "[ТЕСТ] " if self.dry_run else "[OK]   "
            self.logger(f"  {prefix}{folder_label}{filename}  --->  {new_filename}", "ok")
            self.stats["ok"] += 1
            self.matched_ids.add(zay_id)

            if not self.dry_run:
                try:
                    os.rename(old_path, new_path)
                    self.history.append({"old": old_path, "new": new_path, "type": "rename"})
                except Exception as e:
                    self.stats["ok"] -= 1
                    self.matched_ids.discard(zay_id)
                    self._move_to_error(old_path, filename, f"Ошибка ОС: {e}", folder_label, zay_id)

        return self.stats


class PreviewProcessor(BaseFileProcessor):
    """Синхронизирует имена превью с данными заявок из Excel."""

    def process(self) -> Dict[str, int]:
        self.logger("\n--- Этап 3: Обработка превью ---", "header")
        valid_map = {z_id: name for z_id, (name, err) in self.rename_map.items() if name and not err}

        all_files = []
        for root, _, files in os.walk(self.target_dir):
            for filename in files:
                all_files.append((root, filename))

        total = len(all_files)
        for idx, (root, filename) in enumerate(all_files, start=1):
            self.progress_cb(idx, total)
            old_path = os.path.join(root, filename)
            name_part, ext = os.path.splitext(filename)
            rel_dir = os.path.relpath(root, self.target_dir)
            folder_label = "" if rel_dir == "." else f"[{rel_dir}] "

            zay_id = TextUtils.extract_preview_id(name_part)
            if zay_id is None:
                self.logger(f"  [Пропуск] {folder_label}Нет номера заявки: {filename}", "warn")
                self.stats["skipped_or_err"] += 1
                self.incidents.append({
                    "stage": "Превью",
                    "zay": "—",
                    "file": f"{folder_label}{filename}",
                    "reason": "Не найден номер заявки в имени превью",
                })
                continue

            if zay_id in valid_map:
                new_filename = f"{valid_map[zay_id]}{ext}"
                new_path = os.path.join(root, new_filename)

                if self._is_same_path(old_path, new_path):
                    self.matched_ids.add(zay_id)
                    continue

                if os.path.exists(new_path):
                    self.logger(f"  [Конфликт] {folder_label}Файл '{new_filename}' уже существует!", "warn")
                    self.stats["skipped_or_err"] += 1
                    self.problem_ids[zay_id] = f"{filename} (конфликт имён)"
                    self.incidents.append({
                        "stage": "Превью",
                        "zay": str(zay_id).zfill(3),
                        "file": f"{folder_label}{filename}",
                        "reason": f"Конфликт: '{new_filename}' уже существует",
                    })
                    continue

                prefix = "[ТЕСТ] " if self.dry_run else "[OK]   "
                self.logger(f"  {prefix}{folder_label}{filename}  --->  {new_filename}", "ok")
                self.stats["ok"] += 1
                self.matched_ids.add(zay_id)

                if not self.dry_run:
                    try:
                        os.rename(old_path, new_path)
                        self.history.append({"old": old_path, "new": new_path, "type": "preview"})
                    except Exception as e:
                        self.logger(f"  [Ошибка] {filename}: {e}", "error")
                        self.stats["ok"] -= 1
                        self.stats["skipped_or_err"] += 1
                        self.matched_ids.discard(zay_id)
                        self.problem_ids[zay_id] = f"{filename} (ошибка ОС: {e})"
            else:
                self.logger(f"  [Не найдено] {folder_label}Заявка № {zay_id} отсутствует в Excel ({filename})", "warn")
                self.stats["skipped_or_err"] += 1
                self.incidents.append({
                    "stage": "Превью",
                    "zay": str(zay_id).zfill(3),
                    "file": f"{folder_label}{filename}",
                    "reason": f"Заявка № {zay_id} отсутствует или с ошибкой в Excel",
                })
        return self.stats