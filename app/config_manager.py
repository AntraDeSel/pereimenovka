import json
import os
import sys
from typing import Any, Dict, List


class ConfigManager:
    """Управляет загрузкой и сохранением настроек, справочника номинаций и расширений."""

    DEFAULT_CONFIG = {
        "excel_path": "",
        "sheet_name": "",
        "files_dir": "",
        "preview_dir": "",
        "error_dir": "",
        "col_fe": "",
        "col_zay": "B",
        "col_name": "C",
        "filename_template": "{fe} {nom} № {zay} {name}",
        "sample_combined_raw": "",
        "sample_combined_zay": "",
        "sample_combined_name": "",
        "auto_fe_enabled": False,
        "auto_fe_base": "10000",
        "auto_fe_step": "100",
        "auto_fe_increment": True,
    }

    DEFAULT_FORMATS = [".mp3", ".wav", ".mp4", ".mov", ".jpg", ".png"]

    def __init__(self, base_dir: str):
        self.base_dir = base_dir
        self.config_path = os.path.join(base_dir, "app_config.json")
        self.nominations_path = os.path.join(base_dir, "nominations.json")
        self.formats_path = os.path.join(base_dir, "allowed_formats.json")

        bundled_dir = getattr(sys, "_MEIPASS", base_dir)
        bundled_noms_path = os.path.join(bundled_dir, "nominations.json")

        loaded_cfg = self._load_json(self.config_path, {})
        self.config: Dict[str, Any] = {
            **self.DEFAULT_CONFIG,
            **(loaded_cfg if isinstance(loaded_cfg, dict) else {}),
        }

        noms_source = self.nominations_path if os.path.exists(self.nominations_path) else bundled_noms_path
        raw_noms: Dict[str, str] = self._load_json(noms_source, {})
        raw_formats: List[str] = self._load_json(self.formats_path, self.DEFAULT_FORMATS.copy())

        self.nominations: Dict[str, str] = {}
        for k, v in raw_noms.items():
            clean_k = str(k).strip().lower()
            clean_v = str(v).strip().upper()
            if clean_k and clean_v:
                self.nominations[clean_k] = clean_v

        self.formats: List[str] = sorted({
            (ext.strip().lower() if ext.strip().startswith(".") else f".{ext.strip().lower()}")
            for ext in raw_formats if str(ext).strip()
        })

        self._auto_detect_defaults()

    def _load_json(self, path: str, default: Any) -> Any:
        if os.path.exists(path):
            try:
                with open(path, "r", encoding="utf-8") as f:
                    return json.load(f)
            except Exception:
                return default
        return default

    def _save_json(self, path: str, data: Any) -> None:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=4)

    def _auto_detect_defaults(self) -> None:
        if not self.config.get("excel_path"):
            for candidate in ["table.xlsx", os.path.join("src", "table.xlsx")]:
                full = os.path.join(self.base_dir, candidate)
                if os.path.exists(full):
                    self.config["excel_path"] = full
                    break

        if not self.config.get("files_dir") and os.path.isdir(os.path.join(self.base_dir, "files")):
            self.config["files_dir"] = os.path.join(self.base_dir, "files")

        if not self.config.get("preview_dir"):
            for folder_name in ["Preview", "Previev", "previews", "Превью"]:
                candidate = os.path.join(self.base_dir, folder_name)
                if os.path.isdir(candidate):
                    self.config["preview_dir"] = candidate
                    break

        if not self.config.get("error_dir") and os.path.isdir(os.path.join(self.base_dir, "error_files")):
            self.config["error_dir"] = os.path.join(self.base_dir, "error_files")

    def set_nomination(self, phrase: str, code: str) -> None:
        clean_phrase = phrase.strip().lower()
        clean_code = code.strip().upper()
        if clean_phrase and clean_code:
            self.nominations[clean_phrase] = clean_code
            self.save_nominations()

    def remove_nomination(self, phrase: str) -> None:
        clean_phrase = phrase.strip().lower()
        if clean_phrase in self.nominations:
            del self.nominations[clean_phrase]
            self.save_nominations()

    def add_formats(self, raw_items: List[str]) -> None:
        current = set(self.formats)
        for item in raw_items:
            clean = item.strip().lower()
            if clean:
                current.add(clean if clean.startswith(".") else f".{clean}")
        self.formats = sorted(current)
        self.save_formats()

    def remove_format(self, ext: str) -> None:
        clean = ext.strip().lower()
        if clean in self.formats:
            self.formats.remove(clean)
            self.save_formats()

    def save_config(self) -> None:
        self._save_json(self.config_path, self.config)

    def save_nominations(self) -> None:
        self._save_json(self.nominations_path, dict(sorted(self.nominations.items())))

    def save_formats(self) -> None:
        self.formats = sorted(set(self.formats))
        self._save_json(self.formats_path, self.formats)
