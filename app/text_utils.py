import re
from typing import Any, Optional


class TextUtils:
    """Статические утилиты для очистки имён файлов и извлечения номеров заявок."""

    @staticmethod
    def normalize_text(text: Any) -> str:
        cleaned = str(text).lower().replace("ё", "е")
        # 1. Убираем время вида 12:30 или 12:30:00 (если попало в текст)
        cleaned = re.sub(r"\b\d{1,2}:\d{2}(?::\d{2})?\b", " ", cleaned)
        # 2. Убираем "1 блок", "1 блок:", "1 блок -", "блок 1", "блок №1" в начале строки
        cleaned = re.sub(r"^(?:\d+\s*блок|блок\s*(?:№\s*)?\d+)\s*[:\-—.]?\s*", "", cleaned)
        cleaned = re.sub(r"\s+", " ", cleaned)
        cleaned = re.sub(r"\s*-\s*", "-", cleaned)
        return cleaned.strip()

    @staticmethod
    def sanitize_filename(name: Any) -> str:
        cleaned = str(name).replace("\n", " ").replace("\r", " ")
        # Удаляем запрещённые в Windows символы и хвостовые точки/пробелы
        return re.sub(r'[\\/*?:"<>|]', "", cleaned).strip().rstrip(". ")

    @staticmethod
    def extract_five_digit_code(cell_value: Any) -> Optional[str]:
        if cell_value is None:
            return None
        if isinstance(cell_value, float) and cell_value.is_integer():
            text = str(int(cell_value))
        else:
            text = str(cell_value).strip()

        match = re.search(r"(?<!\d)(\d{1,5})(?!\d)", text)
        return match.group(1).zfill(5) if match else None

    @staticmethod
    def extract_main_zayavka_id(filename_without_ext: str) -> Optional[int]:
        name = filename_without_ext.strip()
        if not name:
            return None

        # 1. Имя состоит только из цифр ("15", "015")
        if name.isdigit():
            return int(name)

        # 2. Явный знак номера в любом месте ("Трек № 15", "ОД №015 Название")
        match_sign = re.search(r"№\s*(\d+)", name)
        if match_sign:
            return int(match_sign.group(1))

        # 3. Код номинации (1-6 букв) + номер ("ОД 15", "ОД15_трек", "КАВЕР 015")
        match_prefix = re.search(r"(?:^|\s)[А-ЯЁA-Z]{1,6}\s*(?:№\s*)?(\d+)(?:$|[\s._\-])", name, re.IGNORECASE)
        if match_prefix:
            return int(match_prefix.group(1))

        # 4. Число в самом начале имени перед разделителем ("15_Название", "015 - Трек", "15.Название")
        match_start = re.match(r"^(\d+)(?:$|[\s._\-])", name)
        return int(match_start.group(1)) if match_start else None

    @staticmethod
    def extract_preview_id(filename_without_ext: str) -> Optional[int]:
        clean_name = filename_without_ext.strip()
        match_sign = re.search(r"№\s*(\d+)", clean_name)
        if match_sign:
            return int(match_sign.group(1))
        match_start = re.match(r"^(\d+)(?:$|[\s._\-])", clean_name)
        return int(match_start.group(1)) if match_start else None

    @staticmethod
    def format_filename_template(
        template: str,
        fe: str = "",
        nom: str = "",
        zay: str = "",
        name: str = "",
    ) -> str:
        raw_template = template.strip() or "{fe} {nom} № {zay} {name}"
        replacements = {
            "fe": fe.strip(),
            "nom": nom.strip(),
            "zay": zay.strip(),
            "name": name.strip(),
        }

        def _replace(match: re.Match) -> str:
            key = match.group(1).lower()
            return replacements.get(key, match.group(0))

        result = re.sub(r"\{(fe|nom|zay|name)\}", _replace, raw_template, flags=re.IGNORECASE)
        result = re.sub(r"\s{2,}", " ", result).strip()
        return TextUtils.sanitize_filename(result)
