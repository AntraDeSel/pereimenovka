import datetime
import re
from typing import Any, Iterable, List, Optional


class TextUtils:
    """Статические утилиты для очистки имён файлов и извлечения номеров заявок."""

    VALID_TEMPLATE_TAGS = {"fe", "nom", "zay", "name"}

    @staticmethod
    def normalize_text(text: Any) -> str:
        cleaned = str(text).lower().replace("ё", "е")
        cleaned = re.sub(r"\b\d{1,2}:\d{2}(?::\d{2})?\b", " ", cleaned)
        cleaned = re.sub(r"^(?:\d+\s*блок|блок\s*(?:№\s*)?\d+)\s*[:\-—.]?\s*", "", cleaned)
        cleaned = re.sub(r"\s+", " ", cleaned)
        cleaned = re.sub(r"\s*-\s*", "-", cleaned)
        return cleaned.strip()

    @staticmethod
    def sanitize_filename(name: Any) -> str:
        cleaned = str(name).replace("\n", " ").replace("\r", " ")
        return re.sub(r'[\\/*?:"<>|]', "", cleaned).strip().rstrip(". ")

    @staticmethod
    def extract_header_from_row(row: tuple, start_col_idx: int = 0) -> str:
        """Собирает текст заголовка из ячеек строки, игнорируя время и столбцы левее заявки."""
        parts = []
        for cell in row[start_col_idx:]:
            if cell is None:
                continue
            if isinstance(cell, (datetime.time, datetime.datetime)):
                continue
            val_str = str(cell).strip()
            if re.fullmatch(r"\d{1,2}[:.]\d{2}(?:[:.]\d{2})?", val_str):
                continue
            parts.append(val_str)
        return re.sub(r"\s+", " ", " ".join(parts)).strip()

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
    def extract_main_zayavka_id(
        filename_without_ext: str,
        known_codes: Optional[Iterable[str]] = None,
    ) -> Optional[int]:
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

        # 3. Известный код номинации из справочника + номер ("ОД 15", "COV015_трек")
        if known_codes:
            sorted_codes = sorted({c.strip() for c in known_codes if c.strip()}, key=len, reverse=True)
            if sorted_codes:
                codes_pattern = "|".join(re.escape(c) for c in sorted_codes)
                match_known = re.search(
                    rf"(?:^|[\s._\-])(?:{codes_pattern})\s*(?:№\s*)?(\d+)(?:$|[\s._\-])",
                    name,
                    re.IGNORECASE,
                )
                if match_known:
                    return int(match_known.group(1))

        # 4. Число в самом начале имени перед разделителем ("15_Название", "015 - Трек", "15.Название")
        match_start = re.match(r"^(\d+)(?:$|[\s._\-])", name)
        return int(match_start.group(1)) if match_start else None

    @staticmethod
    def extract_preview_id(filename_without_ext: str) -> Optional[int]:
        clean_name = filename_without_ext.strip()
        if clean_name.isdigit():
            return int(clean_name)
        match_sign = re.search(r"№\s*(\d+)", clean_name)
        if match_sign:
            return int(match_sign.group(1))
        match_start = re.match(r"^(\d+)(?:$|[\s._\-])", clean_name)
        return int(match_start.group(1)) if match_start else None

    @staticmethod
    def find_unknown_template_tags(template: str) -> List[str]:
        found = re.findall(r"\{([^}]*)\}", template)
        return [tag for tag in found if tag.lower() not in TextUtils.VALID_TEMPLATE_TAGS]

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
