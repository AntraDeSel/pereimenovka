import re
from typing import Any, Optional


class TextUtils:
    """Статические утилиты для очистки имён файлов и извлечения номеров заявок."""

    ROMAN_MAP = {"I": 1, "V": 5, "X": 10, "L": 50, "C": 100, "D": 500, "M": 1000}
    CYRILLIC_TO_ROMAN_TRANS = str.maketrans({"Х": "X", "С": "C", "М": "M", "І": "I"})
    VALID_ROMAN_RE = re.compile(
        r"^M{0,3}(?:CM|CD|D?C{0,3})(?:XC|XL|L?X{0,3})(?:IX|IV|V?I{0,3})$"
    )
    ROMAN_TOKEN_PATTERN = r"[IVXLCDMХСМІ]+"

    @classmethod
    def roman_to_int(cls, raw_roman: Any) -> Optional[int]:
        """Преобразует строгую римскую цифру (I..MMMCMXCIX) в целое число."""
        if raw_roman is None:
            return None
        s = str(raw_roman).strip().upper().translate(cls.CYRILLIC_TO_ROMAN_TRANS)
        if not s or not cls.VALID_ROMAN_RE.match(s):
            return None

        total = 0
        prev_val = 0
        for ch in reversed(s):
            val = cls.ROMAN_MAP[ch]
            if val < prev_val:
                total -= val
            else:
                total += val
            prev_val = val
        return total if total > 0 else None

    @classmethod
    def extract_block_number(cls, header_text: str) -> Optional[int]:
        """Извлекает номер блока из заголовка (например: '1 блок', 'Блок 2', 'III БЛОК')."""
        text = str(header_text).strip()
        m_before = re.search(rf"(?:^|[\s(«\[])(\d+|{cls.ROMAN_TOKEN_PATTERN})\s*блок\b", text, flags=re.IGNORECASE)
        if m_before:
            token = m_before.group(1)
            return int(token) if token.isdigit() else cls.roman_to_int(token)

        m_after = re.search(
            rf"\bблок\s*(?:№|#)?\s*(\d+|{cls.ROMAN_TOKEN_PATTERN})(?:$|[\s:;,.\-—)»\]])",
            text,
            flags=re.IGNORECASE,
        )
        if m_after:
            token = m_after.group(1)
            return int(token) if token.isdigit() else cls.roman_to_int(token)

        return None

    @classmethod
    def normalize_text(cls, text: Any) -> str:
        cleaned = str(text).lower().replace("ё", "е")
        cleaned = re.sub(
            r"^(?:\d+|[ivxlcdmхсмі]+)\s*блок\s*[:\-—.]?\s*",
            "",
            cleaned,
        )
        cleaned = re.sub(r"\s+", " ", cleaned)
        cleaned = re.sub(r"\s*-\s*", "-", cleaned)
        return cleaned.strip()

    @staticmethod
    def sanitize_filename(name: Any) -> str:
        cleaned = str(name).replace("\n", " ").replace("\r", " ")
        return re.sub(r'[\\/*?:"<>|]', "", cleaned).strip()

    @staticmethod
    def extract_raw_fe_code(cell_value: Any) -> Optional[str]:
        """Извлекает готовый код выступления из ячейки Excel как очищенную строку."""
        if cell_value is None:
            return None
        if isinstance(cell_value, float) and cell_value.is_integer():
            text = str(int(cell_value))
        else:
            text = str(cell_value).strip()
        cleaned = TextUtils.sanitize_filename(text)
        return cleaned if cleaned else None

    @staticmethod
    def format_fe_code(block: int, sub: int, num: int, digits: int = 5) -> str:
        """Генерирует код выступления заданной разрядности (например, 5 цифр -> 10101)."""
        safe_digits = max(3, min(10, int(digits)))
        base_code = f"{block}{sub:02d}{num:02d}"
        if len(base_code) < safe_digits:
            return base_code.zfill(safe_digits)
        return base_code[-safe_digits:]

    @classmethod
    def extract_main_zayavka_id(cls, filename_without_ext: str) -> Optional[int]:
        """Извлекает номер заявки (арабский или римский) из имени основного файла."""
        name = filename_without_ext.strip()
        if not name:
            return None

        # 1. Имя целиком состоит из арабских или римских цифр ('15', 'IV', 'ХІІ')
        if name.isdigit():
            return int(name)
        roman_only = cls.roman_to_int(name)
        if roman_only is not None:
            return roman_only

        # 2. Знак номера в любом месте имени ('№ 15', '№IV', '# 7')
        match_sign = re.search(rf"(?:№|#)\s*(\d+|{cls.ROMAN_TOKEN_PATTERN})(?:$|[\s._\-])", name, re.IGNORECASE)
        if match_sign:
            token = match_sign.group(1)
            val = int(token) if token.isdigit() else cls.roman_to_int(token)
            if val is not None:
                return val

        # 3. Код номинации + номер ('ОД 15', 'ОД IV', 'COV № 3', 'ВОК_XII')
        match_nom_num = re.search(
            rf"(?:^|[\s._\-])[А-ЯЁA-Z]{{1,4}}[\s._\-]*(?:№\s*)?(\d+|{cls.ROMAN_TOKEN_PATTERN})(?:$|[\s._\-])",
            name,
            re.IGNORECASE,
        )
        if match_nom_num:
            token = match_nom_num.group(1)
            val = int(token) if token.isdigit() else cls.roman_to_int(token)
            if val is not None:
                return val

        # 4. Номер в самом начале файла ('IV Название', '015_Название', 'XII. Трек')
        match_start = re.match(rf"^(\d+|{cls.ROMAN_TOKEN_PATTERN})(?:$|[\s._\-])", name, re.IGNORECASE)
        if match_start:
            token = match_start.group(1)
            if token.isdigit():
                return int(token)
            val = cls.roman_to_int(token)
            if val is not None:
                return val

        return None

    @classmethod
    def extract_preview_id(cls, filename_without_ext: str) -> Optional[int]:
        """Извлекает номер заявки (арабский или римский) из имени превью."""
        clean_name = filename_without_ext.strip()
        if not clean_name:
            return None

        match_sign = re.search(rf"(?:№|#)\s*(\d+|{cls.ROMAN_TOKEN_PATTERN})(?:$|[\s._\-])", clean_name, re.IGNORECASE)
        if match_sign:
            token = match_sign.group(1)
            val = int(token) if token.isdigit() else cls.roman_to_int(token)
            if val is not None:
                return val

        match_start = re.match(rf"^(\d+|{cls.ROMAN_TOKEN_PATTERN})(?:$|[\s._\-])", clean_name, re.IGNORECASE)
        if match_start:
            token = match_start.group(1)
            if token.isdigit():
                return int(token)
            val = cls.roman_to_int(token)
            if val is not None:
                return val

        return cls.extract_main_zayavka_id(clean_name)

    @staticmethod
    def format_filename_template(
        template: str,
        fe: str = "",
        nom: str = "",
        zay: str = "",
        name: str = "",
    ) -> str:
        """Подставляет переменные в шаблон имени и убирает лишние пробелы/разделители, если переменная пуста."""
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
