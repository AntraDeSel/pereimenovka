import re
from typing import Any, Optional


class TextUtils:
    """Статические утилиты для очистки имён файлов и извлечения номеров заявок."""

    DEFAULT_FE_TEMPLATE = "{block}{sub:02d}{num:02d}"

    ROMAN_MAP = {"I": 1, "V": 5, "X": 10, "L": 50, "C": 100, "D": 500, "M": 1000}
    CYRILLIC_TO_ROMAN_TRANS = str.maketrans({"Х": "X", "С": "C", "М": "M", "І": "I"})
    VALID_ROMAN_RE = re.compile(
        r"^M{0,3}(?:CM|CD|D?C{0,3})(?:XC|XL|L?X{0,3})(?:IX|IV|V?I{0,3})$"
    )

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
        m_before = re.search(r"(?:^|[\s(«\[])(\d+|[IVXLCDMХСМІ]+)\s*блок\b", text, flags=re.IGNORECASE)
        if m_before:
            token = m_before.group(1)
            return int(token) if token.isdigit() else cls.roman_to_int(token)

        m_after = re.search(r"\bблок\s*(?:№|#)?\s*(\d+|[IVXLCDMХСМІ]+)(?:$|[\s:;,.\-—)»\]])", text, flags=re.IGNORECASE)
        if m_after:
            token = m_after.group(1)
            return int(token) if token.isdigit() else cls.roman_to_int(token)

        return None

    @staticmethod
    def normalize_text(text: Any) -> str:
        cleaned = str(text).lower().replace("ё", "е")
        cleaned = re.sub(
            r"^(?:\d+|[ivxlcdmхсм]+)\s*блок\s*[:\-—.]?\s*",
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
    def extract_five_digit_code(cell_value: Any) -> Optional[str]:
        if cell_value is None:
            return None
        if isinstance(cell_value, float) and cell_value.is_integer():
            text = str(int(cell_value))
        else:
            text = str(cell_value).strip()

        match = re.search(r"(?<!\d)(\d{1,5})(?!\d)", text)
        return match.group(1).zfill(5) if match else None

    @classmethod
    def format_fe_code(cls, template: str, block: int, sub: int, num: int) -> str:
        """Генерирует код выступления (например 10101) по пользовательскому шаблону."""
        raw_tpl = (template or "").strip() or cls.DEFAULT_FE_TEMPLATE

        def _replace(match: re.Match) -> str:
            key = match.group(1).lower()
            fmt_spec = match.group(2) or ""
            val_map = {
                "block": block,
                "b": block,
                "sub": sub,
                "s": sub,
                "num": num,
                "n": num,
            }
            val = val_map.get(key, 0)
            if fmt_spec:
                try:
                    return format(val, fmt_spec)
                except ValueError:
                    return str(val)
            return str(val)

        result = re.sub(
            r"\{(block|b|sub|s|num|n)(?::([^}]+))?\}",
            _replace,
            raw_tpl,
            flags=re.IGNORECASE,
        )
        return cls.sanitize_filename(result)

    @classmethod
    def extract_main_zayavka_id(cls, filename_without_ext: str) -> Optional[int]:
        name = filename_without_ext.strip()
        if name.isdigit():
            return int(name)

        roman_only = cls.roman_to_int(name)
        if roman_only is not None:
            return roman_only

        match_arabic = re.search(r"(?:^|\s)[А-ЯЁA-Z]{1,3}\s*(?:№\s*)?(\d+)", name, re.IGNORECASE)
        if match_arabic:
            return int(match_arabic.group(1))

        match_roman = re.search(
            r"(?:^|\s)[А-ЯЁA-Z]{1,3}\s*(?:№\s*)?([IVXLCDMХСМІ]+)(?:$|[\s._\-])",
            name,
            re.IGNORECASE,
        )
        if match_roman:
            return cls.roman_to_int(match_roman.group(1))

        return None

    @classmethod
    def extract_preview_id(cls, filename_without_ext: str) -> Optional[int]:
        clean_name = filename_without_ext.strip()

        match_sign = re.search(r"№\s*(\d+|[IVXLCDMХСМІ]+)(?:$|[\s._\-])", clean_name, re.IGNORECASE)
        if match_sign:
            token = match_sign.group(1)
            return int(token) if token.isdigit() else cls.roman_to_int(token)

        match_start = re.match(r"^(\d+|[IVXLCDMХСМІ]+)(?:$|[\s._\-])", clean_name, re.IGNORECASE)
        if match_start:
            token = match_start.group(1)
            if token.isdigit():
                return int(token)
            val = cls.roman_to_int(token)
            if val is not None:
                return val

        return None

    @staticmethod
    def format_filename_template(
        template: str,
        fe: str = "",
        nom: str = "",
        zay: str = "",
        name: str = "",
    ) -> str:
        """Подставляет переменные в шаблон имени и убирает лишние пробелы, если переменная пуста."""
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
