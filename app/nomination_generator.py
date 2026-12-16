import re
import datetime
from typing import Dict, List, Set, Tuple
import openpyxl
from openpyxl.utils import column_index_from_string
from app.text_utils import TextUtils


class NominationGenerator:
    """Анализирует существующий справочник номинаций и генерирует аббревиатуры для новых строк из Excel."""
    @staticmethod
    def _extract_header_from_row(row: tuple, start_col_idx: int = 0) -> str:
        """Собирает текст заголовка из ячеек строки, игнорируя ячейки со временем и столбцы левее заявки."""
        parts = []
        for cell in row[start_col_idx:]:
            if cell is None:
                continue
            # Игнорируем объекты даты/времени Excel (столбец расписания по времени)
            if isinstance(cell, (datetime.time, datetime.datetime)):
                continue
            val_str = str(cell).strip()
            # Игнорируем строки, состоящие только из времени (например, "12:30" или "12:30:00")
            if re.fullmatch(r"\d{1,2}[:.]\d{2}(?:[:.]\d{2})?", val_str):
                continue
            parts.append(val_str)
        return re.sub(r"\s+", " ", " ".join(parts)).strip()
    STOP_WORDS = {
        "и", "в", "во", "на", "по", "с", "со", "к", "о", "об", "из", "от", "до", "для", "без",
        "блок", "часть", "отделение", "номинация", "категория", "конкурс", "вне", "конкурса",
    }

    NOMINATION_KEYWORDS = ("блок", "дефиле", "dance", "вокал", "дэнс", "шоу", "косплей", "танец", "cover", "кавер")


    def __init__(self, existing_nominations: Dict[str, str]):
        self.existing = {
            TextUtils.normalize_text(k): str(v).strip().upper()
            for k, v in existing_nominations.items()
            if str(k).strip() and str(v).strip()
        }
        self.used_codes: Set[str] = set(self.existing.values())
        self.word_to_letter: Dict[str, str] = self._learn_word_patterns()

    def _tokenize(self, phrase: str) -> List[str]:
        clean = TextUtils.normalize_text(phrase)
        no_parens = re.sub(r"\([^)]*\)", " ", clean)
        words = re.findall(r"[а-яa-z0-9]+", no_parens)
        meaningful = [w for w in words if w not in self.STOP_WORDS and not w.isdigit()]
        if not meaningful:
            words = re.findall(r"[а-яa-z0-9]+", clean)
            meaningful = [w for w in words if w not in self.STOP_WORDS and not w.isdigit()]
        return meaningful

    def _learn_word_patterns(self) -> Dict[str, str]:
        learned: Dict[str, str] = {}
        for phrase, code in self.existing.items():
            words = self._tokenize(phrase)
            if len(words) == len(code) and len(words) > 0:
                for word, letter in zip(words, code):
                    learned[word] = letter
            elif len(words) == 1 and 1 <= len(code) <= 4:
                learned[words[0]] = code
        return learned

    def suggest_code(self, raw_phrase: str) -> str:
        clean_phrase = TextUtils.normalize_text(raw_phrase)
        if clean_phrase in self.existing:
            return self.existing[clean_phrase]

        words = self._tokenize(clean_phrase)
        if not words:
            words = re.findall(r"[а-яa-z]+", clean_phrase) or ["НОМ"]

        if len(words) == 1:
            word = words[0]
            if word in self.word_to_letter:
                base_code = self.word_to_letter[word]
            else:
                base_code = word[:3].upper() if len(word) >= 3 else word.upper()
        else:
            letters = []
            for w in words:
                if w in self.word_to_letter:
                    letters.append(self.word_to_letter[w])
                else:
                    letters.append(w[0].upper())
            base_code = "".join(letters)

        base_code = base_code[:5] or "НОМ"

        candidate = base_code
        if candidate in self.used_codes:
            last_word = words[-1]
            if len(last_word) >= 2:
                alt = f"{base_code}{last_word[1].upper()}"
                if alt not in self.used_codes:
                    candidate = alt

        counter = 2
        while candidate in self.used_codes:
            candidate = f"{base_code}{counter}"
            counter += 1

        self.used_codes.add(candidate)
        self.existing[clean_phrase] = candidate
        return candidate

    def scan_excel_and_generate(
        self,
        excel_path: str,
        col_zay: str = "B",
    ) -> List[Tuple[str, str]]:
        idx_zay = column_index_from_string(col_zay.strip().upper() or "B") - 1
        wb = openpyxl.load_workbook(excel_path, data_only=True, read_only=True)
        generated_pairs: List[Tuple[str, str]] = []

        sorted_known = sorted(self.existing.keys(), key=len, reverse=True)
        boundary = r'[\s:;,.\-—()\[\]«»"]'
        known_pattern = (
            re.compile(rf"(?:^|{boundary})({'|'.join(re.escape(p) for p in sorted_known)})(?:$|{boundary})", re.I)
            if sorted_known
            else None
        )

        try:
            sheet = wb.active
            for row in sheet.iter_rows(values_only=True):
                val_zay = row[idx_zay] if idx_zay < len(row) else None
                if val_zay is not None:
                    z_str = str(val_zay).strip()
                    if re.search(r"(?:№|#|N)\s*\d+|^\d+$", z_str, flags=re.I):
                        continue

                header_text = self._extract_header_from_row(row, start_col_idx=idx_zay)
                if not header_text:
                    continue

                clean_header = TextUtils.normalize_text(header_text)
                if not clean_header or clean_header in self.existing:
                    continue

                if known_pattern and known_pattern.search(clean_header):
                    continue

                if any(kw in clean_header for kw in self.NOMINATION_KEYWORDS):
                    new_code = self.suggest_code(clean_header)
                    generated_pairs.append((clean_header, new_code))
                    sorted_known = sorted(self.existing.keys(), key=len, reverse=True)
                    known_pattern = re.compile(
                        rf"(?:^|{boundary})({'|'.join(re.escape(p) for p in sorted_known)})(?:$|{boundary})", re.I
                    )

            return generated_pairs
        finally:
            wb.close()

