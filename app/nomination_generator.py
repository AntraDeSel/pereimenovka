import datetime
import re
from typing import Dict, List, Set, Tuple
import openpyxl
from openpyxl.utils import column_index_from_string
from app.text_utils import TextUtils

class NominationGenerator:
    """Генерирует уникальные аббревиатуры строго из 3 букв на основе справочника и текста номинации."""

    STOP_WORDS = {
        "и", "в", "во", "на", "по", "с", "со", "к", "о", "об", "из", "от", "до", "для", "без",
        "блок", "часть", "отделение", "номинация", "категория", "конкурс", "вне", "конкурса",
    }

    NOMINATION_KEYWORDS = ("блок", "дефиле", "dance", "вокал", "дэнс", "шоу", "косплей", "танец", "cover", "кавер")
    FALLBACK_LETTERS = "АБВГДЕЖЗИКЛМНОПРСТУФХЦЧШЩЭЮЯ"

    def __init__(self, existing_nominations: Dict[str, str]):
        self.existing = {
            TextUtils.normalize_text(k): str(v).strip().upper()
            for k, v in existing_nominations.items()
            if str(k).strip() and str(v).strip()
        }
        self.used_codes: Set[str] = set(self.existing.values())

    def _tokenize(self, phrase: str) -> List[str]:
        clean = TextUtils.normalize_text(phrase)
        no_parens = re.sub(r"\([^)]*\)", " ", clean)
        words = re.findall(r"[а-яa-z0-9]+", no_parens)
        meaningful = [w.upper() for w in words if w not in self.STOP_WORDS and not w.isdigit()]
        if not meaningful:
            words = re.findall(r"[а-яa-z0-9]+", clean)
            meaningful = [w.upper() for w in words if w not in self.STOP_WORDS and not w.isdigit()]
        # Оставляем только буквенные последовательности для формирования 3-буквенных кодов
        alpha_words = [re.sub(r"[^А-ЯA-Z]", "", w) for w in meaningful]
        return [w for w in alpha_words if w]

    def _generate_three_letter_candidates(self, words: List[str]) -> List[str]:
        """Формирует упорядоченный список кандидатов длиной ровно 3 буквы."""
        candidates: List[str] = []
        if not words:
            words = ["НОМ"]

        if len(words) == 1:
            w = words[0]
            if len(w) >= 3:
                candidates.append(w[:3])
                # Вариации: 1-я, 2-я и 4-я/5-я буквы
                for idx in range(3, len(w)):
                    candidates.append(w[:2] + w[idx])
                for idx in range(2, len(w)):
                    candidates.append(w[0] + w[idx] + w[-1])
            else:
                padded = (w + "ХХХ")[:3]
                candidates.append(padded)

        elif len(words) == 2:
            w1, w2 = words[0], words[1]
            # Вариант 1: 1 буква от первого + 2 буквы от второго ("Одиночное дефиле" -> "ОДЕ")
            if len(w2) >= 2:
                candidates.append(w1[0] + w2[:2])
            # Вариант 2: 2 буквы от первого + 1 буква от второго ("Одиночное дефиле" -> "ОДИ")
            if len(w1) >= 2:
                candidates.append(w1[:2] + w2[0])
            # Вариант 3: перебор других букв второго и первого слова
            for c2 in w2[1:]:
                candidates.append(w1[0] + w2[0] + c2)
            for c1 in w1[1:]:
                candidates.append(w1[0] + c1 + w2[0])

        else:
            # 3 и более слов: первые буквы первых 3 значимых слов
            candidates.append(words[0][0] + words[1][0] + words[2][0])
            # Если есть 4-е слово — пробуем его первую букву вместо 3-го
            if len(words) >= 4:
                candidates.append(words[0][0] + words[1][0] + words[3][0])
            # Перебор последующих букв 3-го и 2-го слов
            for c3 in words[2][1:]:
                candidates.append(words[0][0] + words[1][0] + c3)
            for c2 in words[1][1:]:
                candidates.append(words[0][0] + c2 + words[2][0])

        # Гарантируем, что все базовые кандидаты имеют длину 3
        clean_candidates = []
        seen = set()
        for cand in candidates:
            c3 = (cand + "ХХХ")[:3]
            if c3 not in seen:
                seen.add(c3)
                clean_candidates.append(c3)

        # Резервный перебор 3-й буквы по алфавиту, если все естественные комбинации заняты
        prefix2 = clean_candidates[0][:2]
        for letter in self.FALLBACK_LETTERS:
            alt = prefix2 + letter
            if alt not in seen:
                seen.add(alt)
                clean_candidates.append(alt)

        return clean_candidates

    def suggest_code(self, raw_phrase: str) -> str:
        """Возвращает уникальную аббревиатуру длиной строго 3 буквы."""
        clean_phrase = TextUtils.normalize_text(raw_phrase)
        if clean_phrase in self.existing:
            return self.existing[clean_phrase]

        words = self._tokenize(clean_phrase)
        candidates = self._generate_three_letter_candidates(words)

        chosen = candidates[0]
        for cand in candidates:
            if cand not in self.used_codes:
                chosen = cand
                break

        self.used_codes.add(chosen)
        self.existing[clean_phrase] = chosen
        return chosen

    @staticmethod
    def _extract_header_from_row(row: tuple, start_col_idx: int = 0) -> str:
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
