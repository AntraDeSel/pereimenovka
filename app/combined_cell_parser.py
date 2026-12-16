import re
from typing import Optional, Tuple


class CombinedCellExtractor:
    """
    Обучается на одном примере пользователя (исходная строка -> номер + название)
    и извлекает (номер_заявки, название) из объединённой ячейки Excel.
    """

    def __init__(
        self,
        sample_raw: str = "",
        sample_zay: str = "",
        sample_name: str = "",
    ):
        self.sample_raw = str(sample_raw or "").strip()
        self.sample_zay = str(sample_zay or "").strip()
        self.sample_name = str(sample_name or "").strip()

        self.position: str = "prefix"  # "prefix" (номер в начале) или "suffix" (номер в конце)
        self.has_sign: bool = False
        self.separator: str = ""
        self._compiled_rule: Optional[re.Pattern] = None

        if self.sample_raw and self.sample_zay:
            self._learn_from_sample()

    def _learn_from_sample(self) -> None:
        raw = self.sample_raw
        # Извлекаем чистые цифры из примера номера (напр. "№ 015" -> "015")
        zay_digits_match = re.search(r"\d+", self.sample_zay)
        if not zay_digits_match:
            return
        zay_digits = zay_digits_match.group(0)

        # Ищем позицию номера и названия в исходной строке
        zay_idx = raw.find(zay_digits)
        name_idx = raw.find(self.sample_name) if self.sample_name else -1

        if zay_idx == -1:
            return

        # Определяем, что идёт раньше: номер или название
        if name_idx != -1 and name_idx < zay_idx:
            self.position = "suffix"
            between = raw[name_idx + len(self.sample_name) : zay_idx]
            before_zay = between
        else:
            self.position = "prefix"
            before_zay = raw[:zay_idx]
            between = raw[zay_idx + len(zay_digits) : name_idx] if name_idx != -1 else ""

        self.has_sign = bool(re.search(r"[№#N]", before_zay, flags=re.IGNORECASE))
        # Выделяем символы-разделители между номером и названием (убирая знак номера)
        clean_sep = re.sub(r"[№#N]", "", between, flags=re.IGNORECASE).strip()
        self.separator = clean_sep

        self._compiled_rule = self._build_regex()

    def _build_regex(self) -> re.Pattern:
        sign_part = r"(?:[№#N]\s*)?" if not self.has_sign else r"[№#N]\s*"
        if self.separator:
            # Разделитель из примера (например, "-", "—", ".", ")", ":") с опциональными пробелами
            sep_part = rf"\s*{re.escape(self.separator)}\s*"
        else:
            # Разделение только пробелами (или переход от цифр к буквам)
            sep_part = r"\s+"

        if self.position == "suffix":
            # Пример: "Танец ветра - № 15" или "Танец ветра 15"
            pattern = rf"^(?P<name>.+?){sep_part}{sign_part}(?P<num>\d+)\s*$"
        else:
            # Пример: "№ 15 - Танец ветра", "015 Танец ветра", "15. Танец ветра"
            pattern = rf"^\s*{sign_part}(?P<num>\d+){sep_part}(?P<name>.+?)\s*$"

        return re.compile(pattern, flags=re.IGNORECASE)

    def extract(self, cell_text: str) -> Tuple[Optional[int], str]:
        """
        Возвращает (номер_заявки, очищенное_название).
        Если строка не содержит номер заявки (например, это заголовок номинации), возвращает (None, "").
        """
        text = re.sub(r"\s+", " ", str(cell_text or "")).strip()
        if not text:
            return None, ""

        # 1. Пробуем строгое правило, выведенное из примера пользователя
        if self._compiled_rule:
            m = self._compiled_rule.match(text)
            if m:
                num = int(m.group("num"))
                name = m.group("name").strip(" -—–:.;")
                return num, name

        # 2. Мягкий фолбэк на случай отклонений в отдельных строках (например, в одной строке забыли тире или знак №)
        if self.position == "suffix":
            m_suf = re.match(r"^(?P<name>.+?)(?:\s*[-—–:.)]\s*|\s+)(?:[№#N]\s*)?(?P<num>\d+)\s*$", text, re.I)
            if m_suf:
                return int(m_suf.group("num")), m_suf.group("name").strip(" -—–:.;")
        else:
            # Номер в начале: "№ 15 Название", "15 - Название", "015 Название"
            m_pref = re.match(r"^\s*(?:[№#N]\s*)?(?P<num>\d+)(?:\s*[-—–:.)]\s*|\s+)(?P<name>.+?)\s*$", text, re.I)
            if m_pref:
                # Защита от заголовков вида "1 блок Одиночное дефиле"
                candidate_name = m_pref.group("name").strip(" -—–:.;")
                if not re.match(r"^(?:блок|часть|отделение)\b", candidate_name, re.I):
                    return int(m_pref.group("num")), candidate_name

        # 3. Если в ячейке вообще только число ("15")
        if text.isdigit():
            return int(text), ""

        return None, ""
