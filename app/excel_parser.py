import re
from typing import Any, Callable, Dict, Optional, Set, Tuple
import openpyxl
from openpyxl.utils import column_index_from_string
from app.combined_cell_parser import CombinedCellExtractor
from app.nomination_generator import NominationGenerator
from app.text_utils import TextUtils

LogCallback = Callable[[str, str], None]
RenameMap = Dict[int, Tuple[Optional[str], Optional[str]]]


class ExcelParser:
    """Быстрый парсер Excel-таблицы с выбором листа, защитой от дубликатов, расчётом {fe} и аудитом."""

    NOMINATION_KEYWORDS = (
        "блок", "дефиле", "dance", "вокал", "дэнс", "шоу", "косплей", "танец", "cover", "кавер"
    )
    BOUNDARY = r'[\s:;,.\-—()\[\]«»"]'

    def __init__(
        self,
        nominations_dict: Dict[str, str],
        sheet_name: str = "",
        col_fe: str = "",
        col_zay: str = "B",
        col_name: str = "C",
        filename_template: str = "{fe} {nom} № {zay} {name}",
        auto_generate_noms: bool = False,
        on_new_nomination: Optional[Callable[[str, str], None]] = None,
        sample_raw: str = "",
        sample_zay: str = "",
        sample_name: str = "",
        auto_fe_enabled: bool = False,
        auto_fe_base: int = 10000,
        auto_fe_step: int = 100,
        auto_fe_increment: bool = True,
        logger: Optional[LogCallback] = None,
    ):
        self.sheet_name = sheet_name.strip()
        self.col_fe = self._clean_col_letter(col_fe, "5-значный номер", required=False)
        self.col_zay = self._clean_col_letter(col_zay, "Номер заявки", required=True)
        self.col_name = self._clean_col_letter(col_name, "Название номера", required=True)
        self.filename_template = filename_template.strip() or "{fe} {nom} № {zay} {name}"
        self.auto_generate_noms = auto_generate_noms
        self.on_new_nomination = on_new_nomination
        self.logger = logger or (lambda msg, tag="info": None)

        self.auto_fe_enabled = auto_fe_enabled
        self.auto_fe_base = auto_fe_base
        self.auto_fe_step = auto_fe_step
        self.auto_fe_increment = auto_fe_increment

        self.is_combined_col = self.col_zay == self.col_name
        self._combined_extractor = (
            CombinedCellExtractor(sample_raw=sample_raw, sample_zay=sample_zay, sample_name=sample_name)
            if self.is_combined_col
            else None
        )

        self.sorted_nominations = self._prepare_nominations(nominations_dict)
        self._compiled_nom_pattern = self._build_nomination_regex(self.sorted_nominations)
        self._generator = NominationGenerator(self.sorted_nominations)

        self.entries_info: Dict[int, Dict[str, Any]] = {}

    @property
    def active_nomination_codes(self) -> Set[str]:
        return set(self.sorted_nominations.values())

    @staticmethod
    def _clean_col_letter(raw_col: Any, field_title: str = "", required: bool = False) -> str:
        text = str(raw_col or "").strip()
        if not text or text.lower() in ("none", "null", "нет", "-"):
            if required:
                raise ValueError(f"Поле '{field_title}' не может быть пустым — укажите букву столбца (например, B или C).")
            return ""

        letters = re.sub(r"[^A-Za-z]", "", text).upper()
        if not letters:
            if not required:
                return ""
            raise ValueError(f"Поле '{field_title}' должно содержать латинскую букву столбца (например, B или C).")

        try:
            column_index_from_string(letters)
        except ValueError as exc:
            raise ValueError(f"Некорректный столбец Excel '{letters}' в поле '{field_title}'.") from exc
        return letters

    def _prepare_nominations(self, raw_dict: Dict[str, str]) -> Dict[str, str]:
        normalized = {}
        for k, v in raw_dict.items():
            clean_k = TextUtils.normalize_text(k)
            clean_v = str(v).strip().upper() if v is not None else ""
            if clean_k and clean_v:
                normalized[clean_k] = clean_v
        return dict(sorted(normalized.items(), key=lambda item: len(item[0]), reverse=True))

    def _build_nomination_regex(self, sorted_noms: Dict[str, str]) -> Optional[re.Pattern]:
        if not sorted_noms:
            return None
        joined = "|".join(re.escape(phrase) for phrase in sorted_noms)
        pattern = rf"(?:^|{self.BOUNDARY})({joined})(?:$|{self.BOUNDARY})"
        return re.compile(pattern, flags=re.IGNORECASE)

    def _find_nomination_code(self, header_text: str) -> Optional[str]:
        if not self._compiled_nom_pattern:
            return None
        clean_header = TextUtils.normalize_text(header_text)
        match = self._compiled_nom_pattern.search(clean_header)
        if match:
            matched_phrase = match.group(1).lower()
            return self.sorted_nominations.get(matched_phrase)
        return None

    @staticmethod
    def _extract_block_number(header_text: str) -> Optional[int]:
        m1 = re.search(r"(\d+)\s*(?:-?[йяе])?\s*блок", header_text, flags=re.IGNORECASE)
        if m1:
            return int(m1.group(1))
        m2 = re.search(r"блок\s*(?:№\s*)?(\d+)", header_text, flags=re.IGNORECASE)
        if m2:
            return int(m2.group(1))
        return None

    @staticmethod
    def _extract_row_zayavka_num(cell_val: Any) -> Optional[int]:
        if cell_val is None:
            return None
        if isinstance(cell_val, float) and cell_val.is_integer():
            return int(cell_val)
        if isinstance(cell_val, int):
            return cell_val

        text = str(cell_val).strip()
        match = re.search(r"(?:№|#|N)\s*(\d+)|^(\d+)$", text, flags=re.IGNORECASE)
        return int(match.group(1) or match.group(2)) if match else None

    def _compute_auto_fe(self, block_num: int, index_in_block: int) -> str:
        val = self.auto_fe_base + (block_num * self.auto_fe_step) + (index_in_block if self.auto_fe_increment else 0)
        return str(max(0, val)).zfill(5)[-5:]

    def parse(self, excel_path: str) -> RenameMap:
        self.logger("\n--- Этап 1: Разбор таблицы Excel ---", "header")
        wb = openpyxl.load_workbook(excel_path, data_only=True, read_only=True)
        try:
            if self.sheet_name and self.sheet_name in wb.sheetnames:
                sheet = wb[self.sheet_name]
            else:
                sheet = wb.active
            self.logger(f"  Активный лист таблицы: «{sheet.title}»", "info")

            idx_fe = column_index_from_string(self.col_fe) - 1 if self.col_fe else None
            idx_zay = column_index_from_string(self.col_zay) - 1
            idx_name = column_index_from_string(self.col_name) - 1

            current_nom_code: Optional[str] = None
            missing_nom_title: Optional[str] = None
            current_block_num: int = 1
            index_in_block: int = 0
            block_seen: bool = False

            rename_map: RenameMap = {}
            duplicate_ids: Set[int] = set()
            self.entries_info.clear()

            if self.is_combined_col:
                self.logger(f"  [Режим одного столбца '{self.col_zay}']: включено разделение номера и названия", "info")

            for row_num, row in enumerate(sheet.iter_rows(values_only=True), start=1):
                row_len = len(row)
                val_fe = row[idx_fe] if (idx_fe is not None and idx_fe < row_len) else None
                val_b = row[idx_zay] if idx_zay < row_len else None
                val_c = row[idx_name] if idx_name < row_len else None

                if self.is_combined_col and self._combined_extractor:
                    zay_num, str_c = self._combined_extractor.extract(str(val_b or ""))
                else:
                    str_c = str(val_c).strip() if val_c is not None else ""
                    zay_num = self._extract_row_zayavka_num(val_b)

                if zay_num is not None:
                    index_in_block += 1
                    zay_num_padded = str(zay_num).zfill(3)

                    fe_code = TextUtils.extract_five_digit_code(val_fe) if self.col_fe else None
                    if not fe_code and self.auto_fe_enabled:
                        fe_code = self._compute_auto_fe(current_block_num, index_in_block)

                    # Защита от дубликатов заявок в Excel
                    if zay_num in rename_map or zay_num in duplicate_ids:
                        duplicate_ids.add(zay_num)
                        prev_row = self.entries_info.get(zay_num, {}).get("row", "?")
                        dup_err = f"Дубликат заявки № {zay_num} в Excel (строки {prev_row} и {row_num})"
                        self.logger(f"  [ОШИБКА! Стр. {row_num:03d}] {dup_err} — отправлена в карантин", "error")
                        rename_map[zay_num] = (None, dup_err)
                        self.entries_info[zay_num] = {
                            "row": row_num,
                            "block": current_block_num,
                            "nom": current_nom_code,
                            "name": str_c,
                            "fe": fe_code or "",
                            "error": dup_err,
                        }
                        continue

                    if current_nom_code is None:
                        err_msg = (
                            f"Нет сокращения в справочнике для: '{missing_nom_title}'"
                            if missing_nom_title
                            else "Заявка идет до объявления первой номинации"
                        )
                        rename_map[zay_num] = (None, err_msg)
                        self.entries_info[zay_num] = {
                            "row": row_num,
                            "block": current_block_num,
                            "nom": None,
                            "name": str_c,
                            "fe": fe_code or "",
                            "error": err_msg,
                        }
                    else:
                        new_name = TextUtils.format_filename_template(
                            template=self.filename_template,
                            fe=fe_code or "",
                            nom=current_nom_code,
                            zay=zay_num_padded,
                            name=str_c,
                        )
                        rename_map[zay_num] = (new_name, None)
                        self.entries_info[zay_num] = {
                            "row": row_num,
                            "block": current_block_num,
                            "nom": current_nom_code,
                            "name": str_c,
                            "fe": fe_code or "",
                            "error": None,
                        }
                else:
                    header_text = TextUtils.extract_header_from_row(row, start_col_idx=idx_zay)
                    if not header_text:
                        continue
                    explicit_block = self._extract_block_number(header_text)
                    if explicit_block is not None:
                        if not block_seen or explicit_block != current_block_num:
                            current_block_num = explicit_block
                            index_in_block = 0
                            block_seen = True
                    matched_code = self._find_nomination_code(header_text)
                    if matched_code:
                        current_nom_code = matched_code
                        missing_nom_title = None
                        self.logger(
                            f"  [Стр. {row_num:03d} | Блок {current_block_num}] Номинация '{current_nom_code}' <--- '{header_text}'",
                            "info",
                        )
                    elif any(kw in header_text.lower() for kw in self.NOMINATION_KEYWORDS):
                        if self.auto_generate_noms:
                            clean_title = TextUtils.normalize_text(header_text)
                            new_code = self._generator.suggest_code(clean_title)
                            self.sorted_nominations[clean_title] = new_code
                            self.sorted_nominations = dict(
                                sorted(self.sorted_nominations.items(), key=lambda item: len(item[0]), reverse=True)
                            )
                            self._compiled_nom_pattern = self._build_nomination_regex(self.sorted_nominations)
                            if self.on_new_nomination:
                                self.on_new_nomination(clean_title, new_code)
                            current_nom_code = new_code
                            missing_nom_title = None
                            self.logger(
                                f"  [АВТО-КОД! Стр. {row_num:03d} | Блок {current_block_num}] '{header_text}'  --->  '{new_code}'",
                                "ok",
                            )
                        else:
                            current_nom_code = None
                            missing_nom_title = header_text
                            self.logger(f"  [ВНИМАНИЕ! Стр. {row_num:03d}] Номинация не в справочнике: '{header_text}'", "warn")
            self.logger(f"Загружено заявок из таблицы: {len(rename_map)}", "ok")
            return rename_map
        finally:
            wb.close()