import re
from typing import Any, Callable, Dict, Optional, Tuple
import openpyxl
from openpyxl.utils import column_index_from_string
from app.text_utils import TextUtils

LogCallback = Callable[[str, str], None]
RenameMap = Dict[int, Tuple[Optional[str], Optional[str]]]


class ExcelParser:
    """Читает Excel-таблицу и формирует словарь переименования заявок."""

    NOMINATION_KEYWORDS = ("блок", "дефиле", "dance", "вокал", "дэнс", "шоу", "косплей")

    def __init__(
        self,
        nominations_dict: Dict[str, str],
        col_fe: str = "",
        col_zay: str = "B",
        col_name: str = "C",
        filename_template: str = "{fe} {nom} № {zay} {name}",
        logger: Optional[LogCallback] = None,
    ):
        self.col_fe = self._clean_col_letter(col_fe)
        self.col_zay = self._clean_col_letter(col_zay) or "B"
        self.col_name = self._clean_col_letter(col_name) or "C"
        self.filename_template = filename_template.strip() or "{fe} {nom} № {zay} {name}"
        self.logger = logger or (lambda msg, tag="info": None)
        self.sorted_nominations = self._prepare_nominations(nominations_dict)

    @staticmethod
    def _clean_col_letter(raw_col: str) -> str:
        """Оставляет только латинские буквы столбца (например, из 'D1' сделает 'D')."""
        letters = re.sub(r"[^A-Za-z]", "", str(raw_col or "")).upper()
        if not letters:
            return ""
        column_index_from_string(letters)
        return letters

    def _prepare_nominations(self, raw_dict: Dict[str, str]) -> Dict[str, str]:
        normalized = {}
        for k, v in raw_dict.items():
            clean_k = TextUtils.normalize_text(k)
            clean_v = str(v).strip().upper() if v is not None else ""
            if clean_k and clean_v:
                normalized[clean_k] = clean_v
        return dict(sorted(normalized.items(), key=lambda item: len(item[0]), reverse=True))

    def _find_nomination_code(self, header_text: str) -> Optional[str]:
        clean_header = TextUtils.normalize_text(header_text)
        for nom_phrase, nom_code in self.sorted_nominations.items():
            pattern = (
                r'(?:^|[\s:;,.\-—()\[\]«»"])'
                + re.escape(nom_phrase)
                + r'(?:$|[\s:;,.\-—()\[\]«»"])'
            )
            if re.search(pattern, clean_header, flags=re.IGNORECASE):
                return nom_code
        return None

    @staticmethod
    def _get_cell_val(sheet: Any, col_letter: str, row: int) -> Any:
        if not col_letter:
            return None
        col_idx = column_index_from_string(col_letter)
        return sheet.cell(row=row, column=col_idx).value

    @staticmethod
    def _extract_row_zayavka_num(cell_val: Any) -> Optional[int]:
        """Извлекает номер заявки из ячейки Excel: '№ 15', '15', 'XV', '№ XV', '#IV', 'N XII'."""
        if cell_val is None:
            return None
        if isinstance(cell_val, float) and cell_val.is_integer():
            return int(cell_val)
        if isinstance(cell_val, int):
            return cell_val

        text = str(cell_val).strip()
        if not text:
            return None

        match_arabic = re.search(r"^(?:(?:№|#|N)\s*)?(\d+)$", text, flags=re.IGNORECASE)
        if match_arabic:
            return int(match_arabic.group(1))

        match_roman = re.search(r"^(?:(?:№|#|N)\s*)?([IVXLCDMХСМІ]+)$", text, flags=re.IGNORECASE)
        if match_roman:
            return TextUtils.roman_to_int(match_roman.group(1))

        return None

    def parse(self, excel_path: str) -> RenameMap:
        self.logger("\n--- Этап 1: Разбор таблицы Excel ---", "header")
        wb = openpyxl.load_workbook(excel_path, data_only=True)
        sheet = wb.active

        current_nom_code: Optional[str] = None
        missing_nom_title: Optional[str] = None
        rename_map: RenameMap = {}

        current_block_num: int = 1
        subblock_idx: int = 0
        perf_idx: int = 0

        for row in range(1, sheet.max_row + 1):
            val_fe = self._get_cell_val(sheet, self.col_fe, row)
            val_b = self._get_cell_val(sheet, self.col_zay, row)
            val_c = self._get_cell_val(sheet, self.col_name, row)

            str_c = str(val_c).strip() if val_c is not None else ""
            zay_num = self._extract_row_zayavka_num(val_b)

            if zay_num is not None:
                zay_num_padded = str(zay_num).zfill(3)

                if current_nom_code is None:
                    err_msg = (
                        f"Нет сокращения в справочнике для: '{missing_nom_title}'"
                        if missing_nom_title
                        else "Заявка идет до объявления первой номинации"
                    )
                    rename_map[zay_num] = (None, err_msg)
                else:
                    perf_idx += 1
                    manual_fe = TextUtils.extract_five_digit_code(val_fe) if self.col_fe else None
                    effective_subblock = max(subblock_idx, 1)
                    auto_fe = f"{current_block_num}{effective_subblock:02d}{perf_idx:02d}"
                    fe_code = manual_fe or auto_fe

                    new_name = TextUtils.format_filename_template(
                        template=self.filename_template,
                        fe=fe_code,
                        nom=current_nom_code,
                        zay=zay_num_padded,
                        name=str_c,
                    )
                    rename_map[zay_num] = (new_name, None)
            else:
                row_values = [
                    str(sheet.cell(row=row, column=col).value)
                    for col in range(1, sheet.max_column + 1)
                    if sheet.cell(row=row, column=col).value is not None
                ]
                header_text = re.sub(r"\s+", " ", " ".join(row_values)).strip()
                if not header_text:
                    continue

                detected_block = TextUtils.extract_block_number(header_text)
                if detected_block is not None and detected_block != current_block_num:
                    current_block_num = detected_block
                    subblock_idx = 0
                    perf_idx = 0
                    self.logger(f"  [Стр. {row:03d}] Переход к Блоку № {current_block_num}", "header")

                matched_code = self._find_nomination_code(header_text)
                if matched_code:
                    current_nom_code = matched_code
                    missing_nom_title = None
                    subblock_idx += 1
                    perf_idx = 0
                    sample_code = f"{current_block_num}{subblock_idx:02d}01"
                    self.logger(
                        f"  [Стр. {row:03d}] Подблок №{subblock_idx} (старт кода: {sample_code}) | '{current_nom_code}' <--- '{header_text}'",
                        "info",
                    )
                elif any(kw in header_text.lower() for kw in self.NOMINATION_KEYWORDS):
                    if detected_block is None:
                        current_nom_code = None
                        missing_nom_title = header_text
                        self.logger(f"  [ВНИМАНИЕ! Стр. {row:03d}] Номинация не в справочнике: '{header_text}'", "warn")

        self.logger(f"Загружено заявок из таблицы: {len(rename_map)}", "ok")
        return rename_map
