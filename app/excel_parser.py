import re
from dataclasses import dataclass
from typing import Any, Callable, Dict, Optional, Tuple
import openpyxl
from openpyxl.utils import column_index_from_string

from app.text_utils import TextUtils

LogCallback = Callable[[str, str], None]
RenameMap = Dict[int, Tuple[Optional[str], Optional[str]]]


@dataclass
class ZayavkaRecord:
    """Подробная запись о заявке из таблицы Excel."""
    zay_num: int
    zay_padded: str
    row_num: int
    block_num: int
    nom_code: Optional[str]
    fe_code: Optional[str]
    raw_name: str
    target_base_name: Optional[str]
    error_msg: Optional[str]


class ExcelParser:
    """Читает Excel-таблицу и формирует словарь переименования заявок."""

    NOMINATION_KEYWORDS = ("блок", "дефиле", "dance", "вокал", "дэнс", "шоу", "косплей")

    def __init__(
        self,
        nominations_dict: Dict[str, str],
        fe_mode: str = "auto",
        col_fe: str = "",
        col_zay: str = "B",
        col_name: str = "C",
        filename_template: str = "{fe} {nom} № {zay} {name}",
        fe_digits: int = 5,
        logger: Optional[LogCallback] = None,
    ):
        self.fe_mode = fe_mode if fe_mode in ("auto", "excel", "none") else "auto"
        self.col_fe = self._clean_col_letter(col_fe, "Столбец кода выступления")
        self.col_zay = self._clean_col_letter(col_zay, "Столбец номера заявки") or "B"
        self.col_name = self._clean_col_letter(col_name, "Столбец названия номера") or "C"
        self.filename_template = filename_template.strip() or "{fe} {nom} № {zay} {name}"
        self.fe_digits = max(3, min(10, int(fe_digits)))
        self.logger = logger or (lambda msg, tag="info": None)
        self.sorted_nominations = self._prepare_nominations(nominations_dict)

        if self.fe_mode == "excel" and not self.col_fe:
            raise ValueError("Выбран режим 'Брать код из таблицы Excel', но не указана буква столбца.")

    @staticmethod
    def _clean_col_letter(raw_col: str, field_label: str = "Столбец") -> str:
        cleaned = str(raw_col or "").strip().upper()
        if not cleaned:
            return ""
        letters = re.sub(r"[^A-Z]", "", cleaned)
        if not letters or letters != cleaned:
            raise ValueError(
                f"{field_label}: '{raw_col}' не является корректной латинской буквой столбца (например, A, B, C)."
            )
        try:
            column_index_from_string(letters)
        except ValueError as exc:
            raise ValueError(f"{field_label}: столбец '{letters}' выходит за пределы Excel.") from exc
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
        if cell_val is None:
            return None
        if isinstance(cell_val, float) and cell_val.is_integer():
            return int(cell_val)
        if isinstance(cell_val, int):
            return cell_val

        text = str(cell_val).strip()
        if not text:
            return None

        match_arabic = re.search(r"^(?:(?:№|#|N)\s*)?(\d+)(?:\s*[.)])?$", text, flags=re.IGNORECASE)
        if match_arabic:
            return int(match_arabic.group(1))

        match_roman = re.search(
            rf"^(?:(?:№|#|N)\s*)?({TextUtils.ROMAN_TOKEN_PATTERN})(?:\s*[.)])?$",
            text,
            flags=re.IGNORECASE,
        )
        if match_roman:
            return TextUtils.roman_to_int(match_roman.group(1))

        return None

    def parse_detailed(self, excel_path: str) -> Dict[int, ZayavkaRecord]:
        self.logger("\n--- Этап 1: Разбор таблицы Excel ---", "header")
        try:
            wb = openpyxl.load_workbook(excel_path, data_only=True)
        except PermissionError as exc:
            raise PermissionError(
                f"Файл '{excel_path}' заблокирован другой программой.\nЗакройте его в Excel и повторите попытку."
            ) from exc

        records: Dict[int, ZayavkaRecord] = {}
        try:
            sheet = wb.active
            current_nom_code: Optional[str] = None
            missing_nom_title: Optional[str] = None

            current_block_num: int = 1
            subblock_idx: int = 0
            perf_idx: int = 0

            for row in range(1, sheet.max_row + 1):
                val_fe = self._get_cell_val(sheet, self.col_fe, row) if self.fe_mode == "excel" else None
                val_b = self._get_cell_val(sheet, self.col_zay, row)
                val_c = self._get_cell_val(sheet, self.col_name, row)

                str_c = str(val_c).strip() if val_c is not None else ""
                zay_num = self._extract_row_zayavka_num(val_b)

                if zay_num is not None:
                    zay_num_padded = str(zay_num).zfill(3)

                    if zay_num in records:
                        prev_row = records[zay_num].row_num
                        self.logger(
                            f"  [ДУБЛЬ! Стр. {row:03d}] Заявка № {zay_num} уже встречалась в строке {prev_row:03d} — перезаписана!",
                            "warn",
                        )

                    if current_nom_code is None:
                        err_msg = (
                            f"Нет сокращения в справочнике для: '{missing_nom_title}'"
                            if missing_nom_title
                            else "Заявка идет до объявления первой номинации"
                        )
                        records[zay_num] = ZayavkaRecord(
                            zay_num=zay_num,
                            zay_padded=zay_num_padded,
                            row_num=row,
                            block_num=current_block_num,
                            nom_code=None,
                            fe_code=None,
                            raw_name=str_c,
                            target_base_name=None,
                            error_msg=err_msg,
                        )
                    else:
                        perf_idx += 1
                        fe_code: str = ""
                        fe_error: Optional[str] = None

                        if self.fe_mode == "auto":
                            effective_subblock = max(subblock_idx, 1)
                            fe_code = TextUtils.format_fe_code(
                                block=current_block_num,
                                sub=effective_subblock,
                                num=perf_idx,
                                digits=self.fe_digits,
                            )
                        elif self.fe_mode == "excel":
                            raw_fe = TextUtils.extract_raw_fe_code(val_fe)
                            if not raw_fe:
                                fe_error = f"Пустой код выступления в столбце {self.col_fe} (строка {row})"
                            else:
                                fe_code = raw_fe
                        else:  # "none"
                            fe_code = ""

                        if fe_error:
                            records[zay_num] = ZayavkaRecord(
                                zay_num=zay_num,
                                zay_padded=zay_num_padded,
                                row_num=row,
                                block_num=current_block_num,
                                nom_code=current_nom_code,
                                fe_code=None,
                                raw_name=str_c,
                                target_base_name=None,
                                error_msg=fe_error,
                            )
                        else:
                            new_name = TextUtils.format_filename_template(
                                template=self.filename_template,
                                fe=fe_code,
                                nom=current_nom_code,
                                zay=zay_num_padded,
                                name=str_c,
                            )
                            records[zay_num] = ZayavkaRecord(
                                zay_num=zay_num,
                                zay_padded=zay_num_padded,
                                row_num=row,
                                block_num=current_block_num,
                                nom_code=current_nom_code,
                                fe_code=fe_code or None,
                                raw_name=str_c,
                                target_base_name=new_name,
                                error_msg=None,
                            )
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
                        if self.fe_mode == "auto":
                            sample_code = TextUtils.format_fe_code(
                                block=current_block_num,
                                sub=subblock_idx,
                                num=1,
                                digits=self.fe_digits,
                            )
                            info_suffix = f" (старт кода: {sample_code})"
                        else:
                            info_suffix = ""
                        self.logger(
                            f"  [Стр. {row:03d}] Подблок №{subblock_idx}{info_suffix} | '{current_nom_code}' <--- '{header_text}'",
                            "info",
                        )
                    elif any(kw in header_text.lower() for kw in self.NOMINATION_KEYWORDS):
                        if detected_block is None:
                            current_nom_code = None
                            missing_nom_title = header_text
                            self.logger(f"  [ВНИМАНИЕ! Стр. {row:03d}] Номинация не в справочнике: '{header_text}'", "warn")
        finally:
            wb.close()
        self.logger(f"Загружено заявок из таблицы: {len(records)}", "ok")
        return records

    def parse(self, excel_path: str) -> RenameMap:
        detailed = self.parse_detailed(excel_path)
        return {
            z_id: (rec.target_base_name, rec.error_msg)
            for z_id, rec in detailed.items()
        }