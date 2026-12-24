"""Markaziy bank SP hisoboti uchun kredit ID raqamlarini yig'ish.

Bu skript:
1. Manba Excel (.xlsx) faylining E ustunidan 3-qatordan boshlab kredit ID raqamlarini o'qiydi.
2. Bo'sh qatorlarni tashlab ketadi va tartibni saqlagan holda dublikatlarni olib tashlaydi.
3. SP hisobot shablonini buzmasdan (bosh qismi, formulalar va birlashtirilgan kataklarni
   saqlagan holda) 8-qatordan boshlab barcha ustunlardagi eski katak qiymatlarini tozalaydi.
4. ID raqamlar soniga qarab 8-qatordan boshlab:
   - A ustuniga: tartib raqami (1, 2, 3, ...)
   - B ustuniga: "Капиталбанк"
   - C ustuniga: "01158" (matn formatida, boshidagi nol saqlanadi)
   - D ustuniga: dublikatsiz kredit ID raqami
5. Uchinchi DI (.xlsx) faylini A ustunidagi ID raqam orqali SP ga bog'lab,
   E:M ustunlarni to'ldiradi (J ustunidagi JSHSHIR raqamini "3,24118E+13"
   kabi ko'rinishdan to'liq raqamli matn formatiga keltirib yozadi).
6. To'rtinchi UKP (.xlsb / .xlsx / .xls) faylini eng avval tanlash oynasi orqali so'rab,
   D ustunidagi ID raqam orqali SP ga bog'lab, N:S ustunlarni to'ldiradi (R va S - sana).
7. Manba (SOURCE_FILE) faylining T va U ustunlaridan SP ning W va Y ustunlarini to'ldiradi.
8. SP ning T ustuniga S ustunidagi sanaga W ustunidagi oylar sonini qo'shuvchi
   EDATE formulasini (=EDATE(S8,W8)) sana formatida yozadi.
9. Beshinchi GP (.xlsx) faylini A ustunidagi ID raqam orqali SP ga bog'lab
   (VLOOKUP kabi birinchi uchragan qatordan), E va F ustunlar yig'indisini
   SP ning U ustuniga yozadi.
10. V ustuni hozircha bo'sh qoldiriladi, X ustuniga esa 0 yoziladi.
"""

from __future__ import annotations

import argparse
from collections.abc import Callable, Iterable, Iterator
import contextlib
from dataclasses import dataclass, field
import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
import sys
from typing import Any

import openpyxl
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import column_index_from_string

# ==============================================================================
# SOZLAMALAR (Fayl yo'llarini shu yerda o'zgartirishingiz yoki CLI orqali berishingiz mumkin)
# ==============================================================================
SOURCE_FILE = "manba.xlsx"          # Kredit ID raqamlari bor manba Excel fayl
DI_FILE = "DI.xlsx"                 # Qo'shimcha ma'lumotlar (E:M) olinadigan DI fayl
GP_FILE = "GP.xlsx"                 # U ustuni (E + F yig'indisi) olinadigan GP fayl
SP_TEMPLATE_FILE = "SP_shablon.xlsx"  # Markaziy bank SP hisobot shablon fayli
OUTPUT_FILE = ""                    # Bo'sh qoldirilsa: <shablon_nomi>_tayyor.xlsx yaratiladi

SOURCE_SHEET: str | None = None     # None bo'lsa - faol (birinchi) varaq olinadi
DI_SHEET: str | None = None         # None bo'lsa - faol (birinchi) varaq olinadi
UKP_SHEET: str | None = None        # None bo'lsa - birinchi varaq olinadi
GP_SHEET: str | None = None         # None bo'lsa - faol (birinchi) varaq olinadi
SP_SHEET: str | None = None         # None bo'lsa - faol (birinchi) varaq olinadi

SOURCE_COLUMN = "E"
SOURCE_START_ROW = 3
# SP ustuni -> SOURCE_FILE ustuni
SOURCE_TO_SP_COLUMN_MAP: dict[str, str] = {
    "W": "T",
    "Y": "U",
}
TARGET_COLUMN = "D"
TARGET_START_ROW = 8

ROW_NUMBER_COLUMN = "A"
BANK_NAME_COLUMN = "B"
BANK_NAME_VALUE = "Капиталбанк"
MFO_COLUMN = "C"
MFO_VALUE = "01158"

DI_ID_COLUMN = "A"
DI_START_ROW = 1
DI_TO_SP_COLUMN_MAP: dict[str, str] = {
    "E": "C",
    "F": "B",
    "G": "D",
    "H": "E",
    "I": "H",
    "J": "F",
    "K": "G",
    "L": "J",
    "M": "I",
}
PINFL_SP_COLUMN = "J"

UKP_ALLOWED_SUFFIXES: tuple[str, ...] = (".xlsb", ".xlsx", ".xls")
UKP_ID_COLUMN = "D"
UKP_START_ROW = 1
UKP_TO_SP_COLUMN_MAP: dict[str, str] = {
    "N": "AU",
    "O": "T",
    "P": "AL",
    "Q": "AA",
    "R": "J",
    "S": "K",
}
# UKP faylidan keladigan sana ustunlari (SP ustun harflari) va standart sana formati.
UKP_DATE_COLUMNS: set[str] = {"R", "S"}
SP_DATE_FORMAT = "dd.mm.yyyy"
_DATE_PARSE_FORMATS: tuple[str, ...] = ("%d.%m.%Y", "%Y-%m-%d", "%d/%m/%Y")

T_FORMULA_COLUMN = "T"
T_FORMULA_DATE_SOURCE_COLUMN = "S"
T_FORMULA_MONTHS_COLUMN = "W"

GP_ID_COLUMN = "A"
GP_START_ROW = 1
GP_SUM_SP_COLUMN = "U"
GP_SUM_COLUMNS: tuple[str, ...] = ("E", "F")

X_DEFAULT_COLUMN = "X"
X_DEFAULT_VALUE = 0


@dataclass
class PopulateResult:
    """SP hisobotini to'ldirish natijalari."""

    output_path: Path
    matched_count: int = 0
    unmatched_ids: list[Any] = field(default_factory=list)
    truncated_pinfl_count: int = 0
    ukp_matched_count: int = 0
    ukp_unmatched_ids: list[Any] = field(default_factory=list)
    gp_matched_count: int = 0
    gp_unmatched_ids: list[Any] = field(default_factory=list)


def _validate_excel_path(
    file_path: Path,
    label: str,
    allowed_suffixes: tuple[str, ...] = (".xlsx",),
) -> None:
    """Excel fayl mavjudligini va ruxsat etilgan kengaytmasini tekshiradi."""
    if not file_path.exists():
        raise FileNotFoundError(f"{label} topilmadi: {file_path}")
    if not file_path.is_file():
        raise ValueError(f"{label} fayl emas: {file_path}")
    normalized_suffixes = tuple(s.lower() for s in allowed_suffixes)
    if file_path.suffix.lower() not in normalized_suffixes:
        expected = ", ".join(normalized_suffixes)
        raise ValueError(
            f"{label} faqat {expected} formatda bo'lishi kerak, "
            f"berilgan fayl: {file_path.name}"
        )


def _validate_xlsx_path(file_path: Path, label: str) -> None:
    """Excel (.xlsx) fayl mavjudligini va kengaytmasini tekshiradi."""
    _validate_excel_path(file_path, label, allowed_suffixes=(".xlsx",))


def select_ukp_file(initial_dir: Path | None = None) -> Path:
    """UKP faylini tanlash uchun Windows fayl tanlash oynasini ochadi."""
    import tkinter as tk
    from tkinter import filedialog

    start_dir = (
        str(initial_dir)
        if initial_dir is not None and initial_dir.exists()
        else str(Path.cwd())
    )
    root = tk.Tk()
    try:
        root.withdraw()
        try:
            root.attributes("-topmost", True)
        except tk.TclError:
            pass

        selected = filedialog.askopenfilename(
            parent=root,
            title="UKP faylini tanlang",
            initialdir=start_dir,
            filetypes=[
                ("Excel fayllari", "*.xlsb *.xlsx *.xls"),
                ("Excel Binary (*.xlsb)", "*.xlsb"),
                ("Excel Workbook (*.xlsx)", "*.xlsx"),
                ("Excel 97-2003 (*.xls)", "*.xls"),
                ("Barcha fayllar", "*.*"),
            ],
        )
    finally:
        root.destroy()

    if not selected:
        raise RuntimeError("UKP fayli tanlanmadi (bekor qilindi).")
    return Path(selected)


def _select_worksheet(wb: openpyxl.Workbook, sheet_name: str | None, label: str):
    """Ko'rsatilgan varaqni yoki faol varaqni qaytaradi."""
    if sheet_name is None:
        return wb.active
    if sheet_name not in wb.sheetnames:
        available = ", ".join(wb.sheetnames)
        raise ValueError(
            f"{label} faylida '{sheet_name}' varag'i topilmadi. Mavjud varaqlar: {available}"
        )
    return wb[sheet_name]


def _resolve_sp_columns(columns: Iterable[str]) -> list[tuple[str, int]]:
    """Ustun harflarini bir marta (HARF, 1-asosli indeks) juftligiga o'giradi."""
    return [
        (col.upper(), column_index_from_string(col.upper()))
        for col in columns
    ]


def normalize_loan_id(value: Any) -> tuple[Any, str] | None:
    """Katak qiymatini (yoziladigan_qiymat, solishtirish_kaliti) ko'rinishiga keltiradi.

    - Bo'sh yoki faqat probeldan iborat matn uchun None qaytaradi.
    - "12345" va 12345 bir xil kalit ("12345") bilan dublikat sifatida aniqlanadi.
    - "00123" (boshida nollari bor ID) esa o'z ko'rinishida ("00123") saqlanadi va
      123 bilan birlashtirilib yuborilmaydi.
    """
    if value is None:
        return None
    if isinstance(value, str):
        cleaned = value.strip()
        return (cleaned, cleaned) if cleaned else None
    if isinstance(value, (bool, int)):
        return value, str(value)
    if isinstance(value, float):
        if value.is_integer():
            int_val = int(value)
            return int_val, str(int_val)
        return value, str(value)

    text = str(value).strip()
    return (value, text) if text else None


def format_pinfl(value: Any) -> tuple[str | None, bool]:
    """JSHSHIR (PINFL) qiymatini ilmiy ko'rinishsiz (E+13 siz) matnga aylantiradi.

    Returns:
        (formatted_text, possibly_truncated)
        possibly_truncated True bo'lsa, manba faylda qiymat matn sifatida
        allaqachon qisqartirib saqlangan (masalan: "3,24118E+13").
    """
    if value is None:
        return None, False
    if isinstance(value, (bool, int)):
        return str(value), False
    if isinstance(value, float):
        dec_val = Decimal(str(value))
        if dec_val.is_finite() and dec_val == dec_val.to_integral_value():
            return format(dec_val.to_integral_value(), "f"), False
        return str(value), False
    if isinstance(value, str):
        cleaned = value.strip().replace("\u00a0", "").replace(" ", "")
        if not cleaned:
            return None, False
        if cleaned.isascii() and cleaned.isdigit():
            return cleaned, False

        normalized_num = cleaned.replace(",", ".")
        try:
            dec_val = Decimal(normalized_num)
        except InvalidOperation:
            return value.strip(), False

        if dec_val.is_finite() and dec_val >= 0 and dec_val == dec_val.to_integral_value():
            result = format(dec_val.to_integral_value(), "f")
            lowered = normalized_num.lower()
            if "e" in lowered:
                mantissa = lowered.split("e", 1)[0]
                sig_digits = sum(ch.isdigit() for ch in mantissa)
                possibly_truncated = sig_digits < len(result)
            else:
                possibly_truncated = False
            return result, possibly_truncated
        return value.strip(), False

    text = str(value).strip()
    return (text, False) if text else (None, False)


def _strip_midnight_time(dt: datetime.datetime) -> datetime.date | datetime.datetime:
    """Soat qismi 00:00:00 bo'lsa datetime ni date ga aylantiradi."""
    if dt.hour == 0 and dt.minute == 0 and dt.second == 0 and dt.microsecond == 0:
        return dt.date()
    return dt


def normalize_excel_date(
    value: Any,
    allow_excel_serial: bool = False,
    excel_date_converter: Callable[[int | float], datetime.datetime | None] | None = None,
) -> Any:
    """Qiymatni iloji bo'lsa Excel sanasiga (datetime.date/datetime) aylantiradi."""
    if value is None:
        return None
    if isinstance(value, datetime.datetime):
        return _strip_midnight_time(value)
    if isinstance(value, datetime.date):
        return value
    if (
        allow_excel_serial
        and isinstance(value, (int, float))
        and not isinstance(value, bool)
    ):
        converter = excel_date_converter
        if converter is None:
            import pyxlsb

            converter = pyxlsb.convert_date
        dt = converter(value)
        return _strip_midnight_time(dt) if dt is not None else None
    if isinstance(value, str):
        cleaned = value.strip()
        if not cleaned:
            return None
        strptime = datetime.datetime.strptime
        for fmt in _DATE_PARSE_FORMATS:
            try:
                return strptime(cleaned, fmt).date()
            except ValueError:
                continue
        return cleaned
    return value


def _parse_decimal_number(value: Any) -> Decimal | None:
    """Katak qiymatini aniq Decimal songa aylantiradi (bo'sh katak uchun None)."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, int):
        return Decimal(value)
    if isinstance(value, float):
        dec_val = Decimal(str(value))
        return dec_val if dec_val.is_finite() else None
    if isinstance(value, Decimal):
        return value if value.is_finite() else None
    if isinstance(value, str):
        cleaned = value.strip().replace("\u00a0", "").replace(" ", "")
        if cleaned in ("", "-"):
            return None
        if "," in cleaned and "." in cleaned:
            if cleaned.rfind(",") > cleaned.rfind("."):
                cleaned = cleaned.replace(".", "").replace(",", ".")
            else:
                cleaned = cleaned.replace(",", "")
        elif "," in cleaned:
            if cleaned.count(",") == 1:
                cleaned = cleaned.replace(",", ".")
            else:
                cleaned = cleaned.replace(",", "")
        try:
            dec_val = Decimal(cleaned)
        except InvalidOperation as exc:
            raise ValueError(f"Raqamga aylantirib bo'lmaydigan qiymat: {value!r}") from exc
        return dec_val if dec_val.is_finite() else None
    raise ValueError(f"Raqamga aylantirib bo'lmaydigan qiymat: {value!r}")


def sum_numeric_values(values: list[Any]) -> int | float | None:
    """Berilgan qiymatlarni aniq Decimal yordamida qo'shadi (barchasi bo'sh bo'lsa None)."""
    total = Decimal(0)
    has_value = False
    for val in values:
        dec_val = _parse_decimal_number(val)
        if dec_val is not None:
            total += dec_val
            has_value = True
    if not has_value:
        return None
    return int(total) if total == total.to_integral_value() else float(total)


def _extract_tuple_cell(row: tuple[Any, ...], col_idx_0: int) -> Any:
    """0-asosli ustun indeksidan tuple qiymatini oladi."""
    return row[col_idx_0] if col_idx_0 < len(row) else None


def _extract_xlsb_cell(row: list[Any], col_idx_0: int) -> Any:
    """pyxlsb qatoridan O(1) (dense) yoki qidiruv (sparse) orqali qiymat oladi."""
    if col_idx_0 < len(row) and row[col_idx_0].c == col_idx_0:
        return row[col_idx_0].v
    for cell in row:
        if cell.c == col_idx_0:
            return cell.v
    return None


def _extract_xls_cell(ctx: tuple[Any, int, int, Any], col_idx_0: int) -> Any:
    """xlrd varaqdan faqat kerakli katak qiymatini o'qiydi."""
    ws, row_idx, datemode, xlrd_mod = ctx
    if col_idx_0 >= ws.ncols:
        return None
    cell = ws.cell(row_idx, col_idx_0)
    ctype = cell.ctype
    if ctype in (xlrd_mod.XL_CELL_EMPTY, xlrd_mod.XL_CELL_BLANK):
        return None
    if ctype == xlrd_mod.XL_CELL_DATE:
        return xlrd_mod.xldate_as_datetime(cell.value, datemode)
    if ctype == xlrd_mod.XL_CELL_BOOLEAN:
        return bool(cell.value)
    return cell.value


def _iter_xlsx_rows(
    path: Path,
    sheet_name: str | None,
    label: str,
    start_row: int,
    max_col_idx: int,
) -> Iterator[tuple[Any, ...]]:
    """openpyxl yordamida .xlsx fayl qatorlarini oqim sifatida qaytaradi."""
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        ws = _select_worksheet(wb, sheet_name, label)
        yield from ws.iter_rows(
            min_row=start_row,
            min_col=1,
            max_col=max_col_idx,
            values_only=True,
        )
    finally:
        wb.close()


def _iter_xlsb_rows_raw(
    path: Path,
    sheet_name: str | None,
    label: str,
    start_row: int,
) -> Iterator[list[Any]]:
    """pyxlsb yordamida .xlsb qatorlarini ortiqcha nusxa olmasdan qaytaradi."""
    try:
        import pyxlsb
    except ImportError as exc:
        raise RuntimeError(
            f".xlsb formatdagi {label} faylini o'qish uchun 'pyxlsb' kutubxonasi kerak. "
            "O'rnatish: pip install pyxlsb"
        ) from exc

    with pyxlsb.open_workbook(str(path)) as wb:
        if sheet_name is None:
            if not wb.sheets:
                raise ValueError(f"{label} faylida birorta ham varaq topilmadi: {path}")
            sheet_target: int | str = 1  # pyxlsb da varaq indeksi 1 dan boshlanadi
        else:
            if sheet_name not in wb.sheets:
                available = ", ".join(wb.sheets)
                raise ValueError(
                    f"{label} faylida '{sheet_name}' varag'i topilmadi. "
                    f"Mavjud varaqlar: {available}"
                )
            sheet_target = sheet_name

        with wb.get_sheet(sheet_target) as ws:
            for row in ws.rows(sparse=True):
                if row and row[0].r + 1 >= start_row:
                    yield row


def _iter_xls_rows_ctx(
    path: Path,
    sheet_name: str | None,
    label: str,
    start_row: int,
) -> Iterator[tuple[Any, int, int, Any]]:
    """xlrd yordamida eski .xls fayl qator kontekstini qaytaradi (faqat kerakli kataklar o'qiladi)."""
    try:
        import xlrd
    except ImportError as exc:
        raise RuntimeError(
            f"Eski .xls formatdagi {label} faylini o'qish uchun 'xlrd' kutubxonasi kerak. "
            "O'rnatish: pip install xlrd (yoki faylni .xlsb / .xlsx formatda saqlang)."
        ) from exc

    wb = xlrd.open_workbook(str(path), on_demand=True)
    try:
        if sheet_name is None:
            if wb.nsheets == 0:
                raise ValueError(f"{label} faylida birorta ham varaq topilmadi: {path}")
            ws = wb.sheet_by_index(0)
        else:
            available = wb.sheet_names()
            if sheet_name not in available:
                raise ValueError(
                    f"{label} faylida '{sheet_name}' varag'i topilmadi. "
                    f"Mavjud varaqlar: {', '.join(available)}"
                )
            ws = wb.sheet_by_name(sheet_name)

        datemode = wb.datemode
        for row_idx in range(start_row - 1, ws.nrows):
            yield (ws, row_idx, datemode, xlrd)
    finally:
        wb.release_resources()


def _open_row_extractor_stream(
    path: Path,
    sheet_name: str | None,
    label: str,
    start_row: int,
    max_col_idx: int,
) -> tuple[Iterator[Any], Callable[[Any, int], Any], str]:
    """Fayl kengaytmasiga mos qator oqimi va katak o'quvchi funksiyani qaytaradi."""
    suffix = path.suffix.lower()
    if suffix == ".xlsb":
        return (
            _iter_xlsb_rows_raw(path, sheet_name, label, start_row),
            _extract_xlsb_cell,
            suffix,
        )
    if suffix == ".xlsx":
        return (
            _iter_xlsx_rows(path, sheet_name, label, start_row, max_col_idx),
            _extract_tuple_cell,
            suffix,
        )
    return (
        _iter_xls_rows_ctx(path, sheet_name, label, start_row),
        _extract_xls_cell,
        suffix,
    )


def _read_excel_lookup(
    file_path: Path,
    label: str,
    allowed_suffixes: tuple[str, ...],
    sheet_name: str | None,
    id_column: str,
    source_columns: Iterable[str],
    start_row: int,
    needed_ids: set[str] | None,
    transform_values: Callable[[list[Any], str], dict[str, Any]],
) -> tuple[dict[str, dict[str, Any]], int]:
    """Excel fayldan ID bo'yicha VLOOKUP (birinchi mos qator) lug'atini yig'adi.

    needed_ids berilsa, faqat kerakli ID lar xotiraga olinadi va barchasi topilgach
    fayl o'qish darhol to'xtatiladi.
    """
    _validate_excel_path(file_path, f"{label} fayl", allowed_suffixes=allowed_suffixes)
    if needed_ids is not None and len(needed_ids) == 0:
        return {}, 0

    id_col_idx = column_index_from_string(id_column.upper())
    val_col_indices = [column_index_from_string(col.upper()) for col in source_columns]
    max_col_idx = max([id_col_idx, *val_col_indices])
    id_col_0 = id_col_idx - 1
    val_cols_0 = tuple(idx - 1 for idx in val_col_indices)

    row_stream, get_cell, suffix = _open_row_extractor_stream(
        path=file_path,
        sheet_name=sheet_name,
        label=label,
        start_row=start_row,
        max_col_idx=max_col_idx,
    )

    lookup: dict[str, dict[str, Any]] = {}
    duplicate_count = 0
    needed_len = len(needed_ids) if needed_ids is not None else None

    with contextlib.closing(row_stream):
        for row_ctx in row_stream:
            raw_id = get_cell(row_ctx, id_col_0)
            normalized = normalize_loan_id(raw_id)
            if normalized is None:
                continue

            _, dedup_key = normalized
            if needed_ids is not None and dedup_key not in needed_ids:
                continue
            if dedup_key in lookup:
                duplicate_count += 1
                continue

            raw_values = [get_cell(row_ctx, col_0) for col_0 in val_cols_0]
            lookup[dedup_key] = transform_values(raw_values, suffix)

            if needed_len is not None and len(lookup) == needed_len:
                break

    return lookup, duplicate_count


def read_di_lookup(
    di_path: Path,
    sheet_name: str | None = None,
    id_column: str = DI_ID_COLUMN,
    column_map: dict[str, str] = DI_TO_SP_COLUMN_MAP,
    start_row: int = DI_START_ROW,
    needed_ids: set[str] | None = None,
) -> tuple[dict[str, dict[str, Any]], int]:
    """DI Excel faylidan ID (A ustun) bo'yicha E:M ma'lumotlar lug'atini tuzadi."""
    sp_cols = tuple(sp_col.upper() for sp_col in column_map)
    src_cols = tuple(column_map.values())

    def _build_di_row(raw_values: list[Any], _suffix: str) -> dict[str, Any]:
        return dict(zip(sp_cols, raw_values))

    return _read_excel_lookup(
        file_path=di_path,
        label="DI",
        allowed_suffixes=(".xlsx",),
        sheet_name=sheet_name,
        id_column=id_column,
        source_columns=src_cols,
        start_row=start_row,
        needed_ids=needed_ids,
        transform_values=_build_di_row,
    )


def read_ukp_lookup(
    ukp_path: Path,
    sheet_name: str | None = None,
    id_column: str = UKP_ID_COLUMN,
    column_map: dict[str, str] = UKP_TO_SP_COLUMN_MAP,
    start_row: int = UKP_START_ROW,
    needed_ids: set[str] | None = None,
    date_sp_columns: set[str] | None = UKP_DATE_COLUMNS,
) -> tuple[dict[str, dict[str, Any]], int]:
    """UKP (.xlsb/.xlsx/.xls) faylidan D ustuni bo'yicha N:S lug'atini tuzadi."""
    sp_cols = tuple(sp_col.upper() for sp_col in column_map)
    src_cols = tuple(column_map.values())
    date_cols_upper = {c.upper() for c in (date_sp_columns or set())}
    date_flags = tuple(sp_col in date_cols_upper for sp_col in sp_cols)

    xlsb_date_converter = None
    if ukp_path.suffix.lower() == ".xlsb" and date_cols_upper:
        try:
            import pyxlsb

            xlsb_date_converter = pyxlsb.convert_date
        except ImportError:
            pass

    def _build_ukp_row(raw_values: list[Any], suffix: str) -> dict[str, Any]:
        allow_serial = suffix == ".xlsb"
        row_dict: dict[str, Any] = {}
        for sp_col, val, is_date in zip(sp_cols, raw_values, date_flags):
            if is_date:
                val = normalize_excel_date(
                    val,
                    allow_excel_serial=allow_serial,
                    excel_date_converter=xlsb_date_converter,
                )
            row_dict[sp_col] = val
        return row_dict

    return _read_excel_lookup(
        file_path=ukp_path,
        label="UKP",
        allowed_suffixes=UKP_ALLOWED_SUFFIXES,
        sheet_name=sheet_name,
        id_column=id_column,
        source_columns=src_cols,
        start_row=start_row,
        needed_ids=needed_ids,
        transform_values=_build_ukp_row,
    )


def read_gp_lookup(
    gp_path: Path,
    sheet_name: str | None = None,
    id_column: str = GP_ID_COLUMN,
    sum_columns: tuple[str, ...] = GP_SUM_COLUMNS,
    target_sp_column: str = GP_SUM_SP_COLUMN,
    start_row: int = GP_START_ROW,
    needed_ids: set[str] | None = None,
) -> tuple[dict[str, dict[str, Any]], int]:
    """GP (.xlsx) faylidan A ustuni bo'yicha birinchi qatordagi E+F yig'indisini oladi."""
    target_col = target_sp_column.upper()

    def _build_gp_row(raw_values: list[Any], _suffix: str) -> dict[str, Any]:
        return {target_col: sum_numeric_values(raw_values)}

    return _read_excel_lookup(
        file_path=gp_path,
        label="GP",
        allowed_suffixes=(".xlsx",),
        sheet_name=sheet_name,
        id_column=id_column,
        source_columns=sum_columns,
        start_row=start_row,
        needed_ids=needed_ids,
        transform_values=_build_gp_row,
    )


def read_source_data(
    source_path: Path,
    sheet_name: str | None = None,
    id_column: str = SOURCE_COLUMN,
    column_map: dict[str, str] = SOURCE_TO_SP_COLUMN_MAP,
    start_row: int = SOURCE_START_ROW,
) -> tuple[list[Any], dict[str, dict[str, Any]], int, int]:
    """Manba Excel faylidan noyob ID lar va qo'shimcha ustunlarni bir marta o'qib oladi.

    Dublikat ID lar uchraganda Excel VLOOKUP kabi birinchi uchragan qator olinadi.

    Returns:
        (unique_ids, source_lookup, total_non_empty, duplicate_count)
    """
    _validate_xlsx_path(source_path, "Manba fayl")
    id_col_idx = column_index_from_string(id_column.upper())
    resolved_cols = [
        (sp_col.upper(), column_index_from_string(src_col.upper()) - 1)
        for sp_col, src_col in column_map.items()
    ]
    max_col_idx = max([id_col_idx, *(col_0 + 1 for _, col_0 in resolved_cols)])
    id_col_0 = id_col_idx - 1

    unique_ids: list[Any] = []
    source_lookup: dict[str, dict[str, Any]] = {}
    total_non_empty = 0
    duplicate_count = 0

    row_stream = _iter_xlsx_rows(source_path, sheet_name, "Manba", start_row, max_col_idx)
    with contextlib.closing(row_stream):
        for row in row_stream:
            raw_value = row[id_col_0] if id_col_0 < len(row) else None
            normalized = normalize_loan_id(raw_value)
            if normalized is None:
                continue

            total_non_empty += 1
            output_value, dedup_key = normalized
            if dedup_key in source_lookup:
                duplicate_count += 1
                continue

            unique_ids.append(output_value)
            row_len = len(row)
            source_lookup[dedup_key] = {
                sp_col: (row[col_0] if col_0 < row_len else None)
                for sp_col, col_0 in resolved_cols
            }

    return unique_ids, source_lookup, total_non_empty, duplicate_count


def read_unique_loan_ids(
    source_path: Path,
    sheet_name: str | None = None,
    column: str = SOURCE_COLUMN,
    start_row: int = SOURCE_START_ROW,
) -> tuple[list[Any], int, int]:
    """Manba Excel faylidan faqat dublikatsiz kredit ID raqamlarini qaytaradi."""
    unique_ids, _source_lookup, total_non_empty, duplicate_count = read_source_data(
        source_path=source_path,
        sheet_name=sheet_name,
        id_column=column,
        column_map={},
        start_row=start_row,
    )
    return unique_ids, total_non_empty, duplicate_count


def resolve_output_path(template_path: Path, output_path: Path | None) -> Path:
    """Chiqish fayli yo'lini aniqlaydi va shablon ustiga yozilib ketishini oldini oladi."""
    if output_path is None or str(output_path).strip() == "":
        candidate = template_path.with_name(
            f"{template_path.stem}_tayyor{template_path.suffix}"
        )
    else:
        candidate = output_path

    resolved_template = template_path.resolve()
    resolved_output = candidate.resolve()
    if resolved_output == resolved_template:
        raise ValueError(
            "Chiqish fayli shablon fayli bilan bir xil bo'lishi mumkin emas! "
            "Asl SP shablonni buzmaslik uchun boshqa fayl nomini bering."
        )
    return resolved_output


def clear_cells_from_row(ws, start_row: int = TARGET_START_ROW) -> int:
    """Berilgan qatordan boshlab barcha ustunlardagi katak qiymatlarini tozalaydi.

    ws._cells bo'yicha yurish katta/siyrak jadvallarda ortiqcha bo'sh Cell obyektlari
    yaratmaydi. Katak dizayni (shrift, chegara) va birlashtirilgan kataklar saqlanib qoladi.
    """
    cleared_count = 0
    for (row_idx, _col_idx), cell in ws._cells.items():
        if row_idx >= start_row and not isinstance(cell, MergedCell):
            if cell.value is not None:
                cell.value = None
                cleared_count += 1
    return cleared_count


def _write_cell(
    ws,
    row_idx: int,
    col_letter: str,
    col_idx: int,
    value: Any,
    number_format: str | None = None,
    default_number_format: str | None = None,
) -> None:
    """Katakka qiymat yozadi; agar birlashtirilgan (merged) katak bo'lsa xato beradi."""
    cell = ws.cell(row=row_idx, column=col_idx)
    if isinstance(cell, MergedCell):
        raise ValueError(
            f"SP shablondagi {col_letter}{row_idx} katagi birlashtirilgan (merged) "
            "katakning bir qismi. Ustun yoki boshlanish qatorini tekshiring."
        )
    # openpyxl sana yozilganda General ni avtomatik yyyy-mm-dd ga almashtiradi,
    # shuning uchun oldindan tekshirib olamiz.
    had_general_format = cell.number_format in (None, "", "General")
    cell.value = value
    if number_format is not None:
        cell.number_format = number_format
    elif default_number_format is not None and had_general_format:
        cell.number_format = default_number_format


def build_t_formula(
    row_idx: int,
    date_col: str = T_FORMULA_DATE_SOURCE_COLUMN,
    months_col: str = T_FORMULA_MONTHS_COLUMN,
) -> str:
    """S ustunidagi sanaga W ustunidagi oylar sonini qo'shuvchi Excel formulasini tuzadi."""
    d_col = date_col.upper()
    m_col = months_col.upper()
    return f"=EDATE({d_col}{row_idx},{m_col}{row_idx})"


def _write_plain_mapped_row(
    ws,
    row_idx: int,
    mapped_row: dict[str, Any],
    resolved_cols: list[tuple[str, int]],
) -> None:
    """Oddiy qiymatli ustunlarni (None dan tashqari) qatorga yozadi."""
    for sp_col, sp_col_idx in resolved_cols:
        raw_val = mapped_row.get(sp_col)
        if raw_val is not None:
            _write_cell(ws, row_idx, sp_col, sp_col_idx, raw_val)


def _write_di_row(
    ws,
    row_idx: int,
    di_row: dict[str, Any],
    resolved_di_cols: list[tuple[str, int]],
    pinfl_letter: str,
) -> int:
    """DI qatorini yozadi va qisqartirilgan JSHSHIR sonini (0 yoki 1) qaytaradi."""
    truncated = 0
    for sp_col, sp_col_idx in resolved_di_cols:
        raw_val = di_row.get(sp_col)
        if sp_col == pinfl_letter:
            formatted_pinfl, possibly_truncated = format_pinfl(raw_val)
            if possibly_truncated:
                truncated = 1
            if formatted_pinfl is not None:
                _write_cell(
                    ws,
                    row_idx,
                    sp_col,
                    sp_col_idx,
                    formatted_pinfl,
                    number_format="@",
                )
        elif raw_val is not None:
            _write_cell(ws, row_idx, sp_col, sp_col_idx, raw_val)
    return truncated


def _write_ukp_row(
    ws,
    row_idx: int,
    ukp_row: dict[str, Any],
    resolved_ukp_cols: list[tuple[str, int]],
    ukp_date_cols_upper: set[str],
    date_number_format: str,
) -> None:
    """UKP qatorini sana ustunlari formatini hisobga olgan holda yozadi."""
    for sp_col, sp_col_idx in resolved_ukp_cols:
        raw_val = ukp_row.get(sp_col)
        if raw_val is None:
            continue
        default_fmt = (
            date_number_format
            if (
                sp_col in ukp_date_cols_upper
                and isinstance(raw_val, (datetime.date, datetime.datetime))
            )
            else None
        )
        _write_cell(
            ws,
            row_idx,
            sp_col,
            sp_col_idx,
            raw_val,
            default_number_format=default_fmt,
        )


def populate_sp_report(
    template_path: Path,
    output_path: Path | None,
    loan_ids: list[Any],
    sheet_name: str | None = None,
    target_column: str = TARGET_COLUMN,
    start_row: int = TARGET_START_ROW,
    row_number_column: str = ROW_NUMBER_COLUMN,
    bank_name_column: str = BANK_NAME_COLUMN,
    bank_name: str = BANK_NAME_VALUE,
    mfo_column: str = MFO_COLUMN,
    mfo_code: str = MFO_VALUE,
    di_lookup: dict[str, dict[str, Any]] | None = None,
    di_column_map: dict[str, str] = DI_TO_SP_COLUMN_MAP,
    pinfl_sp_column: str = PINFL_SP_COLUMN,
    ukp_lookup: dict[str, dict[str, Any]] | None = None,
    ukp_column_map: dict[str, str] = UKP_TO_SP_COLUMN_MAP,
    ukp_date_columns: set[str] = UKP_DATE_COLUMNS,
    date_number_format: str = SP_DATE_FORMAT,
    source_lookup: dict[str, dict[str, Any]] | None = None,
    source_column_map: dict[str, str] = SOURCE_TO_SP_COLUMN_MAP,
    t_formula_column: str = T_FORMULA_COLUMN,
    t_date_source_column: str = T_FORMULA_DATE_SOURCE_COLUMN,
    t_months_column: str = T_FORMULA_MONTHS_COLUMN,
    gp_lookup: dict[str, dict[str, Any]] | None = None,
    gp_sp_columns: tuple[str, ...] = (GP_SUM_SP_COLUMN,),
    x_column: str = X_DEFAULT_COLUMN,
    x_value: Any = X_DEFAULT_VALUE,
) -> PopulateResult:
    """SP shablonini buzmasdan, 8-qatordan pastini tozalab barcha ustunlarni to'ldiradi."""
    _validate_xlsx_path(template_path, "SP shablon fayl")
    final_output_path = resolve_output_path(template_path, output_path)

    row_num_letter = row_number_column.upper()
    bank_letter = bank_name_column.upper()
    mfo_letter = mfo_column.upper()
    id_letter = target_column.upper()
    pinfl_letter = pinfl_sp_column.upper()
    t_col_letter = t_formula_column.upper()
    x_col_letter = x_column.upper()
    t_date_col_upper = t_date_source_column.upper()
    t_months_col_upper = t_months_column.upper()
    ukp_date_cols_upper = {c.upper() for c in ukp_date_columns}

    row_num_col_idx = column_index_from_string(row_num_letter)
    bank_col_idx = column_index_from_string(bank_letter)
    mfo_col_idx = column_index_from_string(mfo_letter)
    id_col_idx = column_index_from_string(id_letter)
    t_col_idx = column_index_from_string(t_col_letter)
    x_col_idx = column_index_from_string(x_col_letter)

    resolved_source_cols = _resolve_sp_columns(source_column_map)
    resolved_di_cols = _resolve_sp_columns(di_column_map)
    resolved_ukp_cols = _resolve_sp_columns(ukp_column_map)
    resolved_gp_cols = _resolve_sp_columns(gp_sp_columns)

    wb = openpyxl.load_workbook(template_path, data_only=False)
    try:
        ws = _select_worksheet(wb, sheet_name, "SP shablon")

        # 8-qatordan boshlab barcha ustunlardagi eski qiymat va formulalarni tozalash
        clear_cells_from_row(ws, start_row=start_row)

        matched_count = 0
        unmatched_ids: list[Any] = []
        truncated_pinfl_count = 0
        ukp_matched_count = 0
        ukp_unmatched_ids: list[Any] = []
        gp_matched_count = 0
        gp_unmatched_ids: list[Any] = []

        mfo_text = str(mfo_code)
        for offset, loan_id in enumerate(loan_ids):
            row_idx = start_row + offset
            _write_cell(ws, row_idx, row_num_letter, row_num_col_idx, offset + 1)
            _write_cell(ws, row_idx, bank_letter, bank_col_idx, bank_name)
            _write_cell(ws, row_idx, mfo_letter, mfo_col_idx, mfo_text, number_format="@")
            _write_cell(ws, row_idx, id_letter, id_col_idx, loan_id)

            normalized = normalize_loan_id(loan_id)
            loan_key = normalized[1] if normalized is not None else str(loan_id)

            if di_lookup is not None:
                di_row = di_lookup.get(loan_key)
                if di_row is None:
                    unmatched_ids.append(loan_id)
                else:
                    matched_count += 1
                    truncated_pinfl_count += _write_di_row(
                        ws, row_idx, di_row, resolved_di_cols, pinfl_letter
                    )

            if ukp_lookup is not None:
                ukp_row = ukp_lookup.get(loan_key)
                if ukp_row is None:
                    ukp_unmatched_ids.append(loan_id)
                else:
                    ukp_matched_count += 1
                    _write_ukp_row(
                        ws,
                        row_idx,
                        ukp_row,
                        resolved_ukp_cols,
                        ukp_date_cols_upper,
                        date_number_format,
                    )

            if source_lookup is not None:
                src_row = source_lookup.get(loan_key)
                if src_row is not None:
                    _write_plain_mapped_row(ws, row_idx, src_row, resolved_source_cols)

            if gp_lookup is not None:
                gp_row = gp_lookup.get(loan_key)
                if gp_row is None:
                    gp_unmatched_ids.append(loan_id)
                else:
                    gp_matched_count += 1
                    _write_plain_mapped_row(ws, row_idx, gp_row, resolved_gp_cols)

            t_formula = build_t_formula(
                row_idx,
                date_col=t_date_col_upper,
                months_col=t_months_col_upper,
            )
            _write_cell(
                ws,
                row_idx,
                t_col_letter,
                t_col_idx,
                t_formula,
                default_number_format=date_number_format,
            )
            _write_cell(ws, row_idx, x_col_letter, x_col_idx, x_value)

        final_output_path.parent.mkdir(parents=True, exist_ok=True)
        wb.save(final_output_path)
        return PopulateResult(
            output_path=final_output_path,
            matched_count=matched_count,
            unmatched_ids=unmatched_ids,
            truncated_pinfl_count=truncated_pinfl_count,
            ukp_matched_count=ukp_matched_count,
            ukp_unmatched_ids=ukp_unmatched_ids,
            gp_matched_count=gp_matched_count,
            gp_unmatched_ids=gp_unmatched_ids,
        )
    finally:
        wb.close()


def _print_lookup_stats(
    label: str,
    matched: int,
    total: int,
    duplicates: int,
    unmatched: list[Any],
) -> None:
    """Manba bo'yicha bog'lanish va dublikat statistikasini chiqaradi."""
    print(f"{label} fayldan bog'langan ID lar: {matched} / {total}")
    if duplicates > 0:
        print(
            f"{label} fayldagi dublikat ID lar: {duplicates} "
            "(VLOOKUP qoidasiga ko'ra birinchi qator olindi)"
        )
    if unmatched:
        sample = ", ".join(str(x) for x in unmatched[:5])
        suffix = " ..." if len(unmatched) > 5 else ""
        print(
            f"{label} fayldan topilmagan ID lar: {len(unmatched)} "
            f"(namuna: {sample}{suffix})"
        )


def build_arg_parser() -> argparse.ArgumentParser:
    """Buyruqlar satri (CLI) argumentlarini tuzadi."""
    parser = argparse.ArgumentParser(
        description=(
            "Manba Excel faylidan kredit ID raqamlarini olib, dublikatlarsiz "
            "Markaziy bank SP hisobot shablonining D8 katagidan boshlab yozadi."
        )
    )
    parser.add_argument(
        "--source",
        type=Path,
        default=Path(SOURCE_FILE),
        help=f"Manba .xlsx fayl yo'li (standart: {SOURCE_FILE})",
    )
    parser.add_argument(
        "--di",
        type=Path,
        default=Path(DI_FILE),
        help=f"DI .xlsx fayl yo'li (standart: {DI_FILE})",
    )
    parser.add_argument(
        "--gp",
        type=Path,
        default=Path(GP_FILE),
        help=f"GP .xlsx fayl yo'li (standart: {GP_FILE})",
    )
    parser.add_argument(
        "--ukp",
        type=Path,
        default=None,
        help="UKP fayl yo'li (.xlsb/.xlsx/.xls). Berilmasa fayl tanlash oynasi ochiladi.",
    )
    parser.add_argument(
        "--template",
        type=Path,
        default=Path(SP_TEMPLATE_FILE),
        help=f"SP shablon .xlsx fayl yo'li (standart: {SP_TEMPLATE_FILE})",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=Path(OUTPUT_FILE) if OUTPUT_FILE else None,
        help="Natija .xlsx fayl yo'li (bo'sh bo'lsa: <shablon>_tayyor.xlsx)",
    )
    parser.add_argument(
        "--source-sheet",
        default=SOURCE_SHEET,
        help="Manba fayldagi varaq nomi (standart: faol varaq)",
    )
    parser.add_argument(
        "--di-sheet",
        default=DI_SHEET,
        help="DI fayldagi varaq nomi (standart: faol varaq)",
    )
    parser.add_argument(
        "--ukp-sheet",
        default=UKP_SHEET,
        help="UKP fayldagi varaq nomi (standart: birinchi varaq)",
    )
    parser.add_argument(
        "--gp-sheet",
        default=GP_SHEET,
        help="GP fayldagi varaq nomi (standart: faol varaq)",
    )
    parser.add_argument(
        "--sp-sheet",
        default=SP_SHEET,
        help="SP shablondagi varaq nomi (standart: faol varaq)",
    )
    return parser


def main() -> int:
    args = build_arg_parser().parse_args()
    try:
        # Eng avval UKP faylini tanlash oynasi ochiladi
        if args.ukp is not None:
            ukp_path = args.ukp
        else:
            initial_dir = args.source.parent if args.source.parent.exists() else Path.cwd()
            ukp_path = select_ukp_file(initial_dir=initial_dir)

        _validate_excel_path(ukp_path, "UKP fayl", allowed_suffixes=UKP_ALLOWED_SUFFIXES)
        _validate_xlsx_path(args.source, "Manba fayl")
        _validate_xlsx_path(args.di, "DI fayl")
        _validate_xlsx_path(args.gp, "GP fayl")
        _validate_xlsx_path(args.template, "SP shablon fayl")
        resolve_output_path(args.template, args.output)

        unique_ids, source_lookup, total_non_empty, duplicate_count = read_source_data(
            source_path=args.source,
            sheet_name=args.source_sheet,
            id_column=SOURCE_COLUMN,
            column_map=SOURCE_TO_SP_COLUMN_MAP,
            start_row=SOURCE_START_ROW,
        )

        needed_keys = set(source_lookup)

        di_lookup, duplicate_di_ids = read_di_lookup(
            di_path=args.di,
            sheet_name=args.di_sheet,
            id_column=DI_ID_COLUMN,
            column_map=DI_TO_SP_COLUMN_MAP,
            start_row=DI_START_ROW,
            needed_ids=needed_keys,
        )

        ukp_lookup, duplicate_ukp_ids = read_ukp_lookup(
            ukp_path=ukp_path,
            sheet_name=args.ukp_sheet,
            id_column=UKP_ID_COLUMN,
            column_map=UKP_TO_SP_COLUMN_MAP,
            start_row=UKP_START_ROW,
            needed_ids=needed_keys,
            date_sp_columns=UKP_DATE_COLUMNS,
        )

        gp_lookup, duplicate_gp_ids = read_gp_lookup(
            gp_path=args.gp,
            sheet_name=args.gp_sheet,
            id_column=GP_ID_COLUMN,
            sum_columns=GP_SUM_COLUMNS,
            target_sp_column=GP_SUM_SP_COLUMN,
            start_row=GP_START_ROW,
            needed_ids=needed_keys,
        )

        result = populate_sp_report(
            template_path=args.template,
            output_path=args.output,
            loan_ids=unique_ids,
            sheet_name=args.sp_sheet,
            target_column=TARGET_COLUMN,
            start_row=TARGET_START_ROW,
            di_lookup=di_lookup,
            di_column_map=DI_TO_SP_COLUMN_MAP,
            pinfl_sp_column=PINFL_SP_COLUMN,
            ukp_lookup=ukp_lookup,
            ukp_column_map=UKP_TO_SP_COLUMN_MAP,
            ukp_date_columns=UKP_DATE_COLUMNS,
            date_number_format=SP_DATE_FORMAT,
            source_lookup=source_lookup,
            source_column_map=SOURCE_TO_SP_COLUMN_MAP,
            t_formula_column=T_FORMULA_COLUMN,
            t_date_source_column=T_FORMULA_DATE_SOURCE_COLUMN,
            t_months_column=T_FORMULA_MONTHS_COLUMN,
            gp_lookup=gp_lookup,
            gp_sp_columns=(GP_SUM_SP_COLUMN,),
            x_column=X_DEFAULT_COLUMN,
            x_value=X_DEFAULT_VALUE,
        )
    except Exception as exc:
        print(f"Xatolik: {exc}", file=sys.stderr)
        return 1

    total_unique = len(unique_ids)
    if unique_ids:
        end_row = TARGET_START_ROW + total_unique - 1
        target_range = f"{TARGET_COLUMN.upper()}{TARGET_START_ROW}:{TARGET_COLUMN.upper()}{end_row}"
    else:
        target_range = "yozilmadi (ID topilmadi)"

    print("Tayyor! SP hisobot muvaffaqiyatli shakllantirildi.")
    print(f"Manba fayl: {args.source} ({SOURCE_COLUMN.upper()}{SOURCE_START_ROW} dan boshlab)")
    print(f"DI fayl: {args.di} ({DI_ID_COLUMN.upper()} ustuni bo'yicha bog'landi)")
    print(f"UKP fayl: {ukp_path} ({UKP_ID_COLUMN.upper()} ustuni bo'yicha bog'landi)")
    print(f"GP fayl: {args.gp} ({GP_ID_COLUMN.upper()} ustuni bo'yicha bog'landi)")
    print(f"O'qilgan ID lar (bo'sh bo'lmagan): {total_non_empty}")
    print(f"Olib tashlangan dublikatlar: {duplicate_count}")
    print(f"Yozilgan noyob ID lar: {total_unique} ({target_range})")
    _print_lookup_stats("DI", result.matched_count, total_unique, duplicate_di_ids, result.unmatched_ids)
    _print_lookup_stats("UKP", result.ukp_matched_count, total_unique, duplicate_ukp_ids, result.ukp_unmatched_ids)
    _print_lookup_stats("GP", result.gp_matched_count, total_unique, duplicate_gp_ids, result.gp_unmatched_ids)
    if result.truncated_pinfl_count > 0:
        print(
            f"Ogohlantirish: {result.truncated_pinfl_count} ta qatorda DI faylining "
            f"o'zida JSHSHIR matn ko'rinishida qisqartirilgan (masalan, 3,24118E+13). "
            "Oxirgi raqamlar DI faylida yo'qolgani uchun ularni tiklab bo'lmaydi."
        )
    print(
        f"To'ldirilgan ustunlar: {ROW_NUMBER_COLUMN.upper()} (tartib raqami), "
        f"{BANK_NAME_COLUMN.upper()} (bank nomi), "
        f"{MFO_COLUMN.upper()} (MFO {MFO_VALUE}), "
        f"{TARGET_COLUMN.upper()} (kredit ID), "
        f"E:M (DI fayldan, {PINFL_SP_COLUMN.upper()} - matn formatida JSHSHIR), "
        "N:S (UKP fayldan, R va S - sana), "
        "T (formula: S + W oy), "
        f"{GP_SUM_SP_COLUMN.upper()} (GP fayl {'+'.join(GP_SUM_COLUMNS)} yig'indisi), "
        "V (bo'sh), "
        f"{X_DEFAULT_COLUMN.upper()} ({X_DEFAULT_VALUE}), "
        "W, Y (manba fayl T va U ustunlaridan)"
    )
    print(f"Natija fayl: {result.output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
