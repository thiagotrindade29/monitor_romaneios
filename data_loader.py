"""XLSX input loading and validation for the romaneio workflow."""

from io import BytesIO
import math
import re

from openpyxl import load_workbook
import pandas as pd


REQUIRED = ["Romaneio", "Cliente", "Transportadora", "Faturamento", "Expedido"]

_XLSX_MAGIC = b"PK\x03\x04"
_XLS_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"


def ensure_xlsx_bytes(file_bytes: bytes) -> bytes:
    """Return XLSX bytes, converting a legacy Excel 97-2003 (.xls) workbook.

    The conversion copies values and number formats cell by cell, so the XLSX
    readers keep their behavior (dates stay dates, zero-mask identifiers keep
    their leading zeroes). Other formats are rejected with a clear message.
    """
    if file_bytes.startswith(_XLSX_MAGIC):
        return file_bytes
    if file_bytes.startswith(_XLS_MAGIC):
        return _convert_xls_to_xlsx(file_bytes)
    head = file_bytes[:2048].lstrip(b"\xef\xbb\xbf \t\r\n").lower()
    if head.startswith((b"<", b"<!doctype")) or b"<table" in head or b"<html" in head:
        raise ValueError(
            "O arquivo tem extensão de Excel, mas é uma página HTML exportada pelo "
            "sistema. Abra-o no Excel e salve como .xlsx, ou envie um exemplo para "
            "que esse formato seja suportado."
        )
    raise ValueError("Formato de arquivo não reconhecido. Envie um arquivo .xls ou .xlsx.")


def _convert_xls_to_xlsx(file_bytes: bytes) -> bytes:
    import xlrd
    from openpyxl import Workbook

    try:
        book = xlrd.open_workbook(file_contents=file_bytes, formatting_info=True)
    except xlrd.XLRDError as error:
        raise ValueError(f"Não foi possível ler o arquivo .xls: {error}") from error

    target = Workbook()
    target.remove(target.active)
    for sheet in book.sheets():
        out = target.create_sheet(title=sheet.name[:31] or "Planilha")
        for row_index in range(sheet.nrows):
            for col_index in range(sheet.ncols):
                cell = sheet.cell(row_index, col_index)
                if cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK, xlrd.XL_CELL_ERROR):
                    continue
                value = cell.value
                number_format = None
                if cell.ctype == xlrd.XL_CELL_DATE:
                    value = xlrd.xldate.xldate_as_datetime(value, book.datemode)
                elif cell.ctype == xlrd.XL_CELL_BOOLEAN:
                    value = bool(value)
                elif cell.ctype == xlrd.XL_CELL_NUMBER:
                    if float(value).is_integer():
                        value = int(value)
                    xf = book.xf_list[cell.xf_index]
                    fmt = book.format_map.get(xf.format_key)
                    if fmt is not None and fmt.format_str not in ("", "General"):
                        number_format = fmt.format_str
                target_cell = out.cell(row=row_index + 1, column=col_index + 1, value=value)
                if number_format:
                    target_cell.number_format = number_format
    if not target.worksheets:
        target.create_sheet()
    output = BytesIO()
    target.save(output)
    return output.getvalue()


def read_xlsx_unvalidated(file_bytes: bytes) -> pd.DataFrame:
    """Read XLSX bytes without imposing the canonical profile's column contract.

    This is intended for explicit adapters (such as the ERP profile), which
    validate their own source schema before the operational core is called.
    """
    return pd.read_excel(BytesIO(file_bytes))


def read_xlsx_preserving_headers(file_bytes: bytes) -> pd.DataFrame:
    """Read ERP XLSX headers/cells without Pandas mangling duplicate headings.

    Plain zero-mask formats on numeric cells are retained as text (for example,
    a numeric identifier displayed with leading zeroes).
    """
    raw, _ = read_xlsx_preserving_headers_with_row_numbers(file_bytes)
    return raw


def read_xlsx_preserving_headers_with_row_numbers(
    file_bytes: bytes,
) -> tuple[pd.DataFrame, list[int]]:
    """Read ERP rows and retain their physical worksheet row numbers.

    The existing reader remains a DataFrame-only facade for compatibility.
    Row numbers are captured before blank rows are skipped.
    """
    workbook = load_workbook(BytesIO(file_bytes), read_only=True, data_only=True)
    try:
        # Match pd.read_excel's sheet_name=0 behavior used by the canonical path.
        worksheet = workbook.worksheets[0]
        rows = worksheet.iter_rows()
        header_cells = next(rows, None)
        if header_cells is None:
            return pd.DataFrame(), []

        last_header = len(header_cells)
        while last_header and header_cells[last_header - 1].value is None:
            last_header -= 1
        headers = [cell.value for cell in header_cells[:last_header]]

        values = []
        source_row_numbers = []
        for source_row_number, row in enumerate(rows, start=2):
            if any(cell.value is not None for cell in row[last_header:]):
                raise ValueError(
                    "A primeira planilha contém dados sem cabeçalho correspondente."
                )
            record = []
            for cell in row[:last_header]:
                value = cell.value
                is_integer = isinstance(value, int) and not isinstance(value, bool)
                is_integer_float = (
                    isinstance(value, float)
                    and math.isfinite(value)
                    and value.is_integer()
                )
                if (
                    (is_integer or is_integer_float)
                    and value >= 0
                    and re.fullmatch(r"0+", cell.number_format or "")
                ):
                    value = f"{int(value):0{len(cell.number_format)}d}"
                record.append(value)
            if all(value is None for value in record):
                continue
            record.extend([None] * (last_header - len(record)))
            values.append(record)
            source_row_numbers.append(source_row_number)
        return pd.DataFrame(values, columns=headers), source_row_numbers
    finally:
        workbook.close()


def load_xlsx(file_bytes: bytes) -> pd.DataFrame:
    """Read XLSX bytes, trim header whitespace, and validate current required columns."""
    raw = read_xlsx_unvalidated(file_bytes)
    raw.columns = [str(column).strip() for column in raw.columns]
    missing = [column for column in REQUIRED if column not in raw.columns]
    if missing:
        raise ValueError("Colunas obrigatórias ausentes: " + ", ".join(missing))
    return raw
