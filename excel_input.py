"""Stream bibliographic rows from the selected Excel worksheets."""
from contextlib import contextmanager
from datetime import date, datetime, time
from functools import partial
from itertools import chain, islice
from pathlib import Path
from struct import error as StructError
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile

import xlrd
from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException

from store import has_required_headers, match_headers


EXCEL_EXTENSIONS = (".xlsx", ".xlsm", ".xls")


def cell_text(value):
    if value is None:
        return ""
    if isinstance(value, (date, datetime, time)):
        return value.isoformat()
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def modern_rows(sheet):
    # Some export programs write incorrect used-range metadata.
    sheet.reset_dimensions()
    for row in sheet.iter_rows():
        yield [cell_text(cell.value) if cell.data_type != "e" else "" for cell in row]


def legacy_rows(sheet, datemode):
    for row in sheet.get_rows():
        values = []
        for cell in row:
            value = cell.value
            if cell.ctype == xlrd.XL_CELL_DATE:
                value = xlrd.xldate_as_datetime(value, datemode)
            elif cell.ctype in (xlrd.XL_CELL_ERROR, xlrd.XL_CELL_BLANK, xlrd.XL_CELL_EMPTY):
                value = None
            values.append(cell_text(value))
        yield values


@contextmanager
def open_excel(path):
    try:
        if Path(path).suffix.lower() == ".xls":
            with xlrd.open_workbook(path) as book:
                yield {s.name: partial(legacy_rows, s, book.datemode) for s in book.sheets() if not s.visibility}
        else:
            book = load_workbook(path, read_only=True, data_only=True)
            try:
                yield {s.title: partial(modern_rows, s) for s in book.worksheets if s.sheet_state == "visible"}
            finally:
                book.close()
    except (BadZipFile, InvalidFileException, xlrd.XLRDError, ParseError, StructError, EOFError, KeyError) as exc:
        raise ValueError("无法读取 Excel 文件。请用 Excel 打开并另存为未加密的 .xlsx 后重试。") from exc


def sheet_table(rows):
    """Return headings and (physical Excel row number, values) pairs."""
    numbered = ((i, row) for i, row in enumerate(rows, 1) if any(row))
    preview = list(islice(numbered, 30))
    if not preview:
        raise ValueError("工作表为空。")
    header_index = next((i for i, (_, row) in enumerate(preview)
                         if has_required_headers(match_headers(row))), None)
    if header_index is None:
        header_index = next((i for i, (_, row) in enumerate(preview) if sum(bool(v) for v in row) >= 2), 0)
    _, headers = preview[header_index]
    while headers and not headers[-1]:
        headers.pop()
    return headers, chain(preview[header_index + 1:], numbered)
