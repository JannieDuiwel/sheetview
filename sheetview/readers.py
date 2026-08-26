"""Read CSV, XLSX and legacy XLS files into a single normalized shape."""

import csv
import datetime
import io
import math
import os


class ReadError(Exception):
    """A file could not be read, with a machine-readable reason code."""

    def __init__(self, code, message):
        super().__init__(message)
        self.code = code
        self.message = message


def normalize_value(value):
    """Convert one raw cell value into something json.dumps can handle."""
    if value is None:
        return None
    if isinstance(value, bool):
        return value
    if isinstance(value, int):
        return value
    if isinstance(value, float):
        if math.isnan(value):
            return None
        if math.isinf(value):
            return "inf" if value > 0 else "-inf"
        # Spreadsheets store whole numbers as doubles, so a quantity of 1 shows
        # up as 1.0. Excel displays it as 1 and so should we.
        if value.is_integer():
            return int(value)
        return value
    if isinstance(value, datetime.datetime):
        # Excel stores a plain date as midnight. Showing "T00:00:00" on every
        # date column is noise, so drop the time when there is none.
        if (value.hour, value.minute, value.second, value.microsecond) == (0, 0, 0, 0):
            return value.date().isoformat()
        return value.isoformat()
    if isinstance(value, (datetime.date, datetime.time)):
        return value.isoformat()
    if isinstance(value, str):
        # Files converted from CSV can carry a byte-order mark inside the cell
        # text itself, where decoding cannot reach it. It renders as invisible
        # junk in a header, so strip it along with the whitespace.
        stripped = value.strip().lstrip("﻿￾").strip()
        return stripped or None
    return str(value)


def dedupe_headers(raw):
    """Give every column a unique, non-empty name."""
    headers = []
    seen = {}
    for index, name in enumerate(raw, start=1):
        text = "" if name is None else str(name).strip()
        if not text:
            text = "Column {}".format(index)
        count = seen.get(text, 0) + 1
        seen[text] = count
        headers.append(text if count == 1 else "{} ({})".format(text, count))
    return headers


_ENCODINGS = ("utf-8-sig", "utf-8", "cp1252", "latin-1")
_DELIMITERS = ",;\t|"


def _decode(path):
    """Read a text file, trying encodings until one decodes cleanly."""
    try:
        with open(path, "rb") as handle:
            raw = handle.read()
    except FileNotFoundError:
        raise ReadError("not_found", "File not found: {}".format(path))
    except PermissionError:
        raise ReadError("locked", "File is locked by another program: {}".format(path))
    for encoding in _ENCODINGS:
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            continue
    raise ReadError("decode_failed", "Could not decode {} as text".format(path))


def _sniff_delimiter(text):
    """Guess the delimiter, falling back to comma."""
    sample = "\n".join(text.splitlines()[:5])
    if not sample:
        return ","
    try:
        return csv.Sniffer().sniff(sample, delimiters=_DELIMITERS).delimiter
    except csv.Error:
        return ","


def _coerce_scalar(text):
    """Turn a CSV string into a number when it plainly is one."""
    stripped = text.strip()
    if not stripped:
        return None
    try:
        return int(stripped)
    except ValueError:
        pass
    try:
        return float(stripped)
    except ValueError:
        return stripped


def _tabulate(raw_rows, name):
    """Build a sheet dict from a list of raw row lists, padding to a rectangle."""
    if not raw_rows:
        return {"name": name, "headers": [], "rows": []}
    width = max(len(row) for row in raw_rows)
    header_row = list(raw_rows[0]) + [None] * (width - len(raw_rows[0]))
    headers = dedupe_headers(header_row)
    rows = []
    for raw in raw_rows[1:]:
        rows.append((list(raw) + [None] * (width - len(raw)))[:width])
    return {"name": name, "headers": headers, "rows": rows}


def read_csv(path):
    """Read a delimited text file into a single-sheet workbook body."""
    text = _decode(path)
    delimiter = _sniff_delimiter(text)
    raw_rows = []
    # Feed the parser a stream, not pre-split lines: splitlines() would break
    # apart a quoted field that legitimately contains a newline.
    stream = io.StringIO(text, newline="")
    for row in csv.reader(stream, delimiter=delimiter):
        raw_rows.append([_coerce_scalar(cell) for cell in row])
    name = os.path.splitext(os.path.basename(path))[0]
    return [_tabulate(raw_rows, name)]


def read_xlsx(path):
    """Read a modern Excel workbook into one sheet dict per worksheet."""
    import openpyxl

    if not os.path.exists(path):
        raise ReadError("not_found", "File not found: {}".format(path))
    try:
        book = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except PermissionError:
        raise ReadError("locked", "File is locked by another program: {}".format(path))
    except Exception as exc:
        raise ReadError("parse_failed", "Could not read workbook: {}".format(exc))

    sheets = []
    try:
        for worksheet in book.worksheets:
            raw_rows = []
            for row in worksheet.iter_rows(values_only=True):
                raw_rows.append([normalize_value(cell) for cell in row])
            while raw_rows and all(cell is None for cell in raw_rows[-1]):
                raw_rows.pop()
            sheets.append(_tabulate(raw_rows, worksheet.title))
    finally:
        book.close()
    return sheets


def read_xls(path):
    """Read a legacy BIFF Excel workbook into one sheet dict per worksheet."""
    import xlrd

    if not os.path.exists(path):
        raise ReadError("not_found", "File not found: {}".format(path))
    try:
        book = xlrd.open_workbook(path)
    except PermissionError:
        raise ReadError("locked", "File is locked by another program: {}".format(path))
    except Exception as exc:
        raise ReadError("parse_failed", "Could not read workbook: {}".format(exc))

    sheets = []
    for worksheet in book.sheets():
        raw_rows = []
        for index in range(worksheet.nrows):
            raw_rows.append(
                [_xls_cell(cell, book.datemode) for cell in worksheet.row(index)]
            )
        sheets.append(_tabulate(raw_rows, worksheet.name))
    return sheets


def _xls_cell(cell, datemode):
    """Convert one legacy cell, using its type tag.

    BIFF marks dates only through the cell's type, so reading raw values
    turns them into serial numbers like 46026.0.
    """
    import xlrd

    if cell.ctype == xlrd.XL_CELL_DATE:
        return normalize_value(xlrd.xldate_as_datetime(cell.value, datemode))
    if cell.ctype == xlrd.XL_CELL_BOOLEAN:
        return bool(cell.value)
    if cell.ctype == xlrd.XL_CELL_ERROR:
        return None
    return normalize_value(cell.value)


_READERS = {
    ".csv": ("csv", True, read_csv),
    ".tsv": ("csv", True, read_csv),
    ".txt": ("csv", True, read_csv),
    ".xlsx": ("xlsx", True, read_xlsx),
    ".xlsm": ("xlsx", True, read_xlsx),
    ".xls": ("xls", False, read_xls),
}


def read_workbook(path):
    """Read any supported spreadsheet into the common workbook shape."""
    extension = os.path.splitext(path)[1].lower()
    entry = _READERS.get(extension)
    if entry is None:
        raise ReadError(
            "unsupported_format",
            "SheetView cannot open {} files".format(extension or "extensionless"),
        )
    fmt, writable, reader = entry
    return {
        "path": path,
        "format": fmt,
        "writable": writable,
        "sheets": reader(path),
    }
