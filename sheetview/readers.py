"""Read CSV, XLSX and legacy XLS files into a single normalized shape."""

import csv
import datetime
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
        return value
    if isinstance(value, datetime.datetime):
        return value.isoformat()
    if isinstance(value, (datetime.date, datetime.time)):
        return value.isoformat()
    if isinstance(value, str):
        stripped = value.strip()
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
    for row in csv.reader(text.splitlines(), delimiter=delimiter):
        raw_rows.append([_coerce_scalar(cell) for cell in row])
    name = os.path.splitext(os.path.basename(path))[0]
    return [_tabulate(raw_rows, name)]
