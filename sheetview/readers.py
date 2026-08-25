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
