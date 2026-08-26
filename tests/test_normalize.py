import datetime

from sheetview.readers import ReadError, dedupe_headers, normalize_value


def test_normalize_passes_through_primitives():
    assert normalize_value("hello") == "hello"
    assert normalize_value(42) == 42
    assert normalize_value(3.5) == 3.5
    assert normalize_value(True) is True


def test_normalize_blank_becomes_none():
    assert normalize_value(None) is None
    assert normalize_value("") is None
    assert normalize_value("   ") is None


def test_normalize_strips_embedded_byte_order_mark():
    """Files converted from CSV can carry a BOM inside the cell text."""
    assert normalize_value("﻿Designator") == "Designator"
    assert normalize_value("﻿  Value  ") == "Value"
    assert normalize_value("﻿") is None


def test_normalize_datetime_becomes_iso_string():
    assert normalize_value(datetime.date(2026, 1, 4)) == "2026-01-04"
    assert normalize_value(datetime.datetime(2026, 1, 4, 9, 30)) == "2026-01-04T09:30:00"
    # A midnight datetime is Excel's way of storing a plain date.
    assert normalize_value(datetime.datetime(2026, 1, 4, 0, 0)) == "2026-01-04"
    assert normalize_value(datetime.time(9, 30)) == "09:30:00"


def test_normalize_demotes_whole_number_floats():
    """Spreadsheets store whole numbers as doubles; 1.0 should show as 1."""
    assert normalize_value(1.0) == 1
    assert isinstance(normalize_value(1.0), int)
    assert normalize_value(1440.5) == 1440.5


def test_normalize_non_finite_float():
    assert normalize_value(float("nan")) is None
    assert normalize_value(float("inf")) == "inf"


def test_normalize_unknown_type_becomes_string():
    class Weird:
        def __str__(self):
            return "weird"

    assert normalize_value(Weird()) == "weird"


def test_dedupe_headers_fills_blanks_by_position():
    assert dedupe_headers(["a", None, "c", ""]) == ["a", "Column 2", "c", "Column 4"]


def test_dedupe_headers_suffixes_duplicates():
    assert dedupe_headers(["a", "a", "a"]) == ["a", "a (2)", "a (3)"]


def test_dedupe_headers_stringifies():
    assert dedupe_headers([1, 2.5]) == ["1", "2.5"]


def test_read_error_carries_code_and_message():
    err = ReadError("not_found", "no such file")
    assert err.code == "not_found"
    assert err.message == "no such file"
    assert "no such file" in str(err)
