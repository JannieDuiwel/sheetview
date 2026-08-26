import datetime

import pytest

from sheetview.readers import ReadError, read_workbook, read_xls


def test_reads_headers_and_rows(make_xls):
    path = make_xls("legacy.xls", {"Legacy": [["Item", "Qty"], ["Widget", 7]]})
    sheets = read_xls(path)
    assert sheets[0]["name"] == "Legacy"
    assert sheets[0]["headers"] == ["Item", "Qty"]
    assert sheets[0]["rows"] == [["Widget", 7]]


def test_reads_multiple_sheets_in_order(make_xls):
    path = make_xls("two.xls", {"First": [["a"], [1]], "Second": [["b"], [2]]})
    assert [s["name"] for s in read_xls(path)] == ["First", "Second"]


def test_dates_are_not_serial_numbers(make_xls):
    """BIFF marks dates only by cell type; raw values would be floats."""
    path = make_xls("dates.xls", {"S": [["When"], [datetime.datetime(2026, 1, 4)]]})
    assert read_xls(path)[0]["rows"] == [["2026-01-04"]]


def test_datetimes_with_a_time_keep_it(make_xls):
    path = make_xls("dt.xls", {"S": [["When"], [datetime.datetime(2026, 1, 4, 9, 30)]]})
    assert read_xls(path)[0]["rows"] == [["2026-01-04T09:30:00"]]


def test_whole_numbers_are_not_floats(make_xls):
    """Every BIFF number is a double, so 7 would otherwise read as 7.0."""
    path = make_xls("nums.xls", {"S": [["a", "b"], [7, 1440.5]]})
    assert read_xls(path)[0]["rows"] == [[7, 1440.5]]


def test_booleans_survive(make_xls):
    path = make_xls("bool.xls", {"S": [["flag"], [True]]})
    assert read_xls(path)[0]["rows"] == [[True]]


def test_blank_cells_become_none(make_xls):
    path = make_xls("blank.xls", {"S": [["a", "b"], [1, None]]})
    assert read_xls(path)[0]["rows"] == [[1, None]]


def test_workbook_reports_xls_as_read_only(make_xls):
    path = make_xls("ro.xls", {"S": [["a"], [1]]})
    book = read_workbook(path)
    assert book["format"] == "xls"
    assert book["writable"] is False


def test_missing_file_raises_not_found():
    with pytest.raises(ReadError) as excinfo:
        read_xls("no/such/file.xls")
    assert excinfo.value.code == "not_found"
