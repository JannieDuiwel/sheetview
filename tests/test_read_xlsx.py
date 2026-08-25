import datetime

import pytest

from sheetview.readers import ReadError, read_xlsx


def test_reads_single_sheet(make_xlsx):
    path = make_xlsx("one.xlsx", {"Data": [["Name", "Qty"], ["Widget", 12]]})
    sheets = read_xlsx(path)
    assert len(sheets) == 1
    assert sheets[0]["name"] == "Data"
    assert sheets[0]["headers"] == ["Name", "Qty"]
    assert sheets[0]["rows"] == [["Widget", 12]]


def test_reads_multiple_sheets_in_order(make_xlsx):
    path = make_xlsx("two.xlsx", {"First": [["a"], [1]], "Second": [["b"], [2]]})
    assert [s["name"] for s in read_xlsx(path)] == ["First", "Second"]


def test_dates_become_iso_strings(make_xlsx):
    path = make_xlsx("dates.xlsx", {"S": [["When"], [datetime.datetime(2026, 1, 4)]]})
    assert read_xlsx(path)[0]["rows"] == [["2026-01-04"]]


def test_merged_cells_keep_value_in_first_cell(make_xlsx):
    path = make_xlsx(
        "merged.xlsx",
        {"S": [["Title", None], ["a", "b"]]},
        merges={"S": ["A1:B1"]},
    )
    assert read_xlsx(path)[0]["headers"] == ["Title", "Column 2"]


def test_datetimes_with_a_time_keep_it(make_xlsx):
    path = make_xlsx("dt.xlsx", {"S": [["When"], [datetime.datetime(2026, 1, 4, 9, 30)]]})
    assert read_xlsx(path)[0]["rows"] == [["2026-01-04T09:30:00"]]


def test_blank_cells_become_none(make_xlsx):
    path = make_xlsx("blank.xlsx", {"S": [["a", "b"], [1, None]]})
    assert read_xlsx(path)[0]["rows"] == [[1, None]]


def test_duplicate_headers_are_deduped(make_xlsx):
    path = make_xlsx("dupes.xlsx", {"S": [["a", "a"], [1, 2]]})
    assert read_xlsx(path)[0]["headers"] == ["a", "a (2)"]


def test_trailing_blank_rows_are_trimmed(make_xlsx):
    path = make_xlsx("trailing.xlsx", {"S": [["a"], [1], [None], [None]]})
    assert read_xlsx(path)[0]["rows"] == [[1]]


def test_empty_sheet_yields_empty_lists(make_xlsx):
    path = make_xlsx("empty.xlsx", {"S": []})
    sheets = read_xlsx(path)
    assert sheets[0]["headers"] == []
    assert sheets[0]["rows"] == []


def test_missing_file_raises_not_found():
    with pytest.raises(ReadError) as excinfo:
        read_xlsx("no/such/file.xlsx")
    assert excinfo.value.code == "not_found"


def test_corrupt_file_raises_parse_failed(make_file):
    path = make_file("bad.xlsx", b"this is not a zip archive")
    with pytest.raises(ReadError) as excinfo:
        read_xlsx(path)
    assert excinfo.value.code == "parse_failed"
