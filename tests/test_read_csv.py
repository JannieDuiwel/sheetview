import pytest

from sheetview.readers import ReadError, read_csv


def test_reads_comma_delimited(make_file):
    path = make_file("data.csv", "Date,Item,Qty\n2026-01-04,Widget,12\n")
    sheets = read_csv(path)
    assert len(sheets) == 1
    assert sheets[0]["name"] == "data"
    assert sheets[0]["headers"] == ["Date", "Item", "Qty"]
    assert sheets[0]["rows"] == [["2026-01-04", "Widget", 12]]


def test_reads_semicolon_delimited(make_file):
    path = make_file("euro.csv", "Name;Amount\nAlice;10\nBob;20\n")
    sheets = read_csv(path)
    assert sheets[0]["headers"] == ["Name", "Amount"]
    assert sheets[0]["rows"] == [["Alice", 10], ["Bob", 20]]


def test_reads_tab_delimited(make_file):
    path = make_file("tabs.csv", "A\tB\n1\t2\n")
    assert read_csv(path)[0]["headers"] == ["A", "B"]


def test_strips_utf8_bom(make_file):
    path = make_file("bom.csv", "﻿Name,Age\nZoe,30\n")
    assert read_csv(path)[0]["headers"] == ["Name", "Age"]


def test_falls_back_to_cp1252(make_file):
    path = make_file("latin.csv", b"Name,City\nJos\xe9,M\xe1laga\n")
    assert read_csv(path)[0]["rows"] == [["José", "Málaga"]]


def test_numbers_are_typed(make_file):
    path = make_file("nums.csv", "a,b,c\n1,2.5,x\n")
    assert read_csv(path)[0]["rows"] == [[1, 2.5, "x"]]


def test_blank_cells_become_none(make_file):
    path = make_file("blank.csv", "a,b\n1,\n")
    assert read_csv(path)[0]["rows"] == [[1, None]]


def test_short_rows_are_padded(make_file):
    path = make_file("short.csv", "a,b,c\n1\n")
    assert read_csv(path)[0]["rows"] == [[1, None, None]]


def test_long_rows_extend_headers(make_file):
    path = make_file("long.csv", "a,b\n1,2,3\n")
    sheets = read_csv(path)
    assert sheets[0]["headers"] == ["a", "b", "Column 3"]
    assert sheets[0]["rows"] == [[1, 2, 3]]


def test_duplicate_and_blank_headers(make_file):
    path = make_file("dupes.csv", "a,,a\n1,2,3\n")
    assert read_csv(path)[0]["headers"] == ["a", "Column 2", "a (2)"]


def test_quoted_newline_stays_in_one_cell(make_file):
    """A newline inside quotes is data, not a row break."""
    path = make_file("multiline.csv", 'a,b\n1,"line one\nline two"\n')
    assert read_csv(path)[0]["rows"] == [[1, "line one\nline two"]]


def test_quoted_delimiter_stays_in_one_cell(make_file):
    path = make_file("quoted.csv", 'a,b\n1,"x,y"\n')
    assert read_csv(path)[0]["rows"] == [[1, "x,y"]]


def test_empty_file_yields_empty_sheet(make_file):
    path = make_file("empty.csv", "")
    sheets = read_csv(path)
    assert sheets[0]["headers"] == []
    assert sheets[0]["rows"] == []


def test_missing_file_raises_not_found():
    with pytest.raises(ReadError) as excinfo:
        read_csv("no/such/file.csv")
    assert excinfo.value.code == "not_found"
