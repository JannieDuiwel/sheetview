import pytest

from sheetview.readers import read_workbook
from sheetview.writers import WriteError, write_workbook


def test_csv_round_trips(make_file):
    path = make_file("a.csv", "Name,Qty\nWidget,12\n")
    write_workbook(read_workbook(path))
    reloaded = read_workbook(path)
    assert reloaded["sheets"][0]["headers"] == ["Name", "Qty"]
    assert reloaded["sheets"][0]["rows"] == [["Widget", 12]]


def test_csv_writes_edited_value(make_file):
    path = make_file("a.csv", "Name,Qty\nWidget,12\n")
    book = read_workbook(path)
    book["sheets"][0]["rows"][0][1] = 99
    write_workbook(book)
    assert read_workbook(path)["sheets"][0]["rows"] == [["Widget", 99]]


def test_csv_writes_none_as_empty(make_file):
    path = make_file("a.csv", "a,b\n1,2\n")
    book = read_workbook(path)
    book["sheets"][0]["rows"][0][1] = None
    write_workbook(book)
    assert read_workbook(path)["sheets"][0]["rows"] == [[1, None]]


def test_csv_quotes_values_containing_the_delimiter(make_file):
    path = make_file("a.csv", "a,b\n1,2\n")
    book = read_workbook(path)
    book["sheets"][0]["rows"][0][1] = "x,y"
    write_workbook(book)
    assert read_workbook(path)["sheets"][0]["rows"] == [[1, "x,y"]]


def test_csv_survives_a_newline_inside_a_cell(make_file):
    path = make_file("a.csv", "a,b\n1,2\n")
    book = read_workbook(path)
    book["sheets"][0]["rows"][0][1] = "line one\nline two"
    write_workbook(book)
    assert read_workbook(path)["sheets"][0]["rows"][0][1] == "line one\nline two"


def test_xlsx_round_trips_all_sheets(make_xlsx):
    path = make_xlsx("a.xlsx", {"One": [["a"], [1]], "Two": [["b"], [2]]})
    write_workbook(read_workbook(path))
    reloaded = read_workbook(path)
    assert [s["name"] for s in reloaded["sheets"]] == ["One", "Two"]
    assert reloaded["sheets"][1]["rows"] == [[2]]


def test_xlsx_writes_edited_value(make_xlsx):
    path = make_xlsx("a.xlsx", {"S": [["Name", "Qty"], ["Widget", 12]]})
    book = read_workbook(path)
    book["sheets"][0]["rows"][0][1] = 99
    write_workbook(book)
    assert read_workbook(path)["sheets"][0]["rows"] == [["Widget", 99]]


def test_multi_sheet_csv_is_rejected(make_file):
    path = make_file("a.csv", "a\n1\n")
    book = read_workbook(path)
    book["sheets"].append({"name": "extra", "headers": ["b"], "rows": [[2]]})
    with pytest.raises(WriteError) as excinfo:
        write_workbook(book)
    assert excinfo.value.code == "multi_sheet_csv"


def test_xls_is_read_only(make_xls):
    book = read_workbook(make_xls("a.xls", {"S": [["a"], [1]]}))
    with pytest.raises(WriteError) as excinfo:
        write_workbook(book)
    assert excinfo.value.code == "read_only"


def test_xls_can_be_saved_as_xlsx(make_xls, tmp_path):
    book = read_workbook(make_xls("a.xls", {"S": [["a"], [1]]}))
    target = str(tmp_path / "converted.xlsx")
    assert write_workbook(book, target) == target
    assert read_workbook(target)["sheets"][0]["rows"] == [[1]]


def test_saving_as_xlsx_leaves_the_original_xls_alone(make_xls, tmp_path):
    source = make_xls("a.xls", {"S": [["a"], [1]]})
    book = read_workbook(source)
    book["sheets"][0]["rows"][0][0] = 42
    write_workbook(book, str(tmp_path / "converted.xlsx"))
    assert read_workbook(source)["sheets"][0]["rows"] == [[1]]


def test_unsupported_target_extension_is_rejected(make_file, tmp_path):
    book = read_workbook(make_file("a.csv", "a\n1\n"))
    with pytest.raises(WriteError) as excinfo:
        write_workbook(book, str(tmp_path / "out.docx"))
    assert excinfo.value.code == "unsupported_format"


def test_original_survives_a_failed_write(make_file, monkeypatch):
    path = make_file("a.csv", "a\n1\n")
    book = read_workbook(path)

    def boom(*args, **kwargs):
        raise OSError("disk full")

    monkeypatch.setattr("os.replace", boom)
    with pytest.raises(WriteError):
        write_workbook(book)
    assert read_workbook(path)["sheets"][0]["rows"] == [[1]]


def test_failed_write_leaves_no_temp_files(make_file, monkeypatch, tmp_path):
    path = make_file("a.csv", "a\n1\n")
    book = read_workbook(path)

    def boom(*args, **kwargs):
        raise OSError("disk full")

    monkeypatch.setattr("os.replace", boom)
    with pytest.raises(WriteError):
        write_workbook(book)
    assert list(tmp_path.glob("*.tmp")) == []
