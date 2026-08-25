import shutil

import pytest

from sheetview.readers import ReadError, read_workbook


def test_dispatches_csv(make_file):
    path = make_file("a.csv", "x,y\n1,2\n")
    book = read_workbook(path)
    assert book["format"] == "csv"
    assert book["writable"] is True
    assert book["path"] == path
    assert book["sheets"][0]["headers"] == ["x", "y"]


def test_dispatches_xlsx(make_xlsx):
    book = read_workbook(make_xlsx("a.xlsx", {"S": [["x"], [1]]}))
    assert book["format"] == "xlsx"
    assert book["writable"] is True


def test_extension_match_is_case_insensitive(make_xlsx, tmp_path):
    src = make_xlsx("a.xlsx", {"S": [["x"], [1]]})
    dst = str(tmp_path / "b.XLSX")
    shutil.copy(src, dst)
    assert read_workbook(dst)["format"] == "xlsx"


def test_tsv_is_read_as_csv(make_file):
    path = make_file("a.tsv", "x\ty\n1\t2\n")
    assert read_workbook(path)["format"] == "csv"


def test_corrupt_xls_raises_parse_failed(make_file):
    path = make_file("a.xls", b"not a real xls")
    with pytest.raises(ReadError) as excinfo:
        read_workbook(path)
    assert excinfo.value.code == "parse_failed"


def test_unsupported_extension_raises(make_file):
    path = make_file("a.docx", b"nope")
    with pytest.raises(ReadError) as excinfo:
        read_workbook(path)
    assert excinfo.value.code == "unsupported_format"
    assert ".docx" in excinfo.value.message


def test_missing_file_raises_not_found():
    with pytest.raises(ReadError) as excinfo:
        read_workbook("no/such/file.csv")
    assert excinfo.value.code == "not_found"
