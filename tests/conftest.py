import pytest


@pytest.fixture
def make_file(tmp_path):
    """Write bytes or text to a temp file and return its path as a string."""

    def _make(name, content, encoding=None):
        path = tmp_path / name
        if isinstance(content, bytes):
            path.write_bytes(content)
        else:
            path.write_text(content, encoding=encoding or "utf-8", newline="")
        return str(path)

    return _make


@pytest.fixture
def make_xlsx(tmp_path):
    """Build a multi-sheet .xlsx from {sheet_name: [[cell, ...], ...]}."""
    from openpyxl import Workbook

    def _make(name, sheets, merges=None):
        book = Workbook()
        book.remove(book.active)
        for sheet_name, rows in sheets.items():
            sheet = book.create_sheet(title=sheet_name)
            for row in rows:
                sheet.append(row)
            for merge in (merges or {}).get(sheet_name, []):
                sheet.merge_cells(merge)
        path = tmp_path / name
        book.save(path)
        return str(path)

    return _make


@pytest.fixture
def make_xls(tmp_path):
    """Build a legacy .xls from {sheet_name: [[cell, ...], ...]}.

    xlrd reads .xls but cannot write one, so fixtures come from xlwt.
    datetime values are written with a date format so they carry the DATE
    cell type rather than a bare serial number.
    """
    import datetime

    import xlwt

    date_style = xlwt.easyxf(num_format_str="YYYY-MM-DD HH:MM:SS")

    def _make(name, sheets):
        book = xlwt.Workbook()
        for sheet_name, rows in sheets.items():
            sheet = book.add_sheet(sheet_name)
            for r, row in enumerate(rows):
                for c, value in enumerate(row):
                    if value is None:
                        continue
                    if isinstance(value, (datetime.datetime, datetime.date)):
                        sheet.write(r, c, value, date_style)
                    else:
                        sheet.write(r, c, value)
        path = tmp_path / name
        book.save(str(path))
        return str(path)

    return _make
