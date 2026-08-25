# SheetView Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** A local web app that opens CSV/XLSX/XLS files when you double-click them in Windows Explorer, lets you browse, sort, filter and hide columns, and exports the visible grid to PDF.

**Architecture:** A Python stdlib HTTP server bound to `127.0.0.1:8731` serves a static single-page frontend and a small JSON API. Format-specific readers normalize every file into one workbook dict. The frontend is vanilla ES modules with no build step; PDF export is the browser's own print pipeline driven by a print stylesheet.

**Tech Stack:** Python 3.13 (`http.server` and `csv` from the stdlib), `openpyxl` for `.xlsx`, `xlrd` for legacy `.xls`, `pytest` for tests. Frontend: plain HTML/CSS/ES modules, zero dependencies.

**Spec:** `docs/superpowers/specs/2026-08-25-sheetview-design.md`

## Global Constraints

- Python 3.13.7 is the target interpreter. `openpyxl` 3.1.5 and `pytest` 9.0.2 are already installed; `xlrd` is **not** and must be added (`xlrd>=2.0.1`, which supports `.xls` only).
- No web framework. The server uses `http.server.ThreadingHTTPServer` — Flask and FastAPI are deliberately not dependencies.
- The frontend has **no build step**: browsers load `static/*.js` as ES modules directly. No npm, no bundler, no framework.
- Server binds to `127.0.0.1` only. Never `0.0.0.0`.
- Fixed port `8731`.
- Phase 1 is **read-only**. No code in Phase 1 writes to a user's spreadsheet. `writers.py` and `/api/save` are Phase 2 (Tasks 13-15) and are not started until Phase 1 is verified working.
- Legacy `.xls` is permanently read-only: `workbook["writable"]` is `False` for it.
- Every reader returns the workbook dict shape defined in Task 2. Every value in `rows` must be JSON-serializable by `json.dumps` with no custom encoder.
- Commit after every task.
- **One deliberate divergence from the spec:** the spec sketches a `tests/fixtures/` directory. This plan generates every fixture at test time into `tmp_path` instead, so no binary `.xlsx` blobs live in the repo. The one exception the spec's corpus asks for and this cannot cover is a genuine legacy `.xls` — `xlrd` reads but cannot write them — so that case is a manual check in Task 12 rather than an automated test.

---

### Task 1: Repository scaffold and dependencies

**Files:**
- Create: `requirements.txt`
- Create: `pytest.ini`
- Create: `sheetview/__init__.py`
- Create: `tests/__init__.py`

**Interfaces:**
- Consumes: nothing.
- Produces: an importable `sheetview` package and a working `pytest` invocation from the repo root.

- [ ] **Step 1: Create the package layout**

```bash
mkdir -p sheetview/static tests
touch sheetview/__init__.py tests/__init__.py
```

- [ ] **Step 2: Write `requirements.txt`**

```
openpyxl>=3.1.5
xlrd>=2.0.1
pytest>=9.0.0
```

- [ ] **Step 3: Write `pytest.ini`**

```ini
[pytest]
testpaths = tests
python_files = test_*.py
addopts = -v
```

- [ ] **Step 4: Install dependencies**

Run: `pip install -r requirements.txt`
Expected: `xlrd` installs; `openpyxl` and `pytest` report already satisfied.

- [ ] **Step 5: Verify the toolchain**

Run: `python -c "import openpyxl, xlrd; print(openpyxl.__version__, xlrd.__version__)"`
Expected: two version numbers, no traceback.

Run: `pytest`
Expected: "no tests ran" (exit code 5), not an import error.

- [ ] **Step 6: Commit**

```bash
git add requirements.txt pytest.ini sheetview/__init__.py tests/__init__.py
git commit -m "chore: scaffold package layout and dependencies"
```

---

### Task 2: Workbook shape and value normalization

**Files:**
- Create: `sheetview/readers.py`
- Create: `tests/test_normalize.py`

**Interfaces:**
- Consumes: nothing.
- Produces:
  - `class ReadError(Exception)` with attributes `code: str` and `message: str`, constructed as `ReadError(code, message)`.
  - `normalize_value(value) -> str | int | float | bool | None` — converts one raw cell value to a JSON-safe value.
  - `dedupe_headers(raw: list) -> list[str]` — blank names become `"Column N"` (1-based position), duplicates get `" (2)"`, `" (3)"` suffixes.

Every reader in Tasks 3-5 uses these.

- [ ] **Step 1: Write the failing tests**

```python
# tests/test_normalize.py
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


def test_normalize_datetime_becomes_iso_string():
    assert normalize_value(datetime.date(2026, 1, 4)) == "2026-01-04"
    assert normalize_value(datetime.datetime(2026, 1, 4, 9, 30)) == "2026-01-04T09:30:00"
    assert normalize_value(datetime.time(9, 30)) == "09:30:00"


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
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `pytest tests/test_normalize.py -v`
Expected: FAIL — `ModuleNotFoundError: No module named 'sheetview.readers'`

- [ ] **Step 3: Write the implementation**

```python
# sheetview/readers.py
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
```

`csv` and `os` are imported now because Tasks 3-5 append to this same file.

- [ ] **Step 4: Run tests to verify they pass**

Run: `pytest tests/test_normalize.py -v`
Expected: 9 passed.

- [ ] **Step 5: Commit**

```bash
git add sheetview/readers.py tests/test_normalize.py
git commit -m "feat: add workbook value normalization and header deduping"
```

---

### Task 3: CSV reader

**Files:**
- Modify: `sheetview/readers.py` (append)
- Create: `tests/conftest.py`
- Create: `tests/test_read_csv.py`

**Interfaces:**
- Consumes: `normalize_value`, `dedupe_headers`, `ReadError` from Task 2.
- Produces:
  - `read_csv(path: str) -> list[dict]` — a one-element list of sheet dicts, each `{"name": str, "headers": list[str], "rows": list[list]}`. The sheet name is the file's stem.
  - `_tabulate(raw_rows: list[list], name: str) -> dict` — shared by Tasks 4-5.

- [ ] **Step 1: Write the fixture builder**

Fixtures are generated into a temp directory so no binary blobs live in the repo.

```python
# tests/conftest.py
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
```

- [ ] **Step 2: Write the failing tests**

```python
# tests/test_read_csv.py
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
    path = make_file("bom.csv", "\ufeffName,Age\nZoe,30\n")
    assert read_csv(path)[0]["headers"] == ["Name", "Age"]


def test_falls_back_to_cp1252(make_file):
    path = make_file("latin.csv", b"Name,City\nJos\xe9,M\xe1laga\n")
    assert read_csv(path)[0]["rows"] == [["Jos\u00e9", "M\u00e1laga"]]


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


def test_empty_file_yields_empty_sheet(make_file):
    path = make_file("empty.csv", "")
    sheets = read_csv(path)
    assert sheets[0]["headers"] == []
    assert sheets[0]["rows"] == []


def test_missing_file_raises_not_found():
    with pytest.raises(ReadError) as excinfo:
        read_csv("no/such/file.csv")
    assert excinfo.value.code == "not_found"
```

- [ ] **Step 3: Run tests to verify they fail**

Run: `pytest tests/test_read_csv.py -v`
Expected: FAIL — `ImportError: cannot import name 'read_csv'`

- [ ] **Step 4: Write the implementation**

Append to `sheetview/readers.py`:

```python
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
```

`_tabulate` receives already-coerced values here; the spreadsheet readers in Tasks 4-5 apply `normalize_value` before calling it.

- [ ] **Step 5: Run tests to verify they pass**

Run: `pytest tests/test_read_csv.py -v`
Expected: 12 passed.

- [ ] **Step 6: Commit**

```bash
git add sheetview/readers.py tests/conftest.py tests/test_read_csv.py
git commit -m "feat: read CSV files with delimiter and encoding detection"
```

---

### Task 4: XLSX reader

**Files:**
- Modify: `sheetview/readers.py` (append)
- Modify: `tests/conftest.py` (append)
- Create: `tests/test_read_xlsx.py`

**Interfaces:**
- Consumes: `normalize_value`, `_tabulate`, `ReadError` from Tasks 2-3.
- Produces: `read_xlsx(path: str) -> list[dict]` — one sheet dict per worksheet, in workbook order.

- [ ] **Step 1: Add the xlsx fixture builder**

Append to `tests/conftest.py`:

```python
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
```

- [ ] **Step 2: Write the failing tests**

```python
# tests/test_read_xlsx.py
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
    assert read_xlsx(path)[0]["rows"] == [["2026-01-04T00:00:00"]]


def test_merged_cells_keep_value_in_first_cell(make_xlsx):
    path = make_xlsx(
        "merged.xlsx",
        {"S": [["Title", None], ["a", "b"]]},
        merges={"S": ["A1:B1"]},
    )
    assert read_xlsx(path)[0]["headers"] == ["Title", "Column 2"]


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
```

- [ ] **Step 3: Run tests to verify they fail**

Run: `pytest tests/test_read_xlsx.py -v`
Expected: FAIL — `ImportError: cannot import name 'read_xlsx'`

- [ ] **Step 4: Write the implementation**

Append to `sheetview/readers.py`:

```python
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
```

`read_only=True` keeps large files fast. `data_only=True` returns the cached result of a formula rather than its text, which is what a viewer wants. Merged cells come back with the value in the first cell and `None` elsewhere, which `dedupe_headers` already turns into a `Column N` placeholder.

- [ ] **Step 5: Run tests to verify they pass**

Run: `pytest tests/test_read_xlsx.py -v`
Expected: 10 passed.

- [ ] **Step 6: Commit**

```bash
git add sheetview/readers.py tests/conftest.py tests/test_read_xlsx.py
git commit -m "feat: read xlsx workbooks via openpyxl"
```

---

### Task 5: Legacy XLS reader and format dispatch

**Files:**
- Modify: `sheetview/readers.py` (append)
- Create: `tests/test_read_workbook.py`

**Interfaces:**
- Consumes: `read_csv`, `read_xlsx` from Tasks 3-4.
- Produces:
  - `read_xls(path: str) -> list[dict]`
  - `read_workbook(path: str) -> dict` returning `{"path": str, "format": "csv"|"xlsx"|"xls", "writable": bool, "sheets": list[dict]}`. This is the single entry point the server uses in Task 6.

- [ ] **Step 1: Write the failing tests**

`xlrd` cannot write `.xls`, so a genuine legacy file is checked by hand in Task 12. These tests cover dispatch and the error paths.

```python
# tests/test_read_workbook.py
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
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `pytest tests/test_read_workbook.py -v`
Expected: FAIL — `ImportError: cannot import name 'read_workbook'`

- [ ] **Step 3: Write the implementation**

Append to `sheetview/readers.py`:

```python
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
                [normalize_value(cell) for cell in worksheet.row_values(index)]
            )
        sheets.append(_tabulate(raw_rows, worksheet.name))
    return sheets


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
```

- [ ] **Step 4: Run tests to verify they pass**

Run: `pytest -v`
Expected: all 38 tests from Tasks 2-5 pass.

- [ ] **Step 5: Verify the workbook is JSON-serializable**

Run:

```bash
printf 'Date,Item,Qty\n2026-01-04,Widget,12\n' > /c/tmp/demo.csv
python -c "import json; from sheetview.readers import read_workbook; print(json.dumps(read_workbook('C:/tmp/demo.csv'))[:120])"
```

Expected: JSON text, no `TypeError` about a non-serializable type.

- [ ] **Step 6: Commit**

```bash
git add sheetview/readers.py tests/test_read_workbook.py
git commit -m "feat: add legacy xls reader and format dispatch"
```

---

### Task 6: HTTP server

**Files:**
- Create: `sheetview/server.py`
- Create: `sheetview/static/index.html` (placeholder, replaced in Task 7)
- Create: `tests/test_server.py`

**Interfaces:**
- Consumes: `read_workbook`, `ReadError` from Task 5.
- Produces:
  - `HOST = "127.0.0.1"` and `PORT = 8731` module constants.
  - `build_server(port: int = PORT) -> ThreadingHTTPServer` — creates without serving; `port=0` binds an ephemeral port for tests.
  - `main() -> None` — binds `HOST:PORT` and serves forever.
  - Routes: `GET /health`, `GET /`, `GET /static/<name>`, `GET /api/open?path=…`.

- [ ] **Step 1: Write the failing tests**

```python
# tests/test_server.py
import json
import threading
import urllib.error
import urllib.parse
import urllib.request

import pytest

from sheetview.server import build_server


@pytest.fixture
def server():
    httpd = build_server(port=0)
    thread = threading.Thread(target=httpd.serve_forever, daemon=True)
    thread.start()
    yield "http://127.0.0.1:{}".format(httpd.server_address[1])
    httpd.shutdown()
    httpd.server_close()


def get(base, path):
    with urllib.request.urlopen(base + path) as response:
        return response.status, json.loads(response.read())


def test_health_returns_ok(server):
    status, body = get(server, "/health")
    assert status == 200
    assert body["status"] == "ok"


def test_open_returns_workbook(server, make_file):
    path = make_file("a.csv", "x,y\n1,2\n")
    status, body = get(server, "/api/open?path=" + urllib.parse.quote(path))
    assert status == 200
    assert body["format"] == "csv"
    assert body["sheets"][0]["rows"] == [[1, 2]]


def test_open_missing_file_returns_404_with_code(server):
    with pytest.raises(urllib.error.HTTPError) as excinfo:
        get(server, "/api/open?path=" + urllib.parse.quote("no/such.csv"))
    assert excinfo.value.code == 404
    assert json.loads(excinfo.value.read())["error"]["code"] == "not_found"


def test_open_unsupported_returns_415(server, make_file):
    path = make_file("a.docx", b"nope")
    with pytest.raises(urllib.error.HTTPError) as excinfo:
        get(server, "/api/open?path=" + urllib.parse.quote(path))
    assert excinfo.value.code == 415


def test_open_without_path_returns_400(server):
    with pytest.raises(urllib.error.HTTPError) as excinfo:
        get(server, "/api/open")
    assert excinfo.value.code == 400


def test_index_is_served(server):
    with urllib.request.urlopen(server + "/") as response:
        assert response.status == 200
        assert b"sheetview" in response.read().lower()


def test_static_traversal_is_refused(server):
    with pytest.raises(urllib.error.HTTPError) as excinfo:
        urllib.request.urlopen(server + "/static/../server.py")
    assert excinfo.value.code == 404


def test_unknown_route_returns_404(server):
    with pytest.raises(urllib.error.HTTPError) as excinfo:
        urllib.request.urlopen(server + "/nope")
    assert excinfo.value.code == 404
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `pytest tests/test_server.py -v`
Expected: FAIL — `ModuleNotFoundError: No module named 'sheetview.server'`

- [ ] **Step 3: Write the implementation**

```python
# sheetview/server.py
"""A tiny local HTTP server that serves the viewer and reads spreadsheets."""

import json
import mimetypes
import os
import urllib.parse
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

from sheetview.readers import ReadError, read_workbook

HOST = "127.0.0.1"
PORT = 8731

STATIC_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "static")

# Windows registry entries sometimes map .js to text/plain, which makes the
# browser refuse it as an ES module. Pin the types we care about.
mimetypes.add_type("text/javascript", ".js")
mimetypes.add_type("text/css", ".css")

_STATUS_FOR_CODE = {
    "not_found": 404,
    "unsupported_format": 415,
    "locked": 423,
    "decode_failed": 422,
    "parse_failed": 422,
}


class Handler(BaseHTTPRequestHandler):
    server_version = "SheetView"

    def log_message(self, fmt, *args):
        """Keep the console quiet; the browser is the interface."""

    def do_GET(self):
        parsed = urllib.parse.urlparse(self.path)
        route = parsed.path
        if route == "/health":
            return self._send_json(200, {"status": "ok"})
        if route == "/api/open":
            return self._handle_open(parsed)
        if route == "/":
            return self._send_static("index.html")
        if route.startswith("/static/"):
            return self._send_static(route[len("/static/"):])
        self._not_found()

    def _handle_open(self, parsed):
        paths = urllib.parse.parse_qs(parsed.query).get("path")
        if not paths or not paths[0]:
            return self._send_json(
                400,
                {"error": {"code": "bad_request", "message": "Missing 'path' parameter"}},
            )
        try:
            workbook = read_workbook(paths[0])
        except ReadError as err:
            status = _STATUS_FOR_CODE.get(err.code, 422)
            return self._send_json(
                status, {"error": {"code": err.code, "message": err.message}}
            )
        self._send_json(200, workbook)

    def _send_static(self, name):
        safe = os.path.normpath(name).replace("\\", "/")
        if safe.startswith("..") or os.path.isabs(safe):
            return self._not_found()
        full = os.path.join(STATIC_DIR, safe)
        if not os.path.isfile(full):
            return self._not_found()
        content_type = mimetypes.guess_type(full)[0] or "application/octet-stream"
        with open(full, "rb") as handle:
            body = handle.read()
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def _not_found(self):
        self._send_json(404, {"error": {"code": "not_found", "message": "Not found"}})

    def _send_json(self, status, payload):
        body = json.dumps(payload).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)


def build_server(port=PORT):
    """Create the server without starting it. Port 0 binds an ephemeral port."""
    return ThreadingHTTPServer((HOST, port), Handler)


def main():
    httpd = build_server()
    print("SheetView listening on http://{}:{}".format(HOST, PORT))
    httpd.serve_forever()


if __name__ == "__main__":
    main()
```

- [ ] **Step 4: Create the placeholder index**

```bash
mkdir -p sheetview/static
printf '<!doctype html>\n<title>SheetView</title>\n' > sheetview/static/index.html
```

Task 7 replaces this file entirely.

- [ ] **Step 5: Run tests to verify they pass**

Run: `pytest -v`
Expected: all tests pass, including the 8 new server tests.

- [ ] **Step 6: Verify the server runs standalone**

Run: `python -m sheetview.server`
Expected: prints `SheetView listening on http://127.0.0.1:8731`. Open `http://127.0.0.1:8731/health` in a browser and confirm `{"status": "ok"}`. Stop with Ctrl-C.

- [ ] **Step 7: Commit**

```bash
git add sheetview/server.py sheetview/static/index.html tests/test_server.py
git commit -m "feat: add local HTTP server with health and open endpoints"
```

---

### Task 7: Page shell and grid rendering

**Files:**
- Modify: `sheetview/static/index.html` (replace the placeholder)
- Create: `sheetview/static/style.css`
- Create: `sheetview/static/grid.js`
- Create: `sheetview/static/app.js`

**Interfaces:**
- Consumes: `GET /api/open?path=…` from Task 6.
- Produces, exported from `grid.js` and used by Tasks 8-11 and 15:
  - `createViewState(sheet) -> {sort: {column: number|null, direction: "asc"|"desc"}, filters: string[], hidden: boolean[], widths: (number|null)[]}`
  - `visibleColumns(view) -> number[]` — indices where `hidden[i]` is false.
  - `visibleRows(sheet, view) -> Array<Array>` — filters then sorts. Pure; returns references into `sheet.rows` and never mutates `sheet`.
  - `renderRows(tbody, sheet, view) -> void` — the single seam through which all row output flows.
  - `renderGrid(container, sheet, view, handlers) -> void` — builds the whole table. `handlers` is `{onSort(index), onFilter(index, value), onResizeStart(event, index, th)}`.

- [ ] **Step 1: Write `index.html`**

```html
<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>SheetView</title>
  <link rel="stylesheet" href="/static/style.css">
  <link rel="stylesheet" href="/static/print.css" media="print">
</head>
<body>
  <header id="toolbar">
    <h1 id="filename">SheetView</h1>
    <div id="actions">
      <button id="columns-toggle" type="button">Columns</button>
      <button id="export-pdf" type="button">Export PDF</button>
    </div>
  </header>
  <div id="banner" hidden></div>
  <nav id="sheet-tabs"></nav>
  <div id="columns-panel" hidden></div>
  <h2 id="print-title"></h2>
  <main id="grid"></main>
  <script type="module" src="/static/app.js"></script>
</body>
</html>
```

`print.css` arrives in Task 9; until then that link 404s harmlessly. `#print-title` is hidden by `style.css` and revealed only by `print.css` — it deliberately does not use the `hidden` attribute, which would override the print stylesheet.

- [ ] **Step 2: Write `style.css`**

```css
:root {
  --border: #d4d7dd;
  --header-bg: #f4f5f7;
  --accent: #2563eb;
  --text: #1a1c1f;
  font-family: "Segoe UI", system-ui, sans-serif;
  font-size: 14px;
}

* { box-sizing: border-box; }

body {
  margin: 0;
  color: var(--text);
  display: flex;
  flex-direction: column;
  height: 100vh;
}

#toolbar {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 1rem;
  padding: 0.5rem 1rem;
  border-bottom: 1px solid var(--border);
}

#filename { font-size: 1rem; font-weight: 600; margin: 0; }

#actions { display: flex; gap: 0.5rem; }

button {
  font: inherit;
  padding: 0.35rem 0.75rem;
  border: 1px solid var(--border);
  border-radius: 4px;
  background: #fff;
  cursor: pointer;
}

button:hover:not(:disabled) { border-color: var(--accent); }
button:disabled { color: #999; cursor: default; }

#banner {
  padding: 0.6rem 1rem;
  background: #fdecea;
  border-bottom: 1px solid #f5c2bd;
}

#sheet-tabs {
  display: flex;
  gap: 0.25rem;
  padding: 0.4rem 1rem 0;
  border-bottom: 1px solid var(--border);
  overflow-x: auto;
}

.tab {
  border-bottom: none;
  border-radius: 4px 4px 0 0;
  background: var(--header-bg);
  white-space: nowrap;
}

.tab[aria-selected="true"] { background: #fff; font-weight: 600; }

#columns-panel {
  padding: 0.5rem 1rem;
  border-bottom: 1px solid var(--border);
  display: flex;
  flex-wrap: wrap;
  gap: 0.75rem;
}

#print-title { display: none; }

#grid { flex: 1; overflow: auto; }

table {
  border-collapse: collapse;
  table-layout: fixed;
  width: max-content;
}

th, td {
  border: 1px solid var(--border);
  padding: 0.25rem 0.5rem;
  text-align: left;
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
}

thead th {
  position: sticky;
  top: 0;
  background: var(--header-bg);
  user-select: none;
  z-index: 1;
}

th.sortable { cursor: pointer; }

thead tr.filter-row th { top: 2rem; padding: 0; cursor: default; }

.filter-row input {
  font: inherit;
  width: 100%;
  border: none;
  padding: 0.25rem 0.5rem;
  background: #fff;
}

td.numeric { text-align: right; font-variant-numeric: tabular-nums; }

.resizer {
  position: absolute;
  right: 0;
  top: 0;
  width: 5px;
  height: 100%;
  cursor: col-resize;
}
```

- [ ] **Step 3: Write `grid.js`**

```js
// Pure view logic plus DOM rendering for one worksheet.

export function createViewState(sheet) {
  return {
    sort: { column: null, direction: "asc" },
    filters: sheet.headers.map(() => ""),
    hidden: sheet.headers.map(() => false),
    widths: sheet.headers.map(() => null),
  };
}

export function visibleColumns(view) {
  const columns = [];
  view.hidden.forEach((isHidden, index) => {
    if (!isHidden) columns.push(index);
  });
  return columns;
}

function matchesFilters(row, filters) {
  return filters.every((term, index) => {
    if (!term) return true;
    const cell = row[index];
    const text = cell === null || cell === undefined ? "" : String(cell);
    return text.toLowerCase().includes(term.toLowerCase());
  });
}

function compare(a, b) {
  const aEmpty = a === null || a === undefined;
  const bEmpty = b === null || b === undefined;
  if (aEmpty) return bEmpty ? 0 : 1;
  if (bEmpty) return -1;
  if (typeof a === "number" && typeof b === "number") return a - b;
  return String(a).localeCompare(String(b), undefined, { numeric: true });
}

export function visibleRows(sheet, view) {
  const rows = sheet.rows.filter((row) => matchesFilters(row, view.filters));
  const { column, direction } = view.sort;
  if (column === null) return rows;
  const sorted = rows.slice().sort((a, b) => compare(a[column], b[column]));
  return direction === "desc" ? sorted.reverse() : sorted;
}

export function renderRows(tbody, sheet, view) {
  const columns = visibleColumns(view);
  const fragment = document.createDocumentFragment();
  for (const row of visibleRows(sheet, view)) {
    const tr = document.createElement("tr");
    for (const index of columns) {
      const td = document.createElement("td");
      const value = row[index];
      if (typeof value === "number") td.className = "numeric";
      td.textContent = value === null || value === undefined ? "" : String(value);
      tr.appendChild(td);
    }
    fragment.appendChild(tr);
  }
  tbody.replaceChildren(fragment);
}

export function renderGrid(container, sheet, view, handlers) {
  const columns = visibleColumns(view);
  const table = document.createElement("table");

  const colgroup = document.createElement("colgroup");
  for (const index of columns) {
    const col = document.createElement("col");
    if (view.widths[index]) col.style.width = `${view.widths[index]}px`;
    colgroup.appendChild(col);
  }
  table.appendChild(colgroup);

  const thead = document.createElement("thead");

  const headerRow = document.createElement("tr");
  for (const index of columns) {
    const th = document.createElement("th");
    th.className = "sortable";
    th.dataset.column = String(index);
    const arrow =
      view.sort.column === index
        ? view.sort.direction === "asc"
          ? " \u25b2"
          : " \u25bc"
        : "";
    th.textContent = sheet.headers[index] + arrow;
    th.addEventListener("click", () => handlers.onSort(index));
    const resizer = document.createElement("span");
    resizer.className = "resizer";
    resizer.addEventListener("mousedown", (event) =>
      handlers.onResizeStart(event, index, th),
    );
    th.appendChild(resizer);
    headerRow.appendChild(th);
  }
  thead.appendChild(headerRow);

  const filterRow = document.createElement("tr");
  filterRow.className = "filter-row";
  for (const index of columns) {
    const th = document.createElement("th");
    const input = document.createElement("input");
    input.type = "search";
    input.value = view.filters[index];
    input.placeholder = "Filter";
    input.addEventListener("input", () => handlers.onFilter(index, input.value));
    th.appendChild(input);
    filterRow.appendChild(th);
  }
  thead.appendChild(filterRow);
  table.appendChild(thead);

  const tbody = document.createElement("tbody");
  table.appendChild(tbody);
  container.replaceChildren(table);
  renderRows(tbody, sheet, view);
}
```

- [ ] **Step 4: Write `app.js`**

```js
import { createViewState, renderGrid, renderRows, visibleColumns } from "./grid.js";

const state = {
  workbook: null,
  activeSheet: 0,
  views: [],
};

const elements = {
  filename: document.getElementById("filename"),
  printTitle: document.getElementById("print-title"),
  banner: document.getElementById("banner"),
  tabs: document.getElementById("sheet-tabs"),
  grid: document.getElementById("grid"),
  columnsPanel: document.getElementById("columns-panel"),
  columnsToggle: document.getElementById("columns-toggle"),
  exportPdf: document.getElementById("export-pdf"),
};

function showError(message) {
  elements.banner.textContent = message;
  elements.banner.hidden = false;
}

function currentSheet() {
  return state.workbook.sheets[state.activeSheet];
}

function currentView() {
  return state.views[state.activeSheet];
}

const handlers = {
  onSort(index) {
    const view = currentView();
    if (view.sort.column !== index) {
      view.sort = { column: index, direction: "asc" };
    } else if (view.sort.direction === "asc") {
      view.sort = { column: index, direction: "desc" };
    } else {
      view.sort = { column: null, direction: "asc" };
    }
    draw();
  },

  onFilter(index, value) {
    currentView().filters[index] = value;
    const tbody = elements.grid.querySelector("tbody");
    if (tbody) renderRows(tbody, currentSheet(), currentView());
  },

  onResizeStart(event, index, th) {
    event.preventDefault();
    event.stopPropagation();
    const startX = event.clientX;
    const startWidth = th.getBoundingClientRect().width;
    const view = currentView();

    function onMove(moveEvent) {
      const width = Math.max(40, startWidth + moveEvent.clientX - startX);
      view.widths[index] = width;
      const position = visibleColumns(view).indexOf(index);
      const col = elements.grid.querySelectorAll("colgroup col")[position];
      if (col) col.style.width = `${width}px`;
    }

    function onUp() {
      window.removeEventListener("mousemove", onMove);
      window.removeEventListener("mouseup", onUp);
    }

    window.addEventListener("mousemove", onMove);
    window.addEventListener("mouseup", onUp);
  },
};

function drawTabs() {
  const fragment = document.createDocumentFragment();
  state.workbook.sheets.forEach((sheet, index) => {
    const tab = document.createElement("button");
    tab.className = "tab";
    tab.type = "button";
    tab.textContent = sheet.name;
    tab.setAttribute("aria-selected", String(index === state.activeSheet));
    tab.addEventListener("click", () => {
      state.activeSheet = index;
      draw();
    });
    fragment.appendChild(tab);
  });
  elements.tabs.replaceChildren(fragment);
  elements.tabs.hidden = state.workbook.sheets.length < 2;
}

function drawColumnsPanel() {
  const sheet = currentSheet();
  const view = currentView();
  const fragment = document.createDocumentFragment();
  sheet.headers.forEach((header, index) => {
    const label = document.createElement("label");
    const checkbox = document.createElement("input");
    checkbox.type = "checkbox";
    checkbox.checked = !view.hidden[index];
    checkbox.addEventListener("change", () => {
      view.hidden[index] = !checkbox.checked;
      draw();
    });
    label.append(checkbox, ` ${header}`);
    fragment.appendChild(label);
  });
  elements.columnsPanel.replaceChildren(fragment);
}

function draw() {
  drawTabs();
  drawColumnsPanel();
  renderGrid(elements.grid, currentSheet(), currentView(), handlers);
}

async function open(path) {
  let response;
  try {
    response = await fetch(`/api/open?path=${encodeURIComponent(path)}`);
  } catch (error) {
    showError("Could not reach the SheetView server.");
    return;
  }
  const payload = await response.json();
  if (!response.ok) {
    showError(payload.error ? payload.error.message : "Could not open that file.");
    return;
  }
  state.workbook = payload;
  state.activeSheet = 0;
  state.views = payload.sheets.map(createViewState);
  const name = path.split(/[\\/]/).pop();
  elements.filename.textContent = name;
  elements.printTitle.textContent = name;
  document.title = `${name} \u2014 SheetView`;
  elements.banner.hidden = true;
  draw();
}

elements.columnsToggle.addEventListener("click", () => {
  elements.columnsPanel.hidden = !elements.columnsPanel.hidden;
});

elements.exportPdf.addEventListener("click", () => window.print());

const requested = new URLSearchParams(window.location.search).get("file");
if (requested) {
  open(requested);
} else {
  showError("No file requested. Double-click a spreadsheet to open it here.");
}
```

- [ ] **Step 5: Verify in the browser**

```bash
printf 'Date,Item,Qty\n2026-01-04,Widget,12\n2026-01-05,Gadget,3\n' > /c/tmp/demo.csv
python -m sheetview.server
```

Open `http://127.0.0.1:8731/?file=C:/tmp/demo.csv`. Confirm each of these:

- The filename shows in the toolbar and the browser tab title.
- Three columns, two rows, with `Qty` right-aligned.
- Clicking `Date` sorts ascending (▲), again descending (▼), again unsorted.
- Typing `Widget` in the Item filter leaves one row.
- **Columns** → unticking `Qty` removes that column.
- Dragging a header's right edge resizes the column.

- [ ] **Step 6: Commit**

```bash
git add sheetview/static/index.html sheetview/static/style.css sheetview/static/app.js sheetview/static/grid.js
git commit -m "feat: add viewer page with grid, tabs, sort, filter and column controls"
```

---

### Task 8: Grid logic tests

**Files:**
- Create: `tests/test_grid.mjs`

**Interfaces:**
- Consumes: `createViewState`, `visibleRows`, `visibleColumns` from Task 7.
- Produces: a `node --test` suite over the pure view logic.

The rendering functions are checked by hand in Task 7. The pure functions get real tests because sort and filter semantics are where the bugs live. `grid.js` touches `document` only inside `renderRows`/`renderGrid`, which these tests never call, so importing it under Node is safe.

- [ ] **Step 1: Write the failing tests**

```js
// tests/test_grid.mjs
import assert from "node:assert/strict";
import { test } from "node:test";

import {
  createViewState,
  visibleColumns,
  visibleRows,
} from "../sheetview/static/grid.js";

function makeSheet() {
  return {
    name: "S",
    headers: ["Name", "Qty"],
    rows: [
      ["Widget", 12],
      ["Gadget", 3],
      ["Doohickey", null],
    ],
  };
}

test("createViewState starts unsorted, unfiltered, all columns visible", () => {
  const view = createViewState(makeSheet());
  assert.equal(view.sort.column, null);
  assert.deepEqual(view.filters, ["", ""]);
  assert.deepEqual(view.hidden, [false, false]);
  assert.deepEqual(view.widths, [null, null]);
});

test("unsorted view returns rows in file order", () => {
  const sheet = makeSheet();
  assert.deepEqual(visibleRows(sheet, createViewState(sheet)), sheet.rows);
});

test("numeric sort compares numerically and puts blanks last", () => {
  const sheet = makeSheet();
  const view = createViewState(sheet);
  view.sort = { column: 1, direction: "asc" };
  assert.deepEqual(
    visibleRows(sheet, view).map((row) => row[1]),
    [3, 12, null],
  );
});

test("descending sort reverses", () => {
  const sheet = makeSheet();
  const view = createViewState(sheet);
  view.sort = { column: 1, direction: "desc" };
  assert.deepEqual(
    visibleRows(sheet, view).map((row) => row[1]),
    [null, 12, 3],
  );
});

test("text sort is alphabetical", () => {
  const sheet = makeSheet();
  const view = createViewState(sheet);
  view.sort = { column: 0, direction: "asc" };
  assert.deepEqual(
    visibleRows(sheet, view).map((row) => row[0]),
    ["Doohickey", "Gadget", "Widget"],
  );
});

test("filter matches substrings case-insensitively", () => {
  const sheet = makeSheet();
  const view = createViewState(sheet);
  view.filters[0] = "wid";
  assert.deepEqual(visibleRows(sheet, view), [["Widget", 12]]);
});

test("filters across columns combine with AND", () => {
  const sheet = makeSheet();
  const view = createViewState(sheet);
  view.filters[0] = "get";
  view.filters[1] = "3";
  assert.deepEqual(visibleRows(sheet, view), [["Gadget", 3]]);
});

test("sorting and filtering never mutate the sheet", () => {
  const sheet = makeSheet();
  const view = createViewState(sheet);
  view.filters[0] = "wid";
  view.sort = { column: 0, direction: "desc" };
  visibleRows(sheet, view);
  assert.deepEqual(sheet.rows[0], ["Widget", 12]);
  assert.equal(sheet.rows.length, 3);
});

test("visibleRows returns references into sheet.rows", () => {
  const sheet = makeSheet();
  const view = createViewState(sheet);
  view.sort = { column: 0, direction: "asc" };
  assert.equal(sheet.rows.indexOf(visibleRows(sheet, view)[0]), 2);
});

test("hidden columns drop out of visibleColumns", () => {
  const sheet = makeSheet();
  const view = createViewState(sheet);
  view.hidden[1] = true;
  assert.deepEqual(visibleColumns(view), [0]);
});
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `node --test tests/test_grid.mjs`
Expected: FAIL — if `grid.js` is absent the import errors; otherwise any failure points at a real bug.

- [ ] **Step 3: Fix any failures in `grid.js`**

A failure here is a bug in `grid.js` from Task 7, not in the test. Fix it there.

- [ ] **Step 4: Run tests to verify they pass**

Run: `node --test tests/test_grid.mjs`
Expected: 10 passing, 0 failing.

- [ ] **Step 5: Commit**

```bash
git add tests/test_grid.mjs
git commit -m "test: cover grid sort, filter and column visibility logic"
```

---

### Task 9: Print stylesheet and PDF export

**Files:**
- Create: `sheetview/static/print.css`
- Modify: `sheetview/static/app.js`

**Interfaces:**
- Consumes: the DOM from Task 7 and the Export PDF button, already wired to `window.print()`.
- Produces: `applyPrintOrientation() -> void` in `app.js`, called at the end of `draw()`.

- [ ] **Step 1: Write `print.css`**

```css
@page {
  margin: 12mm;
}

#toolbar,
#sheet-tabs,
#columns-panel,
#banner,
.filter-row,
.resizer {
  display: none !important;
}

body {
  height: auto;
  display: block;
}

#print-title {
  display: block;
  font-size: 12pt;
  font-weight: 600;
  margin: 0 0 6pt;
}

#grid {
  overflow: visible;
  height: auto;
}

table {
  width: 100%;
  table-layout: auto;
  font-size: 9pt;
}

/* This is what repeats the header row on every printed page. */
thead {
  display: table-header-group;
}

tr {
  break-inside: avoid;
  page-break-inside: avoid;
}

th, td {
  white-space: normal;
  overflow: visible;
  border: 1px solid #999;
  padding: 2pt 4pt;
}

/* Undo the sticky header, which otherwise prints floating over row one. */
thead th {
  position: static;
  background: #eee !important;
  -webkit-print-color-adjust: exact;
  print-color-adjust: exact;
}
```

- [ ] **Step 2: Add landscape switching to `app.js`**

Page orientation cannot be driven by a media query on column count, so the app writes an `@page` rule. Add this function and call `applyPrintOrientation()` as the last line of `draw()`:

```js
function applyPrintOrientation() {
  const columnCount = visibleColumns(currentView()).length;
  let style = document.getElementById("print-orientation");
  if (!style) {
    style = document.createElement("style");
    style.id = "print-orientation";
    document.head.appendChild(style);
  }
  const orientation = columnCount > 6 ? "landscape" : "portrait";
  style.textContent = `@page { size: ${orientation}; margin: 12mm; }`;
}
```

- [ ] **Step 3: Verify by printing**

Run `python -m sheetview.server`, open `http://127.0.0.1:8731/?file=C:/tmp/demo.csv`, filter to one row, hide one column, then click **Export PDF**.

Expected in the print preview: no toolbar, no tabs, no filter boxes; the filename as a heading; only the visible columns; only the filtered rows. Save as PDF and open the result to confirm.

Then make a wider file and confirm the preview turns landscape:

```bash
printf 'a,b,c,d,e,f,g,h\n1,2,3,4,5,6,7,8\n' > /c/tmp/wide.csv
```

- [ ] **Step 4: Commit**

```bash
git add sheetview/static/print.css sheetview/static/app.js
git commit -m "feat: add print stylesheet and PDF export"
```

---

### Task 10: Launcher

**Files:**
- Create: `sheetview/launcher.py`
- Create: `sheetview/launcher.pyw`
- Create: `tests/test_launcher.py`

**Interfaces:**
- Consumes: `HOST`, `PORT` from `sheetview.server` (Task 6).
- Produces, in `sheetview/launcher.py`:
  - `is_running(timeout: float = 0.4) -> bool`
  - `start_server() -> None`
  - `wait_for_server(attempts: int = 40, delay: float = 0.25) -> bool`
  - `viewer_url(path: str) -> str`
  - `main(argv: list[str]) -> int` — `0` success, `1` server failed to start, `2` no argument.

The logic lives in `launcher.py` so it can be imported and tested; `launcher.pyw` is a thin shim, because the `.pyw` extension is what makes Windows run it under `pythonw.exe` with no console flash.

- [ ] **Step 1: Write the failing tests**

```python
# tests/test_launcher.py
import pathlib
import urllib.parse

from sheetview import launcher


def test_viewer_url_contains_absolute_encoded_path(tmp_path):
    target = tmp_path / "my file.csv"
    target.write_text("a\n")
    url = launcher.viewer_url(str(target))
    assert url.startswith("http://127.0.0.1:8731/?file=")
    encoded = url.split("file=", 1)[1]
    assert urllib.parse.unquote(encoded) == str(pathlib.Path(target).resolve())


def test_viewer_url_resolves_relative_paths(tmp_path, monkeypatch):
    target = tmp_path / "rel.csv"
    target.write_text("a\n")
    monkeypatch.chdir(tmp_path)
    url = launcher.viewer_url("rel.csv")
    unquoted = urllib.parse.unquote(url.split("file=", 1)[1])
    assert unquoted == str(pathlib.Path(target).resolve())


def test_viewer_url_encodes_spaces(tmp_path):
    target = tmp_path / "with space.csv"
    target.write_text("a\n")
    assert " " not in launcher.viewer_url(str(target))


def test_is_running_false_when_nothing_listening(monkeypatch):
    monkeypatch.setattr(launcher, "PORT", 1)
    assert launcher.is_running(timeout=0.2) is False


def test_main_without_argument_returns_error_code(monkeypatch):
    messages = []
    monkeypatch.setattr(launcher, "fail", messages.append)
    assert launcher.main([]) == 2
    assert messages
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `pytest tests/test_launcher.py -v`
Expected: FAIL — `ImportError: cannot import name 'launcher' from 'sheetview'`

- [ ] **Step 3: Write `sheetview/launcher.py`**

```python
"""Double-click entry point: ensure the server is up, then open the browser."""

import os
import pathlib
import subprocess
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
import webbrowser

from sheetview.server import HOST, PORT

CREATE_NO_WINDOW = 0x08000000


def is_running(timeout=0.4):
    """True when a SheetView server answers on the expected port."""
    url = "http://{}:{}/health".format(HOST, PORT)
    try:
        with urllib.request.urlopen(url, timeout=timeout) as response:
            return response.status == 200
    except (urllib.error.URLError, OSError):
        return False


def start_server():
    """Spawn the server as a detached, windowless process."""
    root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    executable = sys.executable
    if executable.lower().endswith("pythonw.exe"):
        candidate = executable[: -len("pythonw.exe")] + "python.exe"
        if os.path.exists(candidate):
            executable = candidate
    subprocess.Popen(
        [executable, "-m", "sheetview.server"],
        cwd=root,
        creationflags=CREATE_NO_WINDOW if os.name == "nt" else 0,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )


def wait_for_server(attempts=40, delay=0.25):
    """Poll health until the server answers or we give up (~10 seconds)."""
    for _ in range(attempts):
        if is_running():
            return True
        time.sleep(delay)
    return False


def viewer_url(path):
    """Build the viewer URL for one file."""
    absolute = str(pathlib.Path(path).resolve())
    return "http://{}:{}/?file={}".format(HOST, PORT, urllib.parse.quote(absolute))


def fail(message):
    """Report a failure. There is no console to print to under pythonw.exe."""
    try:
        import ctypes

        ctypes.windll.user32.MessageBoxW(0, message, "SheetView", 0x10)
    except Exception:
        sys.stderr.write(message + "\n")


def main(argv):
    if not argv:
        fail("SheetView needs a file to open.\n\nUsage: launcher.pyw <file>")
        return 2
    if not is_running():
        start_server()
        if not wait_for_server():
            fail("SheetView could not start its local server on port {}.".format(PORT))
            return 1
    webbrowser.open(viewer_url(argv[0]))
    return 0
```

`is_running` reads `PORT` through the module global rather than a local copy, which is what lets the test monkeypatch it.

- [ ] **Step 4: Write `sheetview/launcher.pyw`**

Windows runs this one under `pythonw.exe`. It puts the repo root on `sys.path` first, because a double-click starts with an arbitrary working directory.

```python
"""Windows double-click shim. All logic lives in launcher.py."""

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from sheetview.launcher import main  # noqa: E402

sys.exit(main(sys.argv[1:]))
```

- [ ] **Step 5: Run tests to verify they pass**

Run: `pytest tests/test_launcher.py -v`
Expected: 5 passed.

- [ ] **Step 6: Verify end to end from a cold start**

Stop any running server first, then:

```bash
python sheetview/launcher.pyw C:/tmp/demo.csv
```

Expected: a browser tab opens showing `demo.csv`, with no console window left behind. Run it again against `C:/tmp/wide.csv` and confirm the second tab opens immediately — the server was reused.

- [ ] **Step 7: Commit**

```bash
git add sheetview/launcher.py sheetview/launcher.pyw tests/test_launcher.py
git commit -m "feat: add double-click launcher that starts the server on demand"
```

---

### Task 11: Windows file-type registration script

**Files:**
- Create: `sheetview/register-file-types.ps1`

**Interfaces:**
- Consumes: `sheetview/launcher.pyw` from Task 10.
- Produces: a script the user runs themselves. It is never run as part of the build.

- [ ] **Step 1: Write the script**

```powershell
<#
.SYNOPSIS
    Register or unregister SheetView as a handler for spreadsheet files.
.DESCRIPTION
    Writes per-user entries under HKCU:\Software\Classes. No admin rights are
    needed and nothing outside the current user's profile is touched. Excel is
    left installed and untouched; this only adds SheetView to the "Open with"
    list for the extensions you pass.
.EXAMPLE
    .\register-file-types.ps1 -WhatIf
.EXAMPLE
    .\register-file-types.ps1 -Extensions .csv
.EXAMPLE
    .\register-file-types.ps1 -Unregister
#>
[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [string[]]$Extensions = @('.csv', '.xls', '.xlsx'),
    [switch]$Unregister
)

$ErrorActionPreference = 'Stop'

$launcher = Join-Path $PSScriptRoot 'launcher.pyw'
$progId = 'SheetView.Spreadsheet'
$classes = 'HKCU:\Software\Classes'

if (-not (Test-Path $launcher)) {
    throw "Launcher not found at $launcher"
}

if ($Unregister) {
    foreach ($ext in $Extensions) {
        $key = Join-Path $classes "$ext\OpenWithProgids"
        if (Test-Path $key) {
            if ($PSCmdlet.ShouldProcess($key, "Remove $progId")) {
                Remove-ItemProperty -Path $key -Name $progId -ErrorAction SilentlyContinue
            }
        }
    }
    $progKey = Join-Path $classes $progId
    if (Test-Path $progKey) {
        if ($PSCmdlet.ShouldProcess($progKey, 'Remove')) {
            Remove-Item -Path $progKey -Recurse -Force
        }
    }
    Write-Host 'SheetView unregistered.'
    Write-Host 'Pick your preferred default again via Open with > Choose another app.'
    return
}

$pythonw = (Get-Command pythonw.exe -ErrorAction SilentlyContinue).Source
if (-not $pythonw) {
    $pythonw = (Get-Command python.exe -ErrorAction SilentlyContinue).Source
}
if (-not $pythonw) {
    throw 'Neither pythonw.exe nor python.exe is on PATH.'
}

$command = '"{0}" "{1}" "%1"' -f $pythonw, $launcher

if ($PSCmdlet.ShouldProcess("$classes\$progId", 'Create ProgID')) {
    New-Item -Path (Join-Path $classes "$progId\shell\open\command") -Force | Out-Null
    Set-ItemProperty -Path (Join-Path $classes $progId) -Name '(Default)' `
        -Value 'Spreadsheet (SheetView)'
    Set-ItemProperty -Path (Join-Path $classes "$progId\shell\open\command") `
        -Name '(Default)' -Value $command
}

foreach ($ext in $Extensions) {
    $key = Join-Path $classes "$ext\OpenWithProgids"
    if ($PSCmdlet.ShouldProcess($key, "Offer $progId")) {
        New-Item -Path $key -Force | Out-Null
        Set-ItemProperty -Path $key -Name $progId -Value ([byte[]]@()) -Type None
    }
}

Write-Host "SheetView registered for: $($Extensions -join ', ')"
Write-Host "Command: $command"
Write-Host ''
Write-Host 'SheetView now appears under right-click > Open with. To make it the'
Write-Host 'default for an extension: right-click a file > Open with > Choose'
Write-Host 'another app > SheetView > Always use this app.'
```

The script registers SheetView as an *available* handler and explains how to promote it to default. It deliberately does not write `UserChoice` directly — Windows 10 and 11 hash-protect that key, and forcing it is the pattern anti-malware tooling flags as file-association hijacking.

- [ ] **Step 2: Dry-run the script**

Run:

```bash
powershell -ExecutionPolicy Bypass -File sheetview/register-file-types.ps1 -WhatIf
```

Expected: a list of the registry keys it *would* create, and no actual changes.

- [ ] **Step 3: Commit**

```bash
git add sheetview/register-file-types.ps1
git commit -m "feat: add per-user Windows file-type registration script"
```

**Do not run this script for real without asking the user.** `-WhatIf` is safe to run freely.

---

### Task 12: README and Phase 1 verification

**Files:**
- Create: `README.md`

**Interfaces:**
- Consumes: everything from Tasks 1-11.
- Produces: install and usage documentation.

- [ ] **Step 1: Write `README.md`**

````markdown
# SheetView

A fast local viewer for CSV, XLSX and legacy XLS files, with PDF export.
Double-click a spreadsheet and it opens in your browser.

## Install

```bash
pip install -r requirements.txt
```

Register the file types — per-user, no admin rights, reversible:

```powershell
powershell -ExecutionPolicy Bypass -File sheetview/register-file-types.ps1
```

Then right-click a spreadsheet → Open with → Choose another app → SheetView →
Always use this app. To undo, run the same script with `-Unregister`.

## Use

Double-click a `.csv`, `.xlsx` or `.xls` file. Or open one directly:

```bash
python sheetview/launcher.pyw path/to/file.xlsx
```

- Switch worksheets with the tabs above the grid.
- Click a column header to sort: ascending → descending → unsorted.
- Type in the filter row to narrow rows. Filters combine across columns.
- **Columns** toggles which columns show. Drag a header's edge to resize.
- **Export PDF** prints exactly what you see — current filters, current
  columns — through your browser's Save as PDF.

## Supported formats

| Extension | Read | Write |
|---|---|---|
| `.csv`, `.tsv`, `.txt` | yes | yes |
| `.xlsx`, `.xlsm` | yes | yes |
| `.xls` (legacy) | yes | no — save as `.xlsx` |

Formulas display their last-calculated value. Cell colours, fonts, charts and
pivot tables are not rendered.

## Development

```bash
pytest                          # Python tests
node --test tests/test_grid.mjs # frontend logic tests
python -m sheetview.server      # run the server in the foreground
```

The server binds `127.0.0.1:8731` only. The frontend has no build step —
`sheetview/static/*.js` load directly as ES modules.

Design and plan documents live in `docs/superpowers/`.
````

- [ ] **Step 2: Run the whole suite**

Run: `pytest`
Expected: all Python tests pass.

Run: `node --test tests/test_grid.mjs`
Expected: all frontend tests pass.

- [ ] **Step 3: Walk the spec's behaviour by hand**

With the server running, confirm each of these and report any that fail:

- [ ] A multi-sheet `.xlsx` shows one tab per worksheet, in workbook order.
- [ ] A semicolon-delimited CSV lands in the right columns.
- [ ] A UTF-8-BOM CSV shows a clean first header — no `ï»¿`.
- [ ] A real legacy `.xls` opens.
- [ ] An empty file opens without a traceback.
- [ ] A file currently open in Excel shows the "locked" banner, not a stack trace.
- [ ] A `.docx` shows the "cannot open" banner.
- [ ] Sort, filter, hide-column and resize behave as the README describes.
- [ ] Export PDF yields a PDF with repeated headers and no UI chrome.
- [ ] Closing the browser and double-clicking another file reuses the server.

- [ ] **Step 4: Commit**

```bash
git add README.md
git commit -m "docs: add README covering install, usage and development"
```

**Phase 1 ends here.** The viewer is fully usable read-only. Stop and confirm with the user before starting Phase 2.

---

## Phase 2 — Cell editing

Do not start these tasks until Phase 1 is verified working end to end and the user has confirmed.

### Task 13: Writers

**Files:**
- Create: `sheetview/writers.py`
- Create: `tests/test_writers.py`

**Interfaces:**
- Consumes: `read_workbook` from Task 5 (used by the tests only).
- Produces:
  - `class WriteError(Exception)` with `code: str` and `message: str`, same shape as `ReadError`.
  - `write_workbook(workbook: dict, path: str | None = None) -> str` — writes and returns the path written. Dispatches on the target extension. Raises `WriteError("read_only", …)` when `workbook["format"] == "xls"` and the target is not `.xlsx`.

- [ ] **Step 1: Write the failing tests**

```python
# tests/test_writers.py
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


def test_xlsx_round_trips_all_sheets(make_xlsx):
    path = make_xlsx("a.xlsx", {"One": [["a"], [1]], "Two": [["b"], [2]]})
    write_workbook(read_workbook(path))
    reloaded = read_workbook(path)
    assert [s["name"] for s in reloaded["sheets"]] == ["One", "Two"]
    assert reloaded["sheets"][1]["rows"] == [[2]]


def test_multi_sheet_csv_is_rejected(make_file):
    path = make_file("a.csv", "a\n1\n")
    book = read_workbook(path)
    book["sheets"].append({"name": "extra", "headers": ["b"], "rows": [[2]]})
    with pytest.raises(WriteError) as excinfo:
        write_workbook(book)
    assert excinfo.value.code == "multi_sheet_csv"


def test_xls_is_read_only(make_xlsx):
    book = read_workbook(make_xlsx("a.xlsx", {"S": [["a"], [1]]}))
    book["format"] = "xls"
    book["writable"] = False
    with pytest.raises(WriteError) as excinfo:
        write_workbook(book)
    assert excinfo.value.code == "read_only"


def test_xls_can_be_saved_as_xlsx(make_xlsx, tmp_path):
    book = read_workbook(make_xlsx("a.xlsx", {"S": [["a"], [1]]}))
    book["format"] = "xls"
    book["writable"] = False
    target = str(tmp_path / "converted.xlsx")
    assert write_workbook(book, target) == target
    assert read_workbook(target)["sheets"][0]["rows"] == [[1]]


def test_original_survives_a_failed_write(make_file, monkeypatch):
    path = make_file("a.csv", "a\n1\n")
    book = read_workbook(path)

    def boom(*args, **kwargs):
        raise OSError("disk full")

    monkeypatch.setattr("os.replace", boom)
    with pytest.raises(WriteError):
        write_workbook(book)
    assert read_workbook(path)["sheets"][0]["rows"] == [[1]]
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `pytest tests/test_writers.py -v`
Expected: FAIL — `ModuleNotFoundError: No module named 'sheetview.writers'`

- [ ] **Step 3: Write the implementation**

```python
# sheetview/writers.py
"""Write a workbook dict back to disk, atomically."""

import csv
import os
import tempfile


class WriteError(Exception):
    """A workbook could not be written, with a machine-readable reason code."""

    def __init__(self, code, message):
        super().__init__(message)
        self.code = code
        self.message = message


def _cleanup(path):
    try:
        os.remove(path)
    except OSError:
        pass


def _atomic_replace(target, write_body):
    """Write via a temp file in the same directory, then swap it in.

    A failure anywhere leaves the original file untouched.
    """
    directory = os.path.dirname(os.path.abspath(target)) or "."
    handle, temp_path = tempfile.mkstemp(dir=directory, suffix=".tmp")
    os.close(handle)
    try:
        write_body(temp_path)
        os.replace(temp_path, target)
    except PermissionError:
        _cleanup(temp_path)
        raise WriteError("locked", "File is locked by another program: {}".format(target))
    except OSError as exc:
        _cleanup(temp_path)
        raise WriteError("write_failed", "Could not write {}: {}".format(target, exc))
    return target


def _write_csv(workbook, target):
    if len(workbook["sheets"]) != 1:
        raise WriteError(
            "multi_sheet_csv",
            "A CSV file holds one sheet; this workbook has {}.".format(
                len(workbook["sheets"])
            ),
        )
    sheet = workbook["sheets"][0]

    def body(temp_path):
        with open(temp_path, "w", encoding="utf-8", newline="") as handle:
            writer = csv.writer(handle)
            writer.writerow(sheet["headers"])
            for row in sheet["rows"]:
                writer.writerow(["" if cell is None else cell for cell in row])

    return _atomic_replace(target, body)


def _write_xlsx(workbook, target):
    import openpyxl

    def body(temp_path):
        book = openpyxl.Workbook()
        book.remove(book.active)
        for sheet in workbook["sheets"]:
            worksheet = book.create_sheet(title=sheet["name"][:31])
            worksheet.append(sheet["headers"])
            for row in sheet["rows"]:
                worksheet.append(list(row))
        book.save(temp_path)

    return _atomic_replace(target, body)


def write_workbook(workbook, path=None):
    """Write a workbook to `path`, or back to where it was read from."""
    target = path or workbook["path"]
    extension = os.path.splitext(target)[1].lower()

    if workbook.get("format") == "xls" and extension != ".xlsx":
        raise WriteError(
            "read_only",
            "Legacy .xls files cannot be saved. Save as .xlsx instead.",
        )

    if extension in (".csv", ".tsv", ".txt"):
        return _write_csv(workbook, target)
    if extension in (".xlsx", ".xlsm"):
        return _write_xlsx(workbook, target)
    raise WriteError("unsupported_format", "Cannot write {} files".format(extension))
```

Writing a CSV always uses a comma, even when the source was semicolon-delimited. That is a deliberate simplification; note it in the README if it ever bites.

- [ ] **Step 4: Run tests to verify they pass**

Run: `pytest tests/test_writers.py -v`
Expected: 9 passed.

- [ ] **Step 5: Commit**

```bash
git add sheetview/writers.py tests/test_writers.py
git commit -m "feat: write workbooks back to csv and xlsx atomically"
```

---

### Task 14: Save endpoint

**Files:**
- Modify: `sheetview/server.py`
- Modify: `tests/test_server.py` (append)

**Interfaces:**
- Consumes: `write_workbook`, `WriteError` from Task 13.
- Produces: `POST /api/save` — body is the workbook JSON plus an optional `"save_as": str`. Returns `{"path": str}` on success.

- [ ] **Step 1: Write the failing tests**

Append to `tests/test_server.py`:

```python
def post(base, path, payload):
    data = json.dumps(payload).encode("utf-8")
    request = urllib.request.Request(
        base + path,
        data=data,
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    with urllib.request.urlopen(request) as response:
        return response.status, json.loads(response.read())


def test_save_writes_edits(server, make_file):
    path = make_file("a.csv", "Name,Qty\nWidget,12\n")
    _, book = get(server, "/api/open?path=" + urllib.parse.quote(path))
    book["sheets"][0]["rows"][0][1] = 99
    status, body = post(server, "/api/save", book)
    assert status == 200
    assert body["path"] == path
    _, reloaded = get(server, "/api/open?path=" + urllib.parse.quote(path))
    assert reloaded["sheets"][0]["rows"] == [["Widget", 99]]


def test_save_as_writes_elsewhere(server, make_file, tmp_path):
    path = make_file("a.csv", "Name\nWidget\n")
    _, book = get(server, "/api/open?path=" + urllib.parse.quote(path))
    target = str(tmp_path / "copy.csv")
    book["save_as"] = target
    status, body = post(server, "/api/save", book)
    assert status == 200
    assert body["path"] == target


def test_save_malformed_json_returns_400(server):
    request = urllib.request.Request(
        server + "/api/save",
        data=b"{not json",
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    with pytest.raises(urllib.error.HTTPError) as excinfo:
        urllib.request.urlopen(request)
    assert excinfo.value.code == 400


def test_save_non_workbook_body_returns_400(server):
    request = urllib.request.Request(
        server + "/api/save",
        data=b'{"hello": 1}',
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    with pytest.raises(urllib.error.HTTPError) as excinfo:
        urllib.request.urlopen(request)
    assert excinfo.value.code == 400


def test_post_to_unknown_route_returns_404(server):
    request = urllib.request.Request(server + "/api/nope", data=b"{}", method="POST")
    with pytest.raises(urllib.error.HTTPError) as excinfo:
        urllib.request.urlopen(request)
    assert excinfo.value.code == 404
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `pytest tests/test_server.py -v`
Expected: the five new tests FAIL with HTTP 501 or 404 — `/api/save` does not exist yet.

- [ ] **Step 3: Write the implementation**

Add to the imports in `sheetview/server.py`:

```python
from sheetview.writers import WriteError, write_workbook
```

Replace `_STATUS_FOR_CODE` with:

```python
_STATUS_FOR_CODE = {
    "not_found": 404,
    "unsupported_format": 415,
    "locked": 423,
    "decode_failed": 422,
    "parse_failed": 422,
    "read_only": 409,
    "multi_sheet_csv": 409,
    "write_failed": 500,
}
```

Add this method to `Handler`:

```python
    def do_POST(self):
        if urllib.parse.urlparse(self.path).path != "/api/save":
            return self._not_found()
        length = int(self.headers.get("Content-Length") or 0)
        try:
            payload = json.loads(self.rfile.read(length))
        except (ValueError, UnicodeDecodeError):
            return self._send_json(
                400,
                {"error": {"code": "bad_request", "message": "Body is not valid JSON"}},
            )
        if not isinstance(payload, dict) or "sheets" not in payload:
            return self._send_json(
                400,
                {"error": {"code": "bad_request", "message": "Body is not a workbook"}},
            )
        try:
            written = write_workbook(payload, payload.get("save_as"))
        except WriteError as err:
            status = _STATUS_FOR_CODE.get(err.code, 500)
            return self._send_json(
                status, {"error": {"code": err.code, "message": err.message}}
            )
        self._send_json(200, {"path": written})
```

- [ ] **Step 4: Run tests to verify they pass**

Run: `pytest -v`
Expected: all tests pass.

- [ ] **Step 5: Commit**

```bash
git add sheetview/server.py tests/test_server.py
git commit -m "feat: add save endpoint"
```

---

### Task 15: Editable cells in the UI

**Files:**
- Modify: `sheetview/static/grid.js`
- Modify: `sheetview/static/app.js`
- Modify: `sheetview/static/index.html`
- Modify: `sheetview/static/style.css`
- Modify: `sheetview/static/print.css`
- Modify: `tests/test_grid.mjs` (append)

**Interfaces:**
- Consumes: `POST /api/save` from Task 14.
- Produces:
  - `coerceInput(text: string, previous) -> string | number | null` exported from `grid.js`.
  - `renderRows(tbody, sheet, view, onEdit)` — a fourth optional parameter. When supplied, cells become editable and `onEdit(sourceRowIndex, columnIndex, value)` fires on commit.

Sorting and filtering mean the visible row order is not the stored order, so each `<tr>` carries the index of its row within `sheet.rows`. `visibleRows` returns references into `sheet.rows` (verified by a test in Task 8), so `indexOf` recovers the true index.

- [ ] **Step 1: Write the failing tests**

Add `coerceInput` to the existing import at the top of `tests/test_grid.mjs` — do not add a second import from the same module — then append:

```js
test("coerceInput keeps numbers numeric when they still parse", () => {
  assert.equal(coerceInput("42", 12), 42);
  assert.equal(coerceInput("3.5", 12), 3.5);
});

test("coerceInput falls back to text when a number no longer parses", () => {
  assert.equal(coerceInput("n/a", 12), "n/a");
});

test("coerceInput leaves text as text even when numeric-looking", () => {
  assert.equal(coerceInput("007", "abc"), "007");
});

test("coerceInput turns blanks into null", () => {
  assert.equal(coerceInput("   ", 12), null);
  assert.equal(coerceInput("", "abc"), null);
});

test("coerceInput trims surrounding whitespace", () => {
  assert.equal(coerceInput("  hi  ", "abc"), "hi");
});
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `node --test tests/test_grid.mjs`
Expected: FAIL — `coerceInput` is not exported.

- [ ] **Step 3: Add `coerceInput` to `grid.js`**

```js
export function coerceInput(text, previous) {
  const trimmed = text.trim();
  if (!trimmed) return null;
  if (typeof previous === "number") {
    const parsed = Number(trimmed);
    return Number.isFinite(parsed) ? parsed : trimmed;
  }
  return trimmed;
}
```

- [ ] **Step 4: Make cells editable in `grid.js`**

Replace `renderRows` with:

```js
export function renderRows(tbody, sheet, view, onEdit) {
  const columns = visibleColumns(view);
  const fragment = document.createDocumentFragment();
  for (const row of visibleRows(sheet, view)) {
    const sourceIndex = sheet.rows.indexOf(row);
    const tr = document.createElement("tr");
    tr.dataset.row = String(sourceIndex);
    for (const index of columns) {
      const td = document.createElement("td");
      const value = row[index];
      if (typeof value === "number") td.className = "numeric";
      td.textContent = value === null || value === undefined ? "" : String(value);
      if (onEdit) {
        td.contentEditable = "true";
        td.addEventListener("blur", () => {
          const next = coerceInput(td.textContent, row[index]);
          if (next !== row[index]) onEdit(sourceIndex, index, next);
        });
        td.addEventListener("keydown", (event) => {
          if (event.key === "Enter") {
            event.preventDefault();
            td.blur();
          }
          if (event.key === "Escape") {
            td.textContent = value === null || value === undefined ? "" : String(value);
            td.blur();
          }
        });
      }
      tr.appendChild(td);
    }
    fragment.appendChild(tr);
  }
  tbody.replaceChildren(fragment);
}
```

And change the last line of `renderGrid` to pass the handler through:

```js
  renderRows(tbody, sheet, view, handlers.onEdit);
```

- [ ] **Step 5: Add the Save button to `index.html`**

Inside `#actions`, before the Columns button:

```html
      <button id="save" type="button" disabled>Save</button>
```

- [ ] **Step 6: Wire saving in `app.js`**

Add `save: document.getElementById("save"),` to the `elements` object, add `dirty: false,` to `state`, then add:

```js
handlers.onEdit = (rowIndex, columnIndex, value) => {
  currentSheet().rows[rowIndex][columnIndex] = value;
  state.dirty = true;
  elements.save.disabled = false;
  elements.save.textContent = "Save *";
};

elements.save.addEventListener("click", async () => {
  elements.save.disabled = true;
  elements.save.textContent = "Saving\u2026";
  const body = { ...state.workbook };
  if (!state.workbook.writable) {
    body.save_as = state.workbook.path.replace(/\.xls$/i, ".xlsx");
  }
  let response;
  try {
    response = await fetch("/api/save", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(body),
    });
  } catch (error) {
    showError("Could not reach the SheetView server.");
    elements.save.disabled = false;
    elements.save.textContent = "Save *";
    return;
  }
  const payload = await response.json();
  if (!response.ok) {
    showError(payload.error ? payload.error.message : "Could not save.");
    elements.save.disabled = false;
    elements.save.textContent = "Save *";
    return;
  }
  state.dirty = false;
  state.workbook.path = payload.path;
  elements.save.textContent = "Saved";
  elements.banner.hidden = true;
});

window.addEventListener("beforeunload", (event) => {
  if (state.dirty) event.preventDefault();
});
```

In `open()`, alongside the other state assignments, reset the dirty flag and the button:

```js
  state.dirty = false;
  elements.save.disabled = true;
  elements.save.textContent = "Save";
```

And in `handlers.onFilter`, pass the edit handler through so filtered rows stay editable:

```js
    if (tbody) renderRows(tbody, currentSheet(), currentView(), handlers.onEdit);
```

- [ ] **Step 7: Style edited cells**

Add to `style.css`:

```css
td[contenteditable="true"]:focus {
  outline: 2px solid var(--accent);
  outline-offset: -2px;
  background: #fffbe6;
}
```

Add to `print.css` so the editing affordance never prints:

```css
td[contenteditable="true"] {
  outline: none !important;
  background: transparent !important;
}
```

- [ ] **Step 8: Run tests to verify they pass**

Run: `node --test tests/test_grid.mjs`
Expected: 15 passing.

Run: `pytest`
Expected: all passing.

- [ ] **Step 9: Verify editing by hand**

- Open `C:/tmp/demo.csv`, change a `Qty` cell to `99`, press Enter. The Save button enables and reads `Save *`.
- Click Save, confirm it reads `Saved`, reload the page, confirm the value persisted.
- Sort by `Item`, edit a cell in a re-ordered row, save, and confirm the edit landed on the right record — not on whichever row happened to be in that screen position.
- Press Escape mid-edit and confirm the cell reverts.
- Edit a cell, then try to close the tab, and confirm the browser warns about unsaved changes.
- Open a legacy `.xls`, edit a cell, save, and confirm a sibling `.xlsx` was written and the original `.xls` is untouched.

- [ ] **Step 10: Update the README**

Add to the bullet list under **Use**:

```markdown
- Click any cell to edit it. **Save** writes back to the original file —
  there is no autosave. Legacy `.xls` files save as `.xlsx` alongside the
  original.
```

- [ ] **Step 11: Commit**

```bash
git add sheetview/static tests/test_grid.mjs README.md
git commit -m "feat: add editable cells and save"
```

---

## Notes for the executor

- **Never run `register-file-types.ps1` for real without asking the user.** It changes which program owns their spreadsheet files. `-WhatIf` is safe to run freely.
- **Never write to a file the user did not ask you to write to.** Tests use `tmp_path`; manual checks use scratch files under `C:/tmp/`.
- When a manual browser check fails, fix the frontend. Do not work around it in the server or the readers.
- Port 8731 is fixed. If something else already holds it, that is worth reporting, not silently working around.
- Phase 1 (Tasks 1-12) must be verified working before Phase 2 (Tasks 13-15) begins.
