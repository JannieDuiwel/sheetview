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

Add `-WhatIf` first if you want to see exactly which registry keys it writes.
It only touches `HKCU:\Software\Classes`, and only adds SheetView to the
"Open with" list — Excel stays installed and stays your default until you say
otherwise. To make SheetView the default: right-click a spreadsheet → Open
with → Choose another app → SheetView → Always use this app. To undo
everything, run the same script with `-Unregister`.

## Use

Double-click a `.csv`, `.xlsx` or `.xls` file. Or open one directly:

```bash
python sheetview/launcher.pyw path/to/file.xlsx
```

- Switch worksheets with the tabs above the grid.
- Click a column header to sort: ascending → descending → unsorted. Sorting is
  type-aware, so `3` comes before `12`.
- Type in the filter row to narrow rows. Filters combine across columns.
- **Columns** toggles which columns show. Drag a header's right edge to resize.
- **Export PDF** prints exactly what you see — current filters, current
  columns — through your browser's Save as PDF. Header rows repeat on every
  page, and wide sheets switch to landscape automatically.

Sort, filter and column state is kept per worksheet, so switching tabs and
coming back leaves your view as you had it.

## Supported formats

| Extension | Read | Write |
|---|---|---|
| `.csv`, `.tsv`, `.txt` | yes | planned |
| `.xlsx`, `.xlsm` | yes | planned |
| `.xls` (legacy) | yes | no |

CSV delimiter and encoding are detected automatically — comma, semicolon, tab
or pipe, and UTF-8, UTF-8-with-BOM or Windows-1252.

Formulas display their last-calculated value. Cell colours, fonts, charts and
pivot tables are not rendered.

Editing is not in this version. The viewer never writes to your files.

## How it works

A small Python server runs on `127.0.0.1:8731` and serves a single page. The
launcher starts that server on first use and reuses it afterwards, so the
first open takes about a second and every one after that is instant.

Parsing happens in Python — `openpyxl` for `.xlsx`, `xlrd` for legacy `.xls`,
the standard library for delimited text — and each format is normalized into
the same shape before it reaches the browser.

## Development

```bash
pytest                          # Python tests
node --test tests/test_grid.mjs # frontend logic tests
python -m sheetview.server      # run the server in the foreground
```

The server binds `127.0.0.1` only. The frontend has no build step —
`sheetview/static/*.js` load directly as ES modules, so editing a file and
reloading the page is the whole edit loop.

Test fixtures are generated at test time rather than checked in, so there are
no binary spreadsheets in the repo. `xlwt` is a test-only dependency: `xlrd`
reads legacy `.xls` but cannot write one, and the legacy path needs real
fixtures.

Design and plan documents live in `docs/superpowers/`.
