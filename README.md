# SheetView

A fast local viewer for CSV, XLSX and legacy XLS files, with PDF export.
Double-click a spreadsheet and it opens in your browser.

## Install

```bash
pip install -r requirements.txt
```

Build the launcher exe and register the file types — per-user, no admin
rights, reversible:

```powershell
powershell -ExecutionPolicy Bypass -File sheetview/register-file-types.ps1 -SetDefault
```

That builds `SheetView.exe` on first run if it is missing (a ~6 KB shim
compiled by the C# compiler that ships with Windows — no SDK needed) and
registers it. Windows needs a real application to associate files with:
pointing an association straight at `pythonw.exe` shows up in Explorer as
"Python", and picking it there would run Python without the launcher.

`-SetDefault` makes SheetView the handler for double-clicks. Without it the
script only adds SheetView to the "Open with" list, which is enough *only* if
another program already owns the extension and you want to promote SheetView
from Explorer — if nothing owns it, being listed changes nothing and Windows
keeps asking which app to use.

Add `-WhatIf` to see exactly which registry keys it writes without writing
them. It only touches `HKCU:\Software\Classes`.

The script never writes `UserChoice`. That key is hash-protected by Windows,
and writing it directly is what gets flagged as association hijacking. So if
you have already picked a default for an extension through Explorer, that
choice wins and the script says so — change it from Explorer instead:
right-click a file → Open with → Choose another app → SheetView → Always use
this app.

To undo everything, run the same script with `-Unregister`. It releases only
the extensions still pointing at SheetView.

Explorer caches associations. If a double-click still prompts, sign out and
back in.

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
- Click any cell to edit it. **Enter** commits, **Escape** reverts. **Save**
  (or Ctrl+S) writes back to the original file — there is no autosave, and
  nothing is written until you ask.
- **Export PDF** prints exactly what you see — current filters, current
  columns — through your browser's Save as PDF. Header rows repeat on every
  page, and wide sheets switch to landscape automatically.

Sort, filter and column state is kept per worksheet, so switching tabs and
coming back leaves your view as you had it.

## Supported formats

| Extension | Read | Write |
|---|---|---|
| `.csv`, `.tsv`, `.txt` | yes | yes |
| `.xlsx`, `.xlsm` | yes | yes |
| `.xls` (legacy) | yes | saves as `.xlsx` |

CSV delimiter and encoding are detected automatically — comma, semicolon, tab
or pipe, and UTF-8, UTF-8-with-BOM or Windows-1252.

Formulas display their last-calculated value. Cell colours, fonts, charts and
pivot tables are not rendered.

Saving a legacy `.xls` writes a `.xlsx` beside it and leaves the original
untouched — writing BIFF is not worth the dependency.

Writes go through a temp file in the same directory and are swapped into place,
so an interrupted save cannot leave you with a half-written spreadsheet. A CSV
is always written comma-delimited and UTF-8, whatever the source used.

## How it works

A small Python server runs on `127.0.0.1:8731` and serves a single page. The
launcher starts that server on first use and reuses it afterwards, so the
first open takes about a second and every one after that is instant.

The server does not stay resident forever. It stops itself after 10 minutes
with no activity, and the launcher starts it again the next time you open a
file — so the cost of having opened a spreadsheet an hour ago is zero.

An open tab counts as activity: the page sends a heartbeat every 60 seconds,
so reading one sheet for an hour will not pull the server out from under you.
Close the tab and the server exits about 10 minutes later.

If the server does go away while a tab is still open, that tab keeps working
— the whole workbook is already in browser memory, so sorting, filtering,
hiding columns and Export PDF all still run. Only reloading the page or
opening a different file needs the server back.

Tune or disable the timeout:

```bash
python -m sheetview.server --idle-timeout 1800   # 30 minutes
python -m sheetview.server --idle-timeout 0      # never stop
```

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
