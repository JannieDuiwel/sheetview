# SheetView — design

Date: 2026-08-25
Status: approved, pending implementation plan

## Purpose

A local viewer for CSV, XLSX and legacy XLS files that opens when you
double-click a file in Windows Explorer, and exports what you see to PDF.
Simple and fast at the core, with seams that let it grow.

## Constraints

- Runs as a local web app in the default browser. Not a packaged desktop app.
- Double-clicking a `.csv`, `.xlsx` or `.xls` file opens it in that viewer.
- Typical files are under ~10,000 rows.
- PDF output is print-what-you-see: the on-screen grid, with the filters,
  hidden columns and column widths currently applied.
- No build step for the frontend. No framework.

## Architecture

A Python HTTP server bound to `127.0.0.1` serves a single-page frontend and
a small JSON API. The server exists for three reasons a static page cannot
cover: it receives the file path from the Windows shell, it reads formats
the browser handles poorly (legacy BIFF `.xls`), and it writes edits back to
disk.

```
sheetview/
  server.py       # HTTP routes
  readers.py      # csv / xlsx / xls -> workbook dict
  writers.py      # workbook dict -> csv / xlsx
  launcher.pyw    # double-click entry point
  static/
    index.html
    app.js        # state, API calls, toolbar
    grid.js       # table rendering, sort, filter, column ops
    style.css
    print.css
  register-file-types.ps1
  tests/
    fixtures/
    test_readers.py
    test_writers.py
```

### Workbook shape

Every reader returns the same structure, and every writer consumes it:

```python
{
  "path": "C:/…/report.xlsx",
  "format": "xlsx",              # csv | xlsx | xls
  "writable": True,              # False for xls
  "sheets": [
    {"name": "Sheet1",
     "headers": ["Date", "Item", "Qty"],
     "rows": [["2026-01-04", "Widget", 12], …]}
  ]
}
```

Values are JSON-native: numbers stay numbers, dates become ISO strings,
blanks become `null`. Adding a new input format means adding one function to
`readers.py` and one extension mapping. Nothing else changes.

### API

| Route | Method | Purpose |
|---|---|---|
| `/` | GET | Serve the page. `?file=<abs path>` preloads a workbook. |
| `/health` | GET | Liveness probe for the launcher. |
| `/api/open` | GET | `?path=…` → workbook JSON, or a structured error. |
| `/api/save` | POST | Workbook JSON → written to disk. Phase 2. |

Errors return `{"error": {"code": …, "message": …}}` with codes for
`not_found`, `unsupported_format`, `locked` (open in Excel),
`decode_failed` and `parse_failed`. The page renders these as a banner.

## Double-click flow

`register-file-types.ps1` writes `HKCU\Software\Classes` entries associating
`.csv`, `.xls` and `.xlsx` with `launcher.pyw "%1"`. The script is provided
but not run automatically — changing which app owns a spreadsheet extension
is the user's decision, and Excel may still be wanted as the default for
some of them. The script prints what it will change and supports an
`-Unregister` switch to restore.

The launcher:

1. `GET http://127.0.0.1:8731/health` with a short timeout.
2. If it fails, spawn `server.py` detached and poll health until ready
   (bounded retry, then show an error dialog).
3. Open the default browser at `/?file=<urlencoded absolute path>`.

Because the server persists, the first open costs the server start and every
later one is a browser tab.

## Frontend

Vanilla ES modules, loaded directly. State is one in-memory workbook object
plus a per-sheet view state (sort column and direction, filter strings,
hidden columns, column widths).

- Sheet tabs across the top of the grid.
- Header row is sticky; clicking a header cycles ascending → descending →
  unsorted. Sorting is stable and type-aware (numbers, ISO dates, text).
- A filter row beneath the headers does case-insensitive substring matching
  per column; filters combine with AND.
- A column menu toggles visibility; drag handles on header borders resize.
- All of the above are pure view state — the underlying rows are never
  mutated by viewing.

At 10k rows a plain `<table>` renders acceptably, so there is no
virtualization. All row output funnels through a single `renderRows()`
function, which is the seam where a virtual scroller drops in later if
file sizes grow.

## PDF export

An "Export PDF" button calls `window.print()`. `print.css` hides the
toolbar and tabs, omits hidden columns, marks the header row to repeat
across pages via `thead`, and selects landscape orientation when the visible
column count exceeds a threshold. The user saves via the OS print dialog's
"Save as PDF".

This is deliberately dependency-free. If unattended or scripted export is
wanted later, the same page and the same `print.css` can be driven through
headless Chrome without restyling.

## Editing (phase 2)

Cells become `contenteditable`. Edits write into the in-memory model and
mark the workbook dirty; a Save button posts to `/api/save`. There is no
autosave — the tool must never silently rewrite a spreadsheet.

Legacy `.xls` is read-only: writing BIFF is not worth the dependency. Saving
an `.xls` offers "save as .xlsx" alongside the original.

Type coercion on save is conservative: a cell that parsed as a number and
still parses as a number is written as a number; anything else is written as
text.

## Testing

`pytest` covers `readers.py` and `writers.py` against a fixture corpus:

- UTF-8-with-BOM CSV
- semicolon-delimited CSV
- multi-sheet XLSX with merged cells and date-typed columns
- legacy XLS
- empty file
- a file with duplicate and blank header names

Writers are tested by round-trip: read, write, read again, compare.

The UI is verified by driving the running app in a browser — load each
fixture, sort, filter, hide a column, print to PDF.

## Phasing

**Phase 1 (v1):** server, readers, launcher, registration script, grid with
sheet tabs, sort, filter, column show/hide and resize, PDF export.

**Phase 2:** cell editing and the save path.

## Out of scope

Formulas, charts, cell styling, pivot tables, multi-file comparison, any
network or cloud storage.
