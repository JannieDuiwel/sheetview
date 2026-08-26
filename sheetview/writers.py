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
    """Write through a temp file in the same directory, then swap it in.

    A failure anywhere leaves the original file exactly as it was. The temp
    file shares the directory so the final step is a rename within one volume,
    which is what makes it atomic.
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
    except Exception as exc:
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
            # Excel refuses sheet names longer than 31 characters.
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

    # Writing BIFF is not worth the dependency, so legacy files convert instead.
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
