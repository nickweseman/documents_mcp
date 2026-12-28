"""Edits a working copy of a workbook in a private, hidden Excel. Run as a separate process.

Usage: python -m documents_mcp.excel_worker <job.json>. The result is written to the job's `result` path.
The user's own file is never opened here: `excel.py` gives this process a copy.
"""

from __future__ import annotations

import json
import re
import sys
from pathlib import Path

import pythoncom
import win32com.client
import win32process

ISO_DATE = re.compile(r"\d{4}-\d{2}-\d{2}( \d{2}:\d{2}(:\d{2})?)?$")
XL_FORMULAS, XL_PART, XL_BY_ROWS, XL_BY_COLUMNS, XL_PREVIOUS = -4123, 2, 1, 2, 2


class JobError(Exception):
    pass


def shown(cell):
    return cell.Formula if cell.HasFormula else cell.Text if cell.Value is not None else None


def put(cell, value) -> None:
    if value is None:
        cell.ClearContents()
    elif isinstance(value, str) and value.startswith("="):
        cell.Formula = value
    elif isinstance(value, str) and not ISO_DATE.match(value):
        cell.Value = value
        if value and not isinstance(cell.Value, str):
            cell.Value = "'" + value  # keep text such as "007" or "1-2" as text
    else:
        cell.Value = value  # numbers, true/false, and ISO dates, which Excel reads as dates


def sheet_of(book, name):
    for ws in book.Worksheets:
        if ws.Name.lower() == name.lower():
            if ws.ProtectContents:
                raise JobError(f"Sheet {ws.Name!r} is protected. Ask the user to unprotect it in Excel.")
            return ws
    raise JobError(f"There is no sheet named {name!r}. Sheets: " + ", ".join(w.Name for w in book.Worksheets))


def last_cell(ws, order):
    return ws.Cells.Find("*", ws.Cells(1, 1), XL_FORMULAS, XL_PART, order, XL_PREVIOUS)


def write_cells(ws, job) -> dict:
    changes = []
    for item in job["cells"]:
        cell = ws.Range(item["cell"])
        if cell.MergeCells and cell.Address != cell.MergeArea.Cells(1, 1).Address:
            raise JobError(f"{item['cell']} is inside a merged cell. Use its top-left cell.")
        if cell.HasArray:
            raise JobError(f"{item['cell']} is part of an array formula.")
        value = item["value"]
        is_formula = isinstance(value, str) and value.startswith("=")
        if cell.HasFormula and not is_formula and not job["replace_formulas"]:
            raise JobError(f"{item['cell']} holds the formula {cell.Formula}. Ask the user before replacing it "
                           "(replace_formulas).")
        before = shown(cell)
        put(cell, value)
        changes.append({"cell": item["cell"].upper(), "before": before, "after": shown(cell)})
    return {"sheet": ws.Name, "changes": changes}


def append_row(ws, job) -> dict:
    last = last_cell(ws, XL_BY_ROWS)
    table = None
    if job.get("table"):
        table = next((t for t in ws.ListObjects if t.Name.lower() == job["table"].lower()), None)
        if table is None:
            raise JobError("There is no table with that name on the sheet. Tables: "
                           + (", ".join(t.Name for t in ws.ListObjects) or "none"))
    elif ws.ListObjects.Count == 1:
        table = ws.ListObjects(1)
    elif ws.ListObjects.Count > 1:
        raise JobError("This sheet has several tables, so say which one with `table`: "
                       + ", ".join(t.Name for t in ws.ListObjects))
    if table is not None:
        left, width = table.Range.Column, table.ListColumns.Count
        header_row = table.HeaderRowRange.Row if table.ShowHeaders else None
    else:
        left = 1
        width = last_cell(ws, XL_BY_COLUMNS).Column if last is not None else 1
        header_row = job["header_row"]

    values = job["values"]
    if isinstance(values, dict):
        if not header_row:
            raise JobError("There is no header row, so give the values as a list.")
        names = {}
        for c in range(left, left + width):
            key = str(ws.Cells(header_row, c).Text).strip().lower()
            if key:
                names.setdefault(key, []).append(c)
        targets = {}
        for key, value in values.items():
            found = names.get(key.strip().lower(), [])
            if len(found) != 1:
                raise JobError(f"Header {key!r} was found {len(found)} times in row {header_row}. Headers: "
                               + ", ".join(names))
            targets[found[0]] = value
    else:
        if table is not None and len(values) > width:
            raise JobError(f"The table has {width} columns but {len(values)} values were given.")
        targets = {left + i: v for i, v in enumerate(values) if v is not None}
    if not targets:
        raise JobError("No values were given.")

    if table is not None:
        row = table.ListRows.Add().Range.Row  # carries the table's formats and column formulas down
    else:
        above = last.Row if last is not None else 0
        row = above + 1
        if row > ws.Rows.Count:
            raise JobError("The sheet is full to its last row, so a row cannot be added.")
        if above > (header_row or 0):
            new = ws.Range(ws.Cells(row, 1), ws.Cells(row, width))
            ws.Range(ws.Cells(above, 1), ws.Cells(above, width)).Copy(new)  # direct copy: no clipboard
            new.ClearContents()
            new.ClearComments()
    changes = []
    for col, value in sorted(targets.items()):
        cell = ws.Cells(row, col)
        if cell.HasFormula:
            raise JobError(f"Column {cell.Address} is filled by a formula. Leave that value out.")
        put(cell, value)
        changes.append({"cell": cell.Address.replace("$", ""), "after": shown(cell)})
    return {"sheet": ws.Name, "row": row, "changes": changes}


def main() -> None:
    job = json.loads(Path(sys.argv[1]).read_text(encoding="utf-8"))
    pythoncom.CoInitialize()
    excel = book = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        Path(job["pid"]).write_text(str(win32process.GetWindowThreadProcessId(excel.Hwnd)[1]))
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False
        excel.AskToUpdateLinks = False
        excel.AutomationSecurity = 3  # macros stay in the file but never run
        # Positional on purpose: late-bound Excel silently ignores named arguments. In order: no link updates, not
        # read-only, format, then two wrong passwords (a protected file fails at once instead of showing a hidden
        # prompt), and ignore "read-only recommended".
        book = excel.Workbooks.Open(job["file"], 0, False, None, "-", "-", True)
        if book.ReadOnly:
            raise JobError("Excel could only open this workbook as read-only.")
        ws = sheet_of(book, job["sheet"])
        result = {"write_cells": write_cells, "append_row": append_row}[job["action"]](ws, job)
        book.Save()
        out = {"ok": True, "result": result}
    except JobError as exc:
        out = {"ok": False, "error": str(exc)}
    except pythoncom.com_error as exc:
        detail = exc.excepinfo[2] if exc.excepinfo and exc.excepinfo[2] else exc.strerror
        out = {"ok": False, "error": f"Excel reported: {detail}"}
    finally:
        try:
            if book is not None:
                book.Close(False)
        finally:
            if excel is not None:
                excel.Quit()
    Path(job["result"]).write_text(json.dumps(out, default=str), encoding="utf-8")


if __name__ == "__main__":
    main()
