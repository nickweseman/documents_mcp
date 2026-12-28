"""Excel reading (openpyxl) and editing (a private Excel working on a copy)."""

from __future__ import annotations

import io
import json
import re
import shutil
import subprocess
import sys
import uuid
import zipfile
from datetime import date, datetime, time
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter, range_boundaries

from .store import DocError

MAX_CELLS = 5000
CELL = re.compile(r"[A-Za-z]{1,3}[1-9]\d{0,6}$")
# Formulas that reach outside the workbook. Text in a document must not be able to get one written.
UNSAFE = re.compile(r"\b(WEBSERVICE|RTD|CALL|REGISTER|DDE|HYPERLINK|IMAGE|IMPORTTEXT|IMPORTCSV|STOCKHISTORY|PY)"
                    r"\s*\(|[\[|]|\\\\", re.I)
PROJECT = Path(__file__).resolve().parent.parent


def _load(data: bytes, formulas: bool = False):
    try:
        return openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=not formulas)
    except (zipfile.BadZipFile, KeyError, ValueError, OSError) as exc:
        raise DocError("This workbook could not be read: it is damaged or password-protected.") from exc


def _plain(value):
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d") if value.time() == time() else value.strftime("%Y-%m-%d %H:%M")
    if isinstance(value, (date, time)):
        return value.isoformat()
    return value if isinstance(value, (str, int, float, bool)) or value is None else str(value)


def plain(data: bytes) -> str:
    book = _load(data)
    try:
        out: list[str] = []
        for ws in book.worksheets:
            out.append(ws.title)
            for row in ws.iter_rows(values_only=True, max_row=min(ws.max_row or 5000, 5000)):
                out.extend(v for v in row if isinstance(v, str))
        return "\n".join(out)
    finally:
        book.close()


def read(data: bytes, sheet: str | None, cells: str | None, search: str | None, formulas: bool) -> dict:
    book = _load(data, formulas)
    try:
        sheets = [{"name": ws.title, "size": ws.calculate_dimension(force=True) if ws.max_row else "unknown",
                   **({"hidden": True} if ws.sheet_state != "visible" else {})} for ws in book.worksheets]
        if sheet is None:
            if len(sheets) > 1:
                return {"sheets": sheets, "next": "Call again with one of these sheet names."}
            sheet = sheets[0]["name"]
        ws = next((w for w in book.worksheets if w.title.lower() == sheet.lower()), None)
        if ws is None:
            raise DocError(f"There is no sheet named {sheet!r}. Sheets: " + ", ".join(s["name"] for s in sheets))
        if cells:
            try:
                c1, r1, c2, r2 = range_boundaries(cells.upper())
            except (ValueError, TypeError) as exc:
                raise DocError("Give the range like A1:F40.") from exc
            if None in (c1, r1, c2, r2):
                raise DocError("Give a range with row numbers, like A1:F40.")
        else:
            c1, r1, c2, r2 = 1, 1, min(ws.max_column or 30, 30), None
        rows, count, more, want = [], 0, False, (search or "").lower()
        for n, row in enumerate(ws.iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2, values_only=True), r1):
            filled = {get_column_letter(c1 + i): _plain(v) for i, v in enumerate(row) if v is not None}
            if not filled or (want and not any(want in str(v).lower() for v in filled.values())):
                continue
            count += len(filled)
            if count > MAX_CELLS or len(rows) >= (50 if want else 200):
                more = True
                break
            rows.append({"row": n, "cells": filled})
        result = {"sheet": ws.title, "rows": rows}
        if more:
            result["more"] = f"Stopped after row {rows[-1]['row'] if rows else r1}. Ask for a later range to continue."
        if not cells and (ws.max_column or 0) > 30:
            result["columns"] = "Only the first 30 columns are shown. Give a range to see others."
        return result
    finally:
        book.close()


def check_value(value) -> None:
    if isinstance(value, str) and value.startswith("=") and UNSAFE.search(value):
        raise DocError("That formula reaches outside the workbook, which this server does not write.")
    if isinstance(value, str) and len(value) > 32000:
        raise DocError("That text is too long for one cell.")


def _kill_excel(pid_file: Path) -> None:
    """Stop only the hidden Excel that our own worker started."""
    if pid_file.is_file():
        subprocess.run(["taskkill", "/F", "/PID", pid_file.read_text().strip(), "/FI", "IMAGENAME eq EXCEL.EXE"],
                       stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)


def run_job(data: bytes, ext: str, work: Path, job: dict, timeout: int = 90) -> tuple[bytes, dict]:
    """Edit a copy of the workbook in Excel and return the new content and what changed."""
    if not zipfile.is_zipfile(io.BytesIO(data)):
        raise DocError("This workbook could not be opened: it is damaged or password-protected.")
    folder = work / uuid.uuid4().hex
    folder.mkdir(parents=True)
    file, spec, result, pid = (folder / n for n in (f"book{ext}", "job.json", "result.json", "pid"))
    try:
        file.write_bytes(data)
        spec.write_text(json.dumps({**job, "file": str(file), "result": str(result), "pid": str(pid)}),
                        encoding="utf-8")
        try:
            # stdin/stdout belong to the MCP connection, so the worker must not inherit them.
            subprocess.run([sys.executable, "-m", "documents_mcp.excel_worker", str(spec)], cwd=PROJECT,
                           stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                           timeout=timeout, creationflags=subprocess.CREATE_NO_WINDOW)
        except subprocess.TimeoutExpired as exc:
            _kill_excel(pid)
            raise DocError("Excel did not respond in time. The user's file was not changed.") from exc
        if not result.is_file():
            _kill_excel(pid)
            raise DocError("Excel could not complete the edit. The user's file was not changed.")
        out = json.loads(result.read_text(encoding="utf-8"))
        if not out["ok"]:
            raise DocError(out["error"])
        after = file.read_bytes()
        _load(after).close()  # must read back before it may replace the user's file
        return after, out["result"]
    finally:
        shutil.rmtree(folder, ignore_errors=True)


def create_excel(sheet: str, rows: list[list]) -> bytes:
    book = openpyxl.Workbook()
    ws = book.active
    try:
        ws.title = sheet
    except ValueError as exc:
        raise DocError("That sheet name is not allowed in Excel.") from exc
    for row in rows:
        for value in row:
            check_value(value)
        ws.append(row)
    out = io.BytesIO()
    book.save(out)
    return out.getvalue()
