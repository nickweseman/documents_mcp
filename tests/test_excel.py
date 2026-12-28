import asyncio
import sys

import openpyxl
import pytest
from mcp.server.mcpserver.exceptions import ToolError
from openpyxl.styles import Font
from openpyxl.worksheet.table import Table

from documents_mcp import excel

REF = "Lists/log.xlsx"


@pytest.fixture
def book(env):
    path = env.root / "log.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Log"
    ws.append(["Date", "Item", "Cost", "Double"])
    ws["A1"].font = Font(bold=True)
    ws.append(["2031-01-02", "Oil", 40, "=C2*2"])
    ws["C2"].number_format = "$0.00"
    t = wb.create_sheet("Tbl")
    t.append(["Name", "Qty"])
    t.append(["Nails", 5])
    t.add_table(Table(displayName="Parts", ref="A1:B2"))
    t["A6"] = "note below the table"
    wb.save(path)
    return path


def test_read(env, book):
    assert [s["name"] for s in env.call("read_workbook", path=REF)["sheets"]] == ["Log", "Tbl"]
    r = env.call("read_workbook", path=REF, sheet="log", search="oil", formulas=True)
    assert r["rows"] == [{"row": 2, "cells": {"A": "2031-01-02", "B": "Oil", "C": 40, "D": "=C2*2"}}]


def test_write_cells_and_undo(env, book):
    before = book.read_bytes()
    v = env.call("read_workbook", path=REF)["version"]
    out = env.call("write_cells", path=REF, version=v, sheet="Log", cells=[
        {"cell": "C2", "value": 50}, {"cell": "B3", "value": "007"}, {"cell": "B4", "value": "1-2"},
        {"cell": "A3", "value": "2031-02-03"}])
    assert out["changes"][0] == {"cell": "C2", "before": "$40.00", "after": "$50.00"}
    ws = openpyxl.load_workbook(book, data_only=True)["Log"]
    assert (ws["C2"].value, ws["D2"].value, ws["B3"].value, ws["B4"].value) == (50, 100, "007", "1-2")
    assert ws["A3"].value.year == 2031
    env.call("undo_last_change", path=REF)
    assert book.read_bytes() == before


def test_formula_needs_permission_and_bad_input_changes_nothing(env, book):
    before = book.read_bytes()
    v = env.call("read_workbook", path=REF)["version"]
    with pytest.raises(ToolError, match="holds the formula"):
        env.call("write_cells", path=REF, version=v, sheet="Log",
                 cells=[{"cell": "C2", "value": 1}, {"cell": "D2", "value": 1}])
    with pytest.raises(ToolError, match="outside the workbook"):
        env.call("write_cells", path=REF, version=v, sheet="Log",
                 cells=[{"cell": "C2", "value": '=WEBSERVICE("http://x")'}])
    with pytest.raises(ToolError, match="not a single cell"):
        env.call("write_cells", path=REF, version=v, sheet="Log", cells=[{"cell": "A1:B2", "value": 1}])
    assert book.read_bytes() == before


def test_append_row_by_header_copies_format(env, book):
    out = env.call("append_row", path=REF, sheet="Log", values={"item": "Tires", "Cost": 300})
    assert out["row"] == 3
    ws = openpyxl.load_workbook(book)["Log"]
    assert (ws["B3"].value, ws["C3"].value, ws["D3"].value) == ("Tires", 300, None)
    assert ws["C3"].number_format == ws["C2"].number_format


def test_append_row_extends_a_table(env, book):
    out = env.call("append_row", path=REF, sheet="Tbl", values=["Screws", 9])
    assert out["row"] == 3
    ws = openpyxl.load_workbook(book)["Tbl"]
    assert ws.tables["Parts"].ref == "A1:B3" and ws["A3"].value == "Screws"
    assert "note below the table" in [c.value for c in ws["A"]]


def test_password_protected_file_fails_fast(env, book):
    import win32com.client
    xl = win32com.client.DispatchEx("Excel.Application")
    try:
        xl.DisplayAlerts = False
        wb = xl.Workbooks.Open(str(book))
        wb.SaveAs(str(env.root / "locked.xlsx"), 51, "pw")  # needed to open
        wb.SaveAs(str(env.root / "guarded.xlsx"), 51, "", "pw")  # needed to change
        wb.Close(False)
    finally:
        xl.Quit()
        wb = xl = None  # let go of Excel before it exits
    for name in ("locked", "guarded"):
        file = env.root / f"{name}.xlsx"
        before = file.read_bytes()
        with pytest.raises(ToolError, match="(?i)password"):
            env.call("append_row", path=f"Lists/{name}.xlsx", sheet="Log", values=[1])
        assert file.read_bytes() == before
    with pytest.raises(ToolError, match="password"):
        env.call("read_workbook", path="Lists/locked.xlsx")


def test_hung_excel_leaves_the_file_alone(env, book):
    with pytest.raises(ToolError, match="did not respond"):
        excel.run_job(book.read_bytes(), ".xlsx", env.data / "work", {"action": "append_row", "sheet": "Log",
                                                                      "values": [1], "header_row": 1}, timeout=0.01)


def test_create_excel(env):
    env.call("create_document", path="Lists/new.xlsx", rows=[["A", "B"], [1, 2]], sheet="S")
    assert openpyxl.load_workbook(env.root / "new.xlsx")["S"]["B2"].value == 2


def test_real_client_over_stdio(env, book):
    """The whole path a client uses, including an Excel edit while the MCP connection is open."""
    from mcp import ClientSession, StdioServerParameters
    from mcp.client.stdio import stdio_client

    async def go():
        params = StdioServerParameters(command=sys.executable, args=["-m", "documents_mcp.server"],
                                       env={"DOCUMENTS_MCP_DATA": str(env.data), "PYTHONPATH": "."})
        async with stdio_client(params) as (r, w), ClientSession(r, w) as session:
            await session.initialize()
            assert len((await session.list_tools()).tools) == 9
            ok = await session.call_tool("append_row", {"path": REF, "sheet": "Log", "values": {"Item": "Wipers"}})
            bad = await session.call_tool("read_document", {"path": "Lists/../x.docx"})
            return ok, bad

    ok, bad = asyncio.run(go())
    assert not ok.is_error and "Wipers" in ok.content[0].text
    assert bad.is_error and "outside the allowed folders" in bad.content[0].text
