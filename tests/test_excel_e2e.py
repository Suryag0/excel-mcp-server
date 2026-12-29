"""End-to-end tests for the Excel MCP server (excelize backend).

Run directly:

    python tests/test_excel_e2e.py

or through tests/run_all.py, which also runs the Go tests.

The tests start excel-mcp-server.exe as a child process, speak MCP over stdio,
and verify the P0 tools against a real .xlsx file. Excel is not required because
EXCEL_MCP_BACKEND=excelize is forced.
"""

from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import traceback
import zipfile
from pathlib import Path

from mcp_stdio_client import MCPClient, MCPError

REPO_ROOT = Path(__file__).resolve().parent.parent
SERVER_EXE = Path(
    os.environ.get("EXCEL_MCP_SERVER_EXE", str(REPO_ROOT / "excel-mcp-server.exe"))
).resolve()

EXPECTED_TOOLS = {
    "excel_describe_sheets",
    "excel_read_sheet",
    "excel_write_to_sheet",
    "excel_create_table",
    "excel_copy_sheet",
    "excel_format_range",
    "excel_create_workbook",
    "excel_read_cells",
    "excel_write_cells",
    "excel_fill_range",
    "excel_insert_rows_or_columns",
    "excel_delete_rows_or_columns",
    "excel_merge_cells",
    "excel_rename_sheet",
    "excel_delete_sheet",
    "excel_find_references",
    "excel_calculate",
    "excel_sort_range",
    "excel_auto_filter",
    "excel_conditional_format",
}


class Context:
    def __init__(self, client, workdir):
        self.client = client
        self.workdir = Path(workdir)
        self.checks = 0

    def require(self, condition, message):
        self.checks += 1
        if not condition:
            raise AssertionError(message)

    def call_json(self, name, arguments):
        is_error, data = self.client.call_tool_json(name, arguments)
        return is_error, data

    def call_text(self, name, arguments):
        return self.client.call_tool(name, arguments)


def force_stale_dimension(path: Path):
    """Rewrite <dimension ref="..."/> to A1 to simulate a stale used range."""
    tmp = path.with_suffix(path.suffix + ".tmp")
    found = False
    with zipfile.ZipFile(path, "r") as source, zipfile.ZipFile(
        tmp, "w", zipfile.ZIP_DEFLATED
    ) as target:
        for item in source.infolist():
            data = source.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                text = data.decode("utf-8")
                text, count = re.subn(
                    r'<dimension ref="[^"]*"\s*/>',
                    '<dimension ref="A1"/>',
                    text,
                )
                if count == 0:
                    text, count = re.subn(
                        r'<dimension ref="[^"]*"></dimension>',
                        '<dimension ref="A1"/>',
                        text,
                    )
                found = count > 0
                data = text.encode("utf-8")
            target.writestr(item, data)
    if not found:
        tmp.unlink(missing_ok=True)
        raise AssertionError("could not find a <dimension> element to make stale")
    os.replace(tmp, path)


# ---------------------------------------------------------------------------
# Tests
# ---------------------------------------------------------------------------


def test_initialize_and_tool_list(ctx):
    tools = ctx.client.list_tools()
    names = {tool["name"] for tool in tools}
    missing = EXPECTED_TOOLS - names
    ctx.require(not missing, f"missing tools: {sorted(missing)}")
    ctx.require(
        "excel_screen_capture" not in names,
        "excel_screen_capture must not be registered",
    )
    for tool in tools:
        ctx.require(
            isinstance(tool.get("inputSchema"), dict),
            f"tool {tool['name']} has no input schema",
        )
        if "excel_screen_capture" in name_of(tool):
            raise AssertionError("screen capture leaked into tools/list")


def name_of(tool):
    return tool.get("name", "")


def test_stale_dimension(ctx):
    path = ctx.workdir / "stale-dimension.xlsx"
    is_error, data = ctx.call_json(
        "excel_create_workbook",
        {"fileAbsolutePath": str(path), "sheetName": "Data"},
    )
    ctx.require(not is_error and data.get("created"), f"create failed: {data}")
    is_error, data = ctx.call_json(
        "excel_write_cells",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Data",
            "cells": [
                {"cell": "A1", "value": "name"},
                {"cell": "B1", "value": "score"},
                {"cell": "A2", "value": "foo"},
                {"cell": "B2", "value": 42},
                {"cell": "C3", "value": "tail"},
            ],
        },
    )
    ctx.require(not is_error and data.get("written") == 5, f"write failed: {data}")

    force_stale_dimension(path)

    is_error, data = ctx.call_json(
        "excel_describe_sheets", {"fileAbsolutePath": str(path)}
    )
    ctx.require(not is_error, f"describe failed: {data}")
    sheet = data["sheets"][0]
    ctx.require(
        sheet["usedRange"] == "A1:C3",
        f"stale dimension not repaired: {sheet['usedRange']}",
    )

    is_error, text = ctx.call_text(
        "excel_read_sheet",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Data",
            "range": "A1:C3",
            "showFormula": False,
            "showStyle": False,
        },
    )
    ctx.require(not is_error, f"read sheet failed: {text}")
    ctx.require("foo" in text and "tail" in text, "read sheet missed stale-dimension data")


def test_main_workflow(ctx):
    path = ctx.workdir / "workflow.xlsx"
    is_error, data = ctx.call_json(
        "excel_create_workbook",
        {"fileAbsolutePath": str(path), "sheetName": "Main"},
    )
    ctx.require(not is_error and data.get("created"), f"create failed: {data}")

    rows = [
        ("A1", "name"), ("B1", "score"),
        ("A2", "b"), ("B2", 20),
        ("A3", "a"), ("B3", 10),
        ("A4", "c"), ("B4", 30),
        ("A5", "d"), ("B5", 40),
        ("A6", "e"), ("B6", 50),
    ]
    cells = [{"cell": cell, "value": value} for cell, value in rows]
    cells.append({"cell": "C2", "formula": "=B2*2"})
    is_error, data = ctx.call_json(
        "excel_write_cells",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Main",
            "cells": cells,
        },
    )
    ctx.require(not is_error and data.get("written") == len(cells), f"write failed: {data}")

    # Mode A: copy C2 down to C3:C6.
    is_error, data = ctx.call_json(
        "excel_fill_range",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Main",
            "targetRange": "C3:C6",
            "sourceRange": "C2",
        },
    )
    ctx.require(not is_error and data.get("filled") == 4, f"fill source failed: {data}")

    # Mode C: R1C1 template to non-contiguous cells.
    is_error, data = ctx.call_json(
        "excel_fill_range",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Main",
            "targetRange": "D2, D4, D6",
            "formulaR1C1": "=RC[-2]*3",
        },
    )
    ctx.require(not is_error and data.get("filled") == 3, f"fill r1c1 failed: {data}")

    # Mode D: {row} placeholder template.
    is_error, data = ctx.call_json(
        "excel_fill_range",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Main",
            "targetRange": "E2:E6",
            "formula": "=B{row}*4",
        },
    )
    ctx.require(not is_error and data.get("filled") == 5, f"fill placeholder failed: {data}")

    is_error, data = ctx.call_json(
        "excel_read_cells",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Main",
            "cells": ["C2", "C3", "C6", "D2", "D4", "D6", "E2", "E6"],
            "includeStyle": False,
        },
    )
    ctx.require(not is_error, f"read cells failed: {data}")
    formulas = {cell["cell"]: cell.get("formula", "") for cell in data["cells"]}
    expected_formulas = {
        "C2": "=B2*2",
        "C3": "=B3*2",
        "C6": "=B6*2",
        "D2": "=B2*3",
        "D4": "=B4*3",
        "D6": "=B6*3",
        "E2": "=B2*4",
        "E6": "=B6*4",
    }
    for cell, expected in expected_formulas.items():
        ctx.require(
            formulas.get(cell) == expected,
            f"{cell}: got formula {formulas.get(cell)!r}, want {expected!r}",
        )

    is_error, data = ctx.call_json(
        "excel_calculate",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Main",
            "range": "C2:C6",
            "cells": ["D2", "D4", "D6", "E2", "E6"],
        },
    )
    ctx.require(not is_error, f"calculate failed: {data}")
    ctx.require(
        not data.get("uncalculated"),
        f"unexpected uncalculated formulas: {data.get('uncalculated')}",
    )
    values = {cell["cell"]: cell.get("value") for cell in data["calculated"]}
    expected_values = {
        "C2": "40", "C3": "20", "C4": "60", "C5": "80", "C6": "100",
        "D2": "60", "D4": "90", "D6": "150",
        "E2": "80", "E6": "200",
    }
    for cell, expected in expected_values.items():
        ctx.require(
            values.get(cell) == expected,
            f"{cell}: got value {values.get(cell)!r}, want {expected!r}",
        )

    # Insert and delete a row.
    is_error, data = ctx.call_json(
        "excel_insert_rows_or_columns",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Main",
            "dimension": "rows",
            "start": "3",
            "count": 1,
        },
    )
    ctx.require(not is_error and data.get("action") == "insert", f"insert row failed: {data}")
    is_error, data = ctx.call_json(
        "excel_read_cells",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Main",
            "range": "A2:B7",
        },
    )
    ctx.require(not is_error, f"read after insert failed: {data}")
    values = {cell["cell"]: cell.get("value", "") for cell in data["cells"]}
    ctx.require(values.get("A3") == "", f"inserted row not empty: {values.get('A3')!r}")
    ctx.require(values.get("A4") == "a", f"row not shifted: {values.get('A4')!r}")

    is_error, data = ctx.call_json(
        "excel_delete_rows_or_columns",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Main",
            "dimension": "rows",
            "start": "3",
            "count": 1,
        },
    )
    ctx.require(not is_error and data.get("action") == "delete", f"delete row failed: {data}")
    is_error, data = ctx.call_json(
        "excel_read_cells",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Main",
            "cells": ["A3", "A6"],
        },
    )
    values = {cell["cell"]: cell.get("value", "") for cell in data["cells"]}
    ctx.require(values.get("A3") == "a" and values.get("A6") == "e", f"row restore failed: {values}")

    # Row/column insertion on a dedicated sheet.
    is_error, _ = ctx.call_text(
        "excel_write_to_sheet",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Shift",
            "newSheet": True,
            "range": "A1:B1",
            "values": [["left", "right"]],
        },
    )
    ctx.require(not is_error, "failed to create Shift sheet")
    is_error, data = ctx.call_json(
        "excel_insert_rows_or_columns",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Shift",
            "dimension": "columns",
            "start": "A",
            "count": 1,
        },
    )
    ctx.require(not is_error, f"insert column failed: {data}")
    is_error, data = ctx.call_json(
        "excel_read_cells",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Shift",
            "cells": ["A1", "B1", "C1"],
        },
    )
    values = {cell["cell"]: cell.get("value", "") for cell in data["cells"]}
    ctx.require(
        values.get("B1") == "left" and values.get("C1") == "right",
        f"column shift wrong: {values}",
    )
    is_error, data = ctx.call_json(
        "excel_delete_rows_or_columns",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Shift",
            "dimension": "columns",
            "start": "A",
            "count": 1,
        },
    )
    ctx.require(not is_error, f"delete column failed: {data}")
    is_error, data = ctx.call_json(
        "excel_read_cells",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Shift",
            "cells": ["A1", "B1"],
        },
    )
    values = {cell["cell"]: cell.get("value", "") for cell in data["cells"]}
    ctx.require(values.get("A1") == "left" and values.get("B1") == "right", f"column restore failed: {values}")

    # Merge and unmerge.
    is_error, data = ctx.call_json(
        "excel_merge_cells",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Main",
            "range": "A8:C8",
            "action": "merge",
        },
    )
    ctx.require(not is_error, f"merge failed: {data}")
    ctx.require("A8:C8" in data.get("mergedCells", []), f"merged cells missing: {data}")
    is_error, data = ctx.call_json(
        "excel_merge_cells",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Main",
            "range": "A8:C8",
            "action": "unmerge",
        },
    )
    ctx.require(not is_error, f"unmerge failed: {data}")
    ctx.require(data.get("mergedCells") == [], f"merge not cleared: {data}")

    # Sort a simple table.
    is_error, data = ctx.call_json(
        "excel_write_cells",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Main",
            "cells": [
                {"cell": "G1", "value": "name"}, {"cell": "H1", "value": "score"},
                {"cell": "G2", "value": "b"}, {"cell": "H2", "value": 20},
                {"cell": "G3", "value": "a"}, {"cell": "H3", "value": 10},
                {"cell": "G4", "value": "c"}, {"cell": "H4", "value": 30},
            ],
        },
    )
    ctx.require(not is_error, f"sort data write failed: {data}")
    is_error, data = ctx.call_json(
        "excel_sort_range",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Main",
            "range": "G1:H4",
            "sortColumn": "H",
            "order": "asc",
            "hasHeader": True,
        },
    )
    ctx.require(not is_error and data.get("valuesOnly") is False, f"sort failed: {data}")
    is_error, data = ctx.call_json(
        "excel_read_cells",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Main",
            "cells": ["G2", "G4"],
        },
    )
    values = {cell["cell"]: cell.get("value", "") for cell in data["cells"]}
    ctx.require(values.get("G2") == "a" and values.get("G4") == "c", f"sort order wrong: {values}")

    # AutoFilter set and clear.
    is_error, data = ctx.call_json(
        "excel_auto_filter",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Main",
            "range": "G1:H4",
        },
    )
    ctx.require(not is_error and data.get("applied") is True, f"autofilter failed: {data}")
    is_error, data = ctx.call_json(
        "excel_auto_filter",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Main",
            "clear": True,
        },
    )
    ctx.require(not is_error and data.get("cleared") is True, f"clear autofilter failed: {data}")

    # Conditional formatting.
    is_error, data = ctx.call_json(
        "excel_conditional_format",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Main",
            "range": "H2:H4",
            "action": "set",
            "rules": [
                {"type": "cell", "criteria": ">", "value": "15", "fillColor": "FFC7CE"}
            ],
        },
    )
    ctx.require(not is_error and data.get("applied") is True, f"conditional format failed: {data}")
    is_error, data = ctx.call_json(
        "excel_conditional_format",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Main",
            "action": "list",
        },
    )
    ctx.require(not is_error and data.get("formats"), f"conditional list failed: {data}")
    is_error, data = ctx.call_json(
        "excel_conditional_format",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Main",
            "range": "H2:H4",
            "action": "clear",
        },
    )
    ctx.require(not is_error and data.get("cleared") is True, f"conditional clear failed: {data}")

    # References, rename and delete-sheet handling.
    is_error, _ = ctx.call_text(
        "excel_write_to_sheet",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Report",
            "newSheet": True,
            "range": "A1",
            "values": [["=SUM(Main!B2:B6)"]],
        },
    )
    ctx.require(not is_error, "failed to create Report sheet")
    is_error, data = ctx.call_json(
        "excel_find_references",
        {"fileAbsolutePath": str(path), "sheetName": "Main"},
    )
    ctx.require(not is_error and data.get("total") >= 1, f"find references failed: {data}")

    is_error, data = ctx.call_json(
        "excel_rename_sheet",
        {
            "fileAbsolutePath": str(path),
            "oldName": "Main",
            "newName": "Data",
        },
    )
    ctx.require(not is_error and data.get("renamed") is True, f"rename failed: {data}")
    ctx.require(data.get("rewritten", 0) >= 1, f"rename did not rewrite formulas: {data}")
    is_error, data = ctx.call_json(
        "excel_read_cells",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Report",
            "cells": ["A1"],
        },
    )
    formula = data["cells"][0].get("formula")
    ctx.require(
        formula == "=SUM('Data'!B2:B6)",
        f"rename did not rewrite formula: {formula!r}",
    )

    is_error, _ = ctx.call_text(
        "excel_write_to_sheet",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Temp",
            "newSheet": True,
            "range": "A1",
            "values": [["temp"]],
        },
    )
    ctx.require(not is_error, "failed to create Temp sheet")
    is_error, _ = ctx.call_text(
        "excel_write_to_sheet",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Report",
            "newSheet": False,
            "range": "A2",
            "values": [["=Temp!A1"]],
        },
    )
    ctx.require(not is_error, "failed to write Temp reference")

    is_error, data = ctx.call_json(
        "excel_delete_sheet",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Temp",
            "onReferences": "error",
        },
    )
    ctx.require(
        is_error and data.get("deleted") is False and data.get("references"),
        f"error mode must refuse to delete a referenced sheet: {data}",
    )
    is_error, data = ctx.call_json(
        "excel_delete_sheet",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Temp",
            "onReferences": "ref",
        },
    )
    ctx.require(
        not is_error and data.get("deleted") is True,
        f"ref mode delete failed: {data}",
    )
    is_error, data = ctx.call_json(
        "excel_read_cells",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Report",
            "cells": ["A2"],
        },
    )
    formula = data["cells"][0].get("formula")
    ctx.require(formula == "=#REF!A1", f"delete did not write #REF!: {formula!r}")

    is_error, data = ctx.call_json(
        "excel_delete_sheet",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Shift",
            "onReferences": "force",
        },
    )
    ctx.require(not is_error and data.get("deleted") is True, f"force delete failed: {data}")


TESTS = [
    ("initialize and tools/list", test_initialize_and_tool_list),
    ("stale dimension repair", test_stale_dimension),
    ("main workflow", test_main_workflow),
]


def main():
    if not SERVER_EXE.exists():
        raise SystemExit(
            f"server executable not found: {SERVER_EXE}\n"
            "build it with: go build -o excel-mcp-server.exe ./cmd/excel-mcp-server"
        )
    env = os.environ.copy()
    env["EXCEL_MCP_BACKEND"] = "excelize"
    workdir = tempfile.mkdtemp(prefix="excel-mcp-e2e-")
    client = MCPClient(str(SERVER_EXE), env=env, cwd=str(REPO_ROOT))
    failures = 0
    try:
        client.initialize()
        ctx = Context(client, workdir)
        for description, test in TESTS:
            try:
                test(ctx)
                print(f"PASS  {description}")
            except (AssertionError, MCPError, TimeoutError) as exc:
                failures += 1
                print(f"FAIL  {description}: {exc}")
                traceback.print_exc()
        print(f"\n{ctx.checks} checks, {failures} failed test(s)")
    finally:
        client.close()
        shutil.rmtree(workdir, ignore_errors=True)
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
