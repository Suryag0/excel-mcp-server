"""Independent edge-case tests for the Excel MCP server (excelize backend).

These are intentionally separate from tests/test_excel_e2e.py and focus on
argument validation, fill-formula corner cases, and "clean failure" behavior.

Run directly (from the repository root):

    set EXCEL_MCP_BACKEND=excelize
    set EXCEL_MCP_SERVER_EXE=<full path to excel-mcp-server-subagent.exe>
    python tests\\subagent_edge_cases.py

The suite starts the server as a child process, speaks MCP over stdio, and
works on real .xlsx files in a temp directory. Excel is not required.
"""

from __future__ import annotations

import json
import os
import shutil
import sys
import tempfile
import traceback
from pathlib import Path

from mcp_stdio_client import MCPClient, MCPError

REPO_ROOT = Path(__file__).resolve().parent.parent
SERVER_EXE = Path(
    os.environ.get("EXCEL_MCP_SERVER_EXE", str(REPO_ROOT / "excel-mcp-server.exe"))
).resolve()

# Expected outcome for a few "unspecified by docs" failures. We accept either a
# tool-level error result or a JSON-RPC protocol error, but never a crash/hang.
FAILURE_KINDS = ("tool-error", "protocol-error")


class Context:
    def __init__(self, client, workdir):
        self.client = client
        self.workdir = Path(workdir)
        self.checks = 0

    # -- assertions ---------------------------------------------------------
    def require(self, condition, message):
        self.checks += 1
        if not condition:
            raise AssertionError(message)

    # -- call helpers -------------------------------------------------------
    def ok(self, name, arguments):
        """Call a tool expected to return non-error JSON."""
        is_error, data = self.client.call_tool_json(name, arguments)
        self.require(
            not is_error,
            f"{name} was expected to succeed but returned isError: {data}",
        )
        return data

    def invalid(self, name, arguments, contains=None):
        """Call a tool expected to return an 'Invalid argument' text result."""
        is_error, text = self.client.call_tool(name, arguments)
        self.require(is_error, f"{name} was expected to fail but succeeded: {text}")
        self.require(
            "Invalid argument" in text,
            f"{name} should report an invalid argument, got: {text}",
        )
        if contains is not None:
            self.require(
                contains in text,
                f"{name} expected {contains!r} in error text, got: {text}",
            )
        return text

    def json_error(self, name, arguments, contains=None):
        """Call a tool expected to return JSON with isError=true."""
        is_error, data = self.client.call_tool_json(name, arguments)
        self.require(
            is_error,
            f"{name} was expected to fail but returned success JSON: {data}",
        )
        if contains is not None:
            blob = json.dumps(data)
            self.require(
                contains in blob,
                f"{name} expected {contains!r} in error JSON, got: {blob}",
            )
        return data

    def any_clean_failure(self, name, arguments, contains):
        """Accept either a tool error or a protocol error, but require the
        message to contain `contains` and the server to stay responsive."""
        try:
            is_error, text = self.client.call_tool(name, arguments)
        except MCPError as exc:
            detail = json.dumps(exc.error, ensure_ascii=False)
            self.require(
                contains in detail,
                f"{name} protocol error should contain {contains!r}, got: {detail}",
            )
            return "protocol-error", detail
        self.require(
            is_error,
            f"{name} was expected to fail cleanly but succeeded: {text}",
        )
        self.require(
            contains in text,
            f"{name} error should contain {contains!r}, got: {text}",
        )
        return "tool-error", text

    # -- fixtures -----------------------------------------------------------
    def new_workbook(self, filename, sheet):
        path = self.workdir / filename
        data = self.ok(
            "excel_create_workbook",
            {"fileAbsolutePath": str(path), "sheetName": sheet},
        )
        self.require(data.get("created") is True, f"create failed: {data}")
        self.require(data.get("backend") == "excelize", f"wrong backend: {data}")
        return path


# ---------------------------------------------------------------------------
# Tests
# ---------------------------------------------------------------------------


def test_invalid_arguments(ctx):
    path = ctx.new_workbook("invalid.xlsx", "Data")
    base = {"fileAbsolutePath": str(path), "sheetName": "Data"}

    # Unknown sheet name.
    ctx.invalid(
        "excel_read_cells",
        {"fileAbsolutePath": str(path), "sheetName": "Nope", "cells": ["A1"]},
        contains="sheet not found",
    )

    # Bad target range for fill.
    ctx.invalid(
        "excel_fill_range",
        {**base, "targetRange": "notacell", "formula": "=B{row}"},
        contains="invalid cell reference",
    )

    # Fill with no mode.
    ctx.invalid(
        "excel_fill_range",
        {**base, "targetRange": "D1:D2"},
        contains="one of formulaR1C1, formula or sourceRange is required",
    )

    # Fill with two modes at once.
    ctx.invalid(
        "excel_fill_range",
        {
            **base,
            "targetRange": "D1:D2",
            "formula": "=B{row}",
            "formulaR1C1": "=RC[-2]",
        },
        contains="only one of",
    )

    # Insert / delete with count 0.
    ctx.invalid(
        "excel_insert_rows_or_columns",
        {**base, "dimension": "rows", "start": "3", "count": 0},
        contains="greater than 0",
    )
    ctx.invalid(
        "excel_delete_rows_or_columns",
        {**base, "dimension": "rows", "start": "3", "count": 0},
        contains="greater than 0",
    )

    # Invalid onReferences mode.
    ctx.invalid(
        "excel_delete_sheet",
        {**base, "onReferences": "bogus"},
        contains="onReferences must be error, ref or force",
    )

    # Bad sort column (not a valid column name at all).
    ctx.invalid(
        "excel_sort_range",
        {**base, "range": "A1:C3", "sortColumn": "??"},
        contains="invalid column",
    )

    # Sort key column that is valid but outside the range. This currently comes
    # back as a protocol error from the backend; accept a clean failure of
    # either kind, but never a crash.
    kind, detail = ctx.any_clean_failure(
        "excel_sort_range",
        {**base, "range": "A1:B3", "sortColumn": "Z"},
        contains="outside of range",
    )
    ctx.require(kind in FAILURE_KINDS, f"unexpected failure kind: {kind}")

    # Server must still be responsive after all the rejected calls.
    data = ctx.ok("excel_read_cells", {**base, "cells": ["A1"]})
    ctx.require(data.get("count") == 1, f"server unresponsive after errors: {data}")


def test_absolute_and_sheet_qualified_fill(ctx):
    path = ctx.new_workbook("fill-abs.xlsx", "Base")
    base = {"fileAbsolutePath": str(path), "sheetName": "Base"}

    written = ctx.ok(
        "excel_write_cells",
        {
            **base,
            "cells": [
                {"cell": "A1", "value": 100},
                {"cell": "B2", "value": 1},
                {"cell": "B3", "value": 2},
                {"cell": "B4", "value": 3},
                {"cell": "C2", "formula": "=Base!$A$1+Base!B2"},
            ],
        },
    )
    ctx.require(written.get("written") == 5, f"write failed: {written}")

    # Mode A: copy C2 down. Absolute $A$1 and the sheet qualifier must survive,
    # while the relative B2 reference shifts.
    fill = ctx.ok(
        "excel_fill_range",
        {**base, "targetRange": "C3:C4", "sourceRange": "C2"},
    )
    ctx.require(fill.get("filled") == 2, f"fill failed: {fill}")
    ctx.require(
        fill.get("samples", [])[0].get("formula") == "=Base!$A$1+Base!B3",
        f"unexpected sample: {fill.get('samples')}",
    )

    read = ctx.ok("excel_read_cells", {**base, "cells": ["C2", "C3", "C4"]})
    formulas = {c["cell"]: c.get("formula") for c in read["cells"]}
    ctx.require(
        formulas.get("C2") == "=Base!$A$1+Base!B2",
        f"C2 formula changed unexpectedly: {formulas.get('C2')!r}",
    )
    ctx.require(
        formulas.get("C3") == "=Base!$A$1+Base!B3",
        f"C3 absolute/sheet ref shift wrong: {formulas.get('C3')!r}",
    )
    ctx.require(
        formulas.get("C4") == "=Base!$A$1+Base!B4",
        f"C4 absolute/sheet ref shift wrong: {formulas.get('C4')!r}",
    )

    # Mode C: R1C1 absolute references must become $A$1, relative ones shift.
    fill = ctx.ok(
        "excel_fill_range",
        {**base, "targetRange": "E2:E4", "formulaR1C1": "=R1C1+RC[-3]"},
    )
    ctx.require(fill.get("filled") == 3, f"r1c1 fill failed: {fill}")
    read = ctx.ok("excel_read_cells", {**base, "cells": ["E2", "E3", "E4"]})
    formulas = {c["cell"]: c.get("formula") for c in read["cells"]}
    expected = {
        "E2": "=$A$1+B2",
        "E3": "=$A$1+B3",
        "E4": "=$A$1+B4",
    }
    for cell, want in expected.items():
        ctx.require(
            formulas.get(cell) == want,
            f"{cell}: got {formulas.get(cell)!r}, want {want!r}",
        )


def test_noncontiguous_dedupe(ctx):
    path = ctx.new_workbook("dedupe.xlsx", "S")
    base = {"fileAbsolutePath": str(path), "sheetName": "S"}
    ctx.ok(
        "excel_write_cells",
        {
            **base,
            "cells": [
                {"cell": "B2", "value": 1},
                {"cell": "B3", "value": 2},
                {"cell": "B4", "value": 3},
            ],
        },
    )

    # Duplicate single cells and an overlapping range: expected unique cells are
    # G2, G3 and G4 exactly once each.
    fill = ctx.ok(
        "excel_fill_range",
        {**base, "targetRange": "G2, G2, G3:G4, G3", "formula": "=B{row}*7"},
    )
    ctx.require(fill.get("filled") == 3, f"dedupe failed, filled={fill.get('filled')}")

    read = ctx.ok("excel_read_cells", {**base, "cells": ["G2", "G3", "G4", "G5"]})
    cells = {c["cell"]: c for c in read["cells"]}
    ctx.require(cells["G2"].get("formula") == "=B2*7", f"G2 wrong: {cells['G2']}")
    ctx.require(cells["G3"].get("formula") == "=B3*7", f"G3 wrong: {cells['G3']}")
    ctx.require(cells["G4"].get("formula") == "=B4*7", f"G4 wrong: {cells['G4']}")
    ctx.require(
        cells["G5"].get("value", "") == "",
        f"G5 should be untouched/empty: {cells['G5']}",
    )


def test_ref_out_of_range_warning(ctx):
    path = ctx.new_workbook("ref.xlsx", "R")
    base = {"fileAbsolutePath": str(path), "sheetName": "R"}
    ctx.ok(
        "excel_write_cells",
        {
            **base,
            "cells": [
                {"cell": "A1", "value": 100},
                {"cell": "H1", "formula": "=A1"},
            ],
        },
    )

    # Copying H1 (=A1) one column to the left makes A1 shift to column 0, i.e.
    # an out-of-range reference. This must still succeed and emit a warning.
    fill = ctx.ok(
        "excel_fill_range",
        {**base, "targetRange": "G1", "sourceRange": "H1"},
    )
    ctx.require(fill.get("filled") == 1, f"#REF fill should still report work: {fill}")
    warnings = fill.get("warnings") or []
    ctx.require(
        any("#REF!" in w for w in warnings),
        f"expected a #REF! warning, got: {warnings}",
    )
    ctx.require(
        fill.get("samples", [{}])[0].get("formula") == "=#REF!",
        f"expected sample formula =#REF!, got: {fill.get('samples')}",
    )

    read = ctx.ok("excel_read_cells", {**base, "cells": ["G1", "H1"]})
    cells = {c["cell"]: c for c in read["cells"]}
    ctx.require(
        cells["G1"].get("formula") == "=#REF!",
        f"G1 should contain =#REF!, got: {cells['G1']}",
    )
    # The anchor itself must be untouched.
    ctx.require(
        cells["H1"].get("formula") == "=A1",
        f"anchor H1 changed unexpectedly: {cells['H1']}",
    )


def test_rename_invalid_and_duplicate(ctx):
    path = ctx.new_workbook("rename.xlsx", "Data")
    base = {"fileAbsolutePath": str(path)}
    # Create a second sheet so a rename can collide. excel_write_to_sheet is a
    # legacy tool that returns HTML rather than JSON.
    is_error, text = ctx.client.call_tool(
        "excel_write_to_sheet",
        {
            **base,
            "sheetName": "Other",
            "newSheet": True,
            "range": "A1",
            "values": [["o"]],
        },
    )
    ctx.require(not is_error, f"failed to create Other sheet: {text}")

    # Duplicate name: clean JSON error.
    data = ctx.json_error(
        "excel_rename_sheet",
        {**base, "oldName": "Data", "newName": "Other"},
        contains="already exists",
    )
    ctx.require(data.get("renamed") is False, f"rename flag wrong: {data}")

    # Empty name: invalid argument.
    ctx.invalid(
        "excel_rename_sheet",
        {**base, "oldName": "Data", "newName": ""},
        contains="newName is required",
    )

    # Illegal character: clean JSON error.
    data = ctx.json_error(
        "excel_rename_sheet",
        {**base, "oldName": "Data", "newName": "Bad/Name"},
        contains="can not contain",
    )
    ctx.require(data.get("renamed") is False, f"rename flag wrong: {data}")

    # Over-long name (>31 chars): clean JSON error.
    data = ctx.json_error(
        "excel_rename_sheet",
        {**base, "oldName": "Data", "newName": "A" * 32},
        contains="31 characters",
    )
    ctx.require(data.get("renamed") is False, f"rename flag wrong: {data}")

    # The rejected renames must not have corrupted the workbook.
    read = ctx.ok(
        "excel_read_cells",
        {**base, "sheetName": "Data", "cells": ["A1"]},
    )
    ctx.require(read.get("count") == 1, f"Data sheet lost after failed renames: {read}")

    # A valid rename still works after the failures.
    data = ctx.ok(
        "excel_rename_sheet",
        {**base, "oldName": "Data", "newName": "Renamed"},
    )
    ctx.require(data.get("renamed") is True, f"valid rename failed: {data}")
    read = ctx.ok(
        "excel_read_cells",
        {**base, "sheetName": "Renamed", "cells": ["A1"]},
    )
    ctx.require(read.get("count") == 1, f"renamed sheet unreadable: {read}")


def test_delete_only_sheet(ctx):
    path = ctx.new_workbook("solo.xlsx", "Solo")

    # Deleting the only worksheet must fail cleanly (JSON error), not crash.
    data = ctx.json_error(
        "excel_delete_sheet",
        {
            "fileAbsolutePath": str(path),
            "sheetName": "Solo",
            "onReferences": "force",
        },
        contains="only worksheet",
    )
    ctx.require(data.get("deleted") is False, f"deleted flag wrong: {data}")

    # The sheet must still exist and the server must still respond.
    read = ctx.ok(
        "excel_read_cells",
        {"fileAbsolutePath": str(path), "sheetName": "Solo", "cells": ["A1"]},
    )
    ctx.require(read.get("count") == 1, f"sheet disappeared after refused delete: {read}")


def test_merge_edge_cases(ctx):
    path = ctx.new_workbook("merge.xlsx", "M")
    base = {"fileAbsolutePath": str(path), "sheetName": "M"}

    data = ctx.ok(
        "excel_merge_cells", {**base, "range": "A1:B1", "action": "merge"}
    )
    ctx.require("A1:B1" in data.get("mergedCells", []), f"merge failed: {data}")

    # Overlapping merge: must fail cleanly (currently a protocol error).
    kind, detail = ctx.any_clean_failure(
        "excel_merge_cells",
        {**base, "range": "B1:C1", "action": "merge"},
        contains="overlap",
    )
    ctx.require(kind in FAILURE_KINDS, f"unexpected failure kind: {kind}")

    # The original merge must remain the only one (the failed merge is not saved).
    listed = ctx.ok("excel_merge_cells", {**base, "action": "list"})
    merged = listed.get("mergedCells", [])
    ctx.require("A1:B1" in merged, f"original merge lost: {listed}")
    ctx.require("B1:C1" not in merged, f"overlapping merge was persisted: {listed}")

    # Unmerging a range that was never merged must not crash.
    data = ctx.ok(
        "excel_merge_cells", {**base, "range": "D20:E20", "action": "unmerge"}
    )
    ctx.require(
        "A1:B1" in data.get("mergedCells", []),
        f"existing merge should be untouched: {data}",
    )

    # Server still responsive.
    ctx.ok("excel_read_cells", {**base, "cells": ["A1"]})


def test_conditional_list_empty(ctx):
    path = ctx.new_workbook("cf.xlsx", "C")
    data = ctx.ok(
        "excel_conditional_format",
        {"fileAbsolutePath": str(path), "sheetName": "C", "action": "list"},
    )
    ctx.require(data.get("formats") == {}, f"expected no formats, got: {data}")


def test_mixed_types(ctx):
    path = ctx.new_workbook("types.xlsx", "T")
    base = {"fileAbsolutePath": str(path), "sheetName": "T"}
    written = ctx.ok(
        "excel_write_cells",
        {
            **base,
            "cells": [
                {"cell": "A1", "value": 10},
                {"cell": "B1", "value": True},
                {"cell": "C1", "value": ""},
                {"cell": "D1", "value": "text"},
                {"cell": "E1", "value": 3.5},
            ],
        },
    )
    ctx.require(written.get("written") == 5, f"write failed: {written}")

    read = ctx.ok(
        "excel_read_cells", {**base, "cells": ["A1", "B1", "C1", "D1", "E1"]}
    )
    cells = {c["cell"]: c for c in read["cells"]}

    ctx.require(cells["A1"].get("value") == "10", f"A1 wrong: {cells['A1']}")
    ctx.require(
        cells["B1"].get("value", "").upper() == "TRUE",
        f"B1 bool value wrong: {cells['B1']}",
    )
    ctx.require(cells["B1"].get("type") == "bool", f"B1 type wrong: {cells['B1']}")
    ctx.require(cells["C1"].get("value", "") == "", f"C1 empty string wrong: {cells['C1']}")
    ctx.require(cells["D1"].get("value") == "text", f"D1 text wrong: {cells['D1']}")
    # Numbers are stored without an explicit cell "t" attribute, so excelize
    # reports them as "unset"; accept either so this test tracks the value
    # contract rather than an excelize implementation detail.
    ctx.require(
        cells["A1"].get("type") in ("unset", "number"),
        f"A1 number type unexpected: {cells['A1']}",
    )


def test_read_cells_calculate(ctx):
    path = ctx.new_workbook("calc.xlsx", "Calc")
    base = {"fileAbsolutePath": str(path), "sheetName": "Calc"}
    ctx.ok(
        "excel_write_cells",
        {
            **base,
            "cells": [
                {"cell": "A1", "value": 2},
                {"cell": "A2", "value": 3},
                {"cell": "A3", "formula": "=A1+A2"},
                {"cell": "A4", "formula": "=A3*10"},
            ],
        },
    )

    read = ctx.ok(
        "excel_read_cells",
        {**base, "cells": ["A1", "A3", "A4"], "calculate": True},
    )
    cells = {c["cell"]: c for c in read["cells"]}
    ctx.require(cells["A1"].get("calculated") == "2", f"A1 calc wrong: {cells['A1']}")
    ctx.require(cells["A3"].get("calculated") == "5", f"A3 calc wrong: {cells['A3']}")
    ctx.require(cells["A4"].get("calculated") == "50", f"A4 calc wrong: {cells['A4']}")
    # The cached value should match the freshly calculated value.
    ctx.require(cells["A3"].get("value") == "5", f"A3 value wrong: {cells['A3']}")
    ctx.require(cells["A4"].get("value") == "50", f"A4 value wrong: {cells['A4']}")


def test_auto_filter_clear(ctx):
    path = ctx.new_workbook("filter.xlsx", "F")
    base = {"fileAbsolutePath": str(path), "sheetName": "F"}
    ctx.ok(
        "excel_write_cells",
        {
            **base,
            "cells": [
                {"cell": "A1", "value": "name"},
                {"cell": "B1", "value": "score"},
                {"cell": "A2", "value": "a"},
                {"cell": "B2", "value": 1},
            ],
        },
    )
    # Set one first so "clear" has something to target.
    ctx.ok("excel_auto_filter", {**base, "range": "A1:B2"})

    # excelize has no public clear API, but the server strips the filter from
    # the saved package, so clear succeeds on the offline backend too.
    data = ctx.ok("excel_auto_filter", {**base, "clear": True})
    ctx.require(data.get("cleared") is True, f"clear failed: {data}")

    # Still alive.
    ctx.ok("excel_read_cells", {**base, "cells": ["A1"]})


def test_calculate_default_used_range(ctx):
    path = ctx.new_workbook("calc-default.xlsx", "D")
    base = {"fileAbsolutePath": str(path), "sheetName": "D"}
    ctx.ok(
        "excel_write_cells",
        {
            **base,
            "cells": [
                {"cell": "A1", "value": 2},
                {"cell": "A2", "value": 3},
                {"cell": "A3", "formula": "=A1+A2"},
                {"cell": "A4", "formula": "=A3*10"},
            ],
        },
    )

    # No range and no cells: must default to the used range.
    data = ctx.ok("excel_calculate", base)
    ctx.require(
        data.get("calculatedCount", 0) >= 4,
        f"default used range not calculated: {data}",
    )
    ctx.require(
        data.get("uncalculatedCount") == 0,
        f"unexpected uncalculated formulas: {data.get('uncalculated')}",
    )
    values = {c["cell"]: c.get("value") for c in data.get("calculated", [])}
    ctx.require(values.get("A3") == "5", f"A3 default calc wrong: {values}")
    ctx.require(values.get("A4") == "50", f"A4 default calc wrong: {values}")


def test_sort_row_preserving(ctx):
    path = ctx.new_workbook("sort.xlsx", "S")
    base = {"fileAbsolutePath": str(path), "sheetName": "S"}
    ctx.ok(
        "excel_write_cells",
        {
            **base,
            "cells": [
                {"cell": "A1", "value": 30},
                {"cell": "B1", "value": 3},
                {"cell": "C1", "formula": "=A1*2"},
                {"cell": "A2", "value": 10},
                {"cell": "B2", "value": 1},
                {"cell": "C2", "formula": "=$B$1+A2"},
                {"cell": "A3", "value": 20},
                {"cell": "B3", "value": 2},
                {"cell": "C3", "value": "001"},
            ],
        },
    )

    # Sort by column B ascending: rows go 2, 3, 1. Whole rows must move:
    # numbers keep their type, "001" keeps its leading zeros, and formulas
    # shift relative references while $ absolute references stay put.
    data = ctx.ok(
        "excel_sort_range",
        {**base, "range": "A1:C3", "sortColumn": "B"},
    )
    ctx.require(
        data.get("valuesOnly") is False,
        f"row-preserving sort must report valuesOnly=false: {data}",
    )
    ctx.require(
        not (data.get("warnings") or []),
        f"row-preserving sort should not warn: {data.get('warnings')}",
    )

    read = ctx.ok(
        "excel_read_cells",
        {**base, "cells": ["A1", "A2", "A3", "B1", "B2", "B3", "C1", "C2", "C3"]},
    )
    cells = {c["cell"]: c for c in read["cells"]}

    for cell, want in {"A1": "10", "A2": "20", "A3": "30", "B1": "1", "B2": "2", "B3": "3"}.items():
        ctx.require(cells[cell].get("value") == want, f"{cell}: {cells[cell]}")
        # A numeric cell must not have been rewritten as text ("string").
        ctx.require(
            cells[cell].get("type") in ("unset", "number"),
            f"{cell} lost numeric type: {cells[cell]}",
        )

    # Text with leading zeros survives the row move.
    ctx.require(cells["C2"].get("value") == "001", f"C2 text changed: {cells['C2']}")
    ctx.require(cells["C2"].get("type") == "string", f"C2 type changed: {cells['C2']}")

    # Formula from row 1 moved to row 3: =A1*2 -> =A3*2.
    ctx.require(cells["C3"].get("formula") == "=A3*2", f"C3 formula not shifted: {cells['C3']}")
    # Formula from row 2 moved to row 1: relative A2 -> A1, absolute $B$1 kept.
    ctx.require(
        cells["C1"].get("formula") == "=$B$1+A1",
        f"C1 relative/absolute shift wrong: {cells['C1']}",
    )

    # Sort key column outside the range: clean failure, never a crash.
    kind, _ = ctx.any_clean_failure(
        "excel_sort_range",
        {**base, "range": "A1:B3", "sortColumn": "C"},
        contains="outside of range",
    )
    ctx.require(kind in FAILURE_KINDS, f"unexpected failure kind: {kind}")

    # A range intersecting merged cells is refused.
    ctx.ok("excel_merge_cells", {**base, "range": "B1:C1", "action": "merge"})
    kind, _ = ctx.any_clean_failure(
        "excel_sort_range",
        {**base, "range": "A1:B3", "sortColumn": "B"},
        contains="intersects merged cells",
    )
    ctx.require(kind in FAILURE_KINDS, f"unexpected failure kind: {kind}")
    ctx.ok("excel_merge_cells", {**base, "range": "B1:C1", "action": "unmerge"})

    # Server still responsive.
    ctx.ok("excel_read_cells", {**base, "cells": ["A1"]})


TESTS = [
    ("invalid arguments", test_invalid_arguments),
    ("absolute and sheet-qualified fill", test_absolute_and_sheet_qualified_fill),
    ("non-contiguous dedupe", test_noncontiguous_dedupe),
    ("out-of-range formula -> #REF! warning", test_ref_out_of_range_warning),
    ("rename invalid / duplicate", test_rename_invalid_and_duplicate),
    ("delete only remaining sheet", test_delete_only_sheet),
    ("merge overlap / unmerge unmerged", test_merge_edge_cases),
    ("conditional format list empty", test_conditional_list_empty),
    ("read/write mixed types", test_mixed_types),
    ("read_cells calculate=true", test_read_cells_calculate),
    ("auto_filter clear", test_auto_filter_clear),
    ("calculate default used range", test_calculate_default_used_range),
    ("sort row-preserving", test_sort_row_preserving),
]


def main():
    if not SERVER_EXE.exists():
        raise SystemExit(
            f"server executable not found: {SERVER_EXE}\n"
            "build it with: go build -o excel-mcp-server-subagent.exe "
            "./cmd/excel-mcp-server"
        )
    env = os.environ.copy()
    env["EXCEL_MCP_BACKEND"] = "excelize"
    workdir = tempfile.mkdtemp(prefix="excel-mcp-edge-")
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
        print(f"\n{ctx.checks} checks, {len(TESTS)} tests, {failures} failed test(s)")
    finally:
        client.close()
        shutil.rmtree(workdir, ignore_errors=True)
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
