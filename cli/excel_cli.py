"""Command-line client for the Excel MCP server (no AI needed).

Usage (from the repository root):

    python cli/excel_cli.py list
    python cli/excel_cli.py write --file Book.xlsx --sheet Sheet1 --range A1:B2 --values "[[1,2],[3,4]]"
    python cli/excel_cli.py fill --file Book.xlsx --sheet Sheet1 --target "B2:B10" --r1c1 "RC[-1]*2"
    python cli/excel_cli.py call excel_calculate --args "{\"fileAbsolutePath\": \"D:/Book.xlsx\", \"sheetName\": \"Sheet1\"}"

`call` accepts any tool from `tools/list` with a raw JSON argument object.
Every command prints the server's JSON/text response and exits non-zero on
tool errors.
"""

from __future__ import annotations

import argparse
import json
import os
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "tests"))

from mcp_stdio_client import MCPClient, MCPError  # noqa: E402


def server_command():
    exe = os.environ.get("EXCEL_MCP_SERVER_EXE", str(REPO_ROOT / "excel-mcp-server.exe"))
    if not Path(exe).exists():
        sys.exit(
            f"server binary not found: {exe}\n"
            "build it first: go build -o excel-mcp-server.exe ./cmd/excel-mcp-server"
        )
    return exe


def open_client():
    env = os.environ.copy()
    env.setdefault("EXCEL_MCP_BACKEND", "excelize")
    client = MCPClient(server_command(), env=env, cwd=str(REPO_ROOT))
    client.initialize()
    return client


def absolute(path):
    resolved = str(Path(path).expanduser().resolve())
    return resolved


def parse_json(value, what):
    try:
        return json.loads(value)
    except json.JSONDecodeError as exc:
        sys.exit(f"{what} is not valid JSON: {exc}")


def print_result(is_error, text):
    print(text)
    return 1 if is_error else 0


def format_schema(tool):
    """Render a tool's input schema as a compact argument list."""
    schema = tool.get("inputSchema") or {}
    properties = schema.get("properties") or {}
    required = set(schema.get("required") or [])
    parts = []
    for name, prop in properties.items():
        kind = prop.get("type", "any")
        if kind == "array":
            kind = "array"
        elif kind == "object":
            kind = "object"
        if name in required:
            parts.append(f"{name}:{kind}!")
        else:
            parts.append(f"{name}:{kind}?")
    return ", ".join(parts)


def command_list(client, args):
    tools = client.list_tools()
    if getattr(args, "json", False):
        print(json.dumps(tools, indent=2, ensure_ascii=False))
        return 0
    for tool in tools:
        print(tool.get("name"))
        description = tool.get("description", "")
        if description:
            print(f"    {description}")
        schema = format_schema(tool)
        if schema:
            print(f"    args: {schema}")
    print(f"\n{len(tools)} tools")
    return 0


def command_create(client, args):
    is_error, text = client.call_tool(
        "excel_create_workbook",
        {
            "fileAbsolutePath": absolute(args.file),
            "sheetName": args.sheet,
            "overwrite": args.overwrite,
        },
    )
    return print_result(is_error, text)


def command_write(client, args):
    is_error, text = client.call_tool(
        "excel_write_to_sheet",
        {
            "fileAbsolutePath": absolute(args.file),
            "sheetName": args.sheet,
            "range": args.range,
            "values": parse_json(args.values, "--values"),
        },
    )
    return print_result(is_error, text)


def command_cells(client, args):
    cells = [
        {"cell": item.split("=", 1)[0], "value": parse_json(item.split("=", 1)[1], "cell value")}
        for item in args.set
    ]
    is_error, text = client.call_tool(
        "excel_write_cells",
        {
            "fileAbsolutePath": absolute(args.file),
            "sheetName": args.sheet,
            "cells": cells,
        },
    )
    return print_result(is_error, text)


def command_read(client, args):
    is_error, text = client.call_tool(
        "excel_read_sheet",
        {
            "fileAbsolutePath": absolute(args.file),
            "sheetName": args.sheet,
            "range": args.range,
        },
    )
    return print_result(is_error, text)


def command_fill(client, args):
    arguments = {
        "fileAbsolutePath": absolute(args.file),
        "sheetName": args.sheet,
        "targetRange": args.target,
    }
    if args.r1c1:
        arguments["formulaR1C1"] = args.r1c1
    elif args.formula:
        arguments["formula"] = args.formula
    else:
        sys.exit("fill needs --r1c1 or --formula (with {row}/{col}/{cell} placeholders)")
    is_error, text = client.call_tool("excel_fill_range", arguments)
    return print_result(is_error, text)


def command_calculate(client, args):
    arguments = {
        "fileAbsolutePath": absolute(args.file),
        "sheetName": args.sheet,
    }
    if args.range:
        arguments["range"] = args.range
    is_error, text = client.call_tool("excel_calculate", arguments)
    return print_result(is_error, text)


def command_call(client, args):
    arguments = parse_json(args.args, "--args") if args.args else {}
    if "fileAbsolutePath" in arguments:
        arguments["fileAbsolutePath"] = absolute(arguments["fileAbsolutePath"])
    is_error, text = client.call_tool(args.tool, arguments)
    return print_result(is_error, text)


def build_parser():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = parser.add_subparsers(dest="command", required=True)

    list_parser = sub.add_parser("list", help="list every tool the server exposes")
    list_parser.add_argument("--json", action="store_true", help="print the raw tools/list payload")
    list_parser.set_defaults(func=command_list)

    create = sub.add_parser("create", help="create a new workbook")
    create.add_argument("--file", required=True)
    create.add_argument("--sheet", default="Sheet1")
    create.add_argument("--overwrite", action="store_true")
    create.set_defaults(func=command_create)

    write = sub.add_parser("write", help="write a 2D array to a range")
    write.add_argument("--file", required=True)
    write.add_argument("--sheet", required=True)
    write.add_argument("--range", required=True)
    write.add_argument("--values", required=True, help='JSON 2D array, e.g. "[[1,2],[3,4]]"')
    write.set_defaults(func=command_write)

    cells = sub.add_parser("cells", help="write scattered cells: --set A1=1 B2=\"hi\"")
    cells.add_argument("--file", required=True)
    cells.add_argument("--sheet", required=True)
    cells.add_argument("--set", nargs="+", required=True)
    cells.set_defaults(func=command_cells)

    read = sub.add_parser("read", help="read a range")
    read.add_argument("--file", required=True)
    read.add_argument("--sheet", required=True)
    read.add_argument("--range", required=True)
    read.set_defaults(func=command_read)

    fill = sub.add_parser("fill", help="fill a target range with a formula")
    fill.add_argument("--file", required=True)
    fill.add_argument("--sheet", required=True)
    fill.add_argument("--target", required=True, help="e.g. \"B1, B3, B5\" or \"B2:B10\"")
    fill.add_argument("--r1c1", help="R1C1 formula, e.g. \"RC[-1]*2\"")
    fill.add_argument("--formula", help="template with {row}/{col}/{colNum}/{cell}")
    fill.set_defaults(func=command_fill)

    calculate = sub.add_parser("calculate", help="evaluate formulas")
    calculate.add_argument("--file", required=True)
    calculate.add_argument("--sheet", required=True)
    calculate.add_argument("--range")
    calculate.set_defaults(func=command_calculate)

    call = sub.add_parser("call", help="call any tool with raw JSON arguments")
    call.add_argument("tool")
    call.add_argument("--args", help="JSON object of tool arguments")
    call.set_defaults(func=command_call)

    return parser


def main():
    parser = build_parser()
    args = parser.parse_args()
    client = open_client()
    try:
        return args.func(client, args)
    except MCPError as exc:
        print(f"MCP error: {exc}", file=sys.stderr)
        return 2
    finally:
        client.close()


if __name__ == "__main__":
    sys.exit(main())
