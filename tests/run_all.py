"""Build and run the complete Excel MCP server test suite.

Usage (from the repository root):

    python tests/run_all.py
    python tests/run_all.py --no-build
    python tests/run_all.py --no-e2e      # Go tests only
"""

from __future__ import annotations

import argparse
import subprocess
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
SERVER_EXE = REPO_ROOT / "excel-mcp-server.exe"


def run(command, description):
    print(f"\n=== {description} ===", flush=True)
    print("> " + " ".join(str(part) for part in command), flush=True)
    result = subprocess.run(command, cwd=str(REPO_ROOT))
    if result.returncode != 0:
        print(f"FAILED: {description} (exit {result.returncode})", flush=True)
        return False
    print(f"OK: {description}", flush=True)
    return True


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--no-build", action="store_true", help="reuse the existing exe")
    parser.add_argument("--no-e2e", action="store_true", help="skip the Python E2E suite")
    args = parser.parse_args()

    steps = []
    if not args.no_build:
        steps.append(
            (
                [
                    "go",
                    "build",
                    "-ldflags",
                    "-s -w -X main.version=0.12.0",
                    "-o",
                    str(SERVER_EXE),
                    "./cmd/excel-mcp-server",
                ],
                "build excel-mcp-server.exe",
            )
        )
    steps.append((["go", "test", "./..."], "Go tests"))
    if not args.no_e2e:
        steps.append(
            ([sys.executable, str(REPO_ROOT / "tests" / "test_excel_e2e.py")], "Python MCP E2E")
        )
        edge_cases = REPO_ROOT / "tests" / "subagent_edge_cases.py"
        if edge_cases.exists():
            steps.append(([sys.executable, str(edge_cases)], "Python edge cases"))

    failures = [description for command, description in steps if not run(command, description)]
    print()
    if failures:
        print("FAILED: " + ", ".join(failures))
        return 1
    print("ALL TESTS PASSED")
    return 0


if __name__ == "__main__":
    sys.exit(main())
