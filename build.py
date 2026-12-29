#!/usr/bin/env python3
"""
build.py - reads build_config.json and builds the Excel MCP server .exe.

Usage:
    python build.py              # build the Windows exe
    python build.py linux        # Linux binary (GOOS=linux GOARCH=amd64) in bin/
    python build.py test         # build, then Go tests + Python E2E suite
    python build.py config       # print the MCP client config for AI agents
    python build.py clean        # remove built binaries

Notes:
  - Only Go is needed. CGO is disabled, so no C compiler is required.
  - The server talks over stdio, so there is no port to configure.
  - On Windows a running exe is locked. Before building, processes started from
    THIS folder's exe are stopped (copies installed elsewhere are left alone).
    Restart / reconnect the MCP server in your AI agent afterwards.
"""
import json
import os
import subprocess
import sys
import time

ROOT = os.path.dirname(os.path.abspath(__file__))


def load_build_config():
    path = os.path.join(ROOT, "build_config.json")
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def exe_path(cfg):
    return os.path.join(ROOT, cfg.get("server_exe", "excel-mcp-server.exe"))


def linux_path(cfg):
    return os.path.join(ROOT, cfg.get("server_exe_linux", "bin/excel-mcp-server-linux"))


def stop_running(path):
    """Stop processes running from exactly this exe so it can be overwritten."""
    if sys.platform != "win32" or not os.path.isfile(path):
        return
    # The path goes through an environment variable so quotes/spaces are safe.
    script = (
        "Get-CimInstance Win32_Process | "
        "Where-Object { $_.ExecutablePath -eq $env:BUILD_TARGET } | "
        "ForEach-Object { Stop-Process -Id $_.ProcessId -Force; $_.ProcessId }"
    )
    env = os.environ.copy()
    env["BUILD_TARGET"] = path
    r = subprocess.run(
        ["powershell", "-NoProfile", "-Command", script],
        env=env, capture_output=True, text=True,
    )
    pids = r.stdout.split()
    if pids:
        print(f"[kill] Stopped running server (PID {', '.join(pids)})")
        time.sleep(0.5)


def go_build(cfg, out, goos, goarch, tag):
    version = cfg.get("version", "dev")
    ldflags = f"-s -w -X main.version={version}"
    cmd = ["go", "build", "-ldflags", ldflags, "-o", out,
           cfg.get("server_dir", "./cmd/excel-mcp-server")]

    env = os.environ.copy()
    env["CGO_ENABLED"] = "0"
    env["GOOS"] = goos
    env["GOARCH"] = goarch

    rel = os.path.relpath(out, ROOT)
    print(f"[{tag}] Building {rel} (GOOS={goos} GOARCH={goarch} version={version})...")
    try:
        result = subprocess.run(cmd, cwd=ROOT, env=env)
    except FileNotFoundError:
        print(f"[{tag}] 'go' not found. Install Go from https://go.dev/dl/ and retry.")
        return False
    if result.returncode != 0:
        print(f"[{tag}] BUILD FAILED (exit {result.returncode})")
        return False
    size = os.path.getsize(out) / (1024 * 1024)
    print(f"[{tag}] OK: {rel} ({size:.1f} MB)")
    return True


def build_windows(cfg):
    out = exe_path(cfg)
    stop_running(out)
    return go_build(cfg, out, "windows", cfg.get("windows_arch", "amd64"), "windows")


def build_linux(cfg):
    return go_build(cfg, linux_path(cfg), "linux", cfg.get("linux_arch", "amd64"), "linux")


def run_tests():
    cmd = [sys.executable, os.path.join(ROOT, "tests", "run_all.py"), "--no-build"]
    return subprocess.run(cmd, cwd=ROOT).returncode == 0


def print_client_config(cfg):
    path = exe_path(cfg)
    server = {
        "command": path,
        "env": {"EXCEL_MCP_BACKEND": "auto", "EXCEL_MCP_PAGING_CELLS_LIMIT": "1000"},
    }
    print("\nJSON for Claude Desktop / Cursor / other MCP clients:")
    print(json.dumps({"mcpServers": {"excel": server}}, indent=2))
    print("\nClaude Code (PowerShell or terminal):")
    print(f'claude mcp add excel --scope user -- "{path}"')


def clean(cfg):
    for path in (exe_path(cfg), linux_path(cfg)):
        rel = os.path.relpath(path, ROOT)
        if not os.path.exists(path):
            print(f"{rel} not found (skip)")
            continue
        stop_running(path)
        os.remove(path)
        print(f"Removed {rel}")


def main():
    cfg = load_build_config()
    target = sys.argv[1] if len(sys.argv) > 1 else "windows"

    if target == "clean":
        clean(cfg)
        return
    if target == "config":
        print_client_config(cfg)
        return

    if target == "windows":
        ok = build_windows(cfg)
    elif target == "linux":
        ok = build_linux(cfg)
    elif target == "test":
        ok = build_windows(cfg) and run_tests()
    else:
        print(__doc__)
        sys.exit(2)

    if not ok:
        sys.exit(1)
    print("\nBuild complete.")
    if target != "linux":
        print_client_config(cfg)


if __name__ == "__main__":
    main()
