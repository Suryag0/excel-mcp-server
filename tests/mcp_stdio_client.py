"""Minimal MCP stdio client used by the Excel MCP server tests.

The client speaks newline-delimited JSON-RPC 2.0 over the server's stdin/stdout,
which is the framing used by mcp-go's ServeStdio transport. Only the pieces the
tests need are implemented: initialize, notifications, tools/list and tools/call.
"""

from __future__ import annotations

import json
import queue
import subprocess
import threading
import time


class MCPError(RuntimeError):
    def __init__(self, error):
        super().__init__(json.dumps(error, ensure_ascii=False))
        self.error = error


class MCPClient:
    def __init__(self, command, args=None, env=None, cwd=None):
        self.command = command
        self.args = list(args or [])
        self._next_id = 0
        self._responses = queue.Queue()
        self._stderr = []
        self.proc = subprocess.Popen(
            [command] + self.args,
            stdin=subprocess.PIPE,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            encoding="utf-8",
            bufsize=1,
            env=env,
            cwd=cwd,
        )
        self._stdout_thread = threading.Thread(target=self._pump_stdout, daemon=True)
        self._stderr_thread = threading.Thread(target=self._pump_stderr, daemon=True)
        self._stdout_thread.start()
        self._stderr_thread.start()

    def _pump_stdout(self):
        for line in self.proc.stdout:
            line = line.strip()
            if not line:
                continue
            try:
                message = json.loads(line)
            except json.JSONDecodeError:
                continue
            self._responses.put(message)

    def _pump_stderr(self):
        for line in self.proc.stderr:
            self._stderr.append(line.rstrip())

    @property
    def stderr_text(self):
        return "\n".join(self._stderr)

    def _send(self, payload):
        assert self.proc.stdin is not None
        self.proc.stdin.write(json.dumps(payload, ensure_ascii=False) + "\n")
        self.proc.stdin.flush()

    def request(self, method, params=None, timeout=60):
        self._next_id += 1
        request_id = self._next_id
        payload = {"jsonrpc": "2.0", "id": request_id, "method": method}
        if params is not None:
            payload["params"] = params
        self._send(payload)
        deadline = time.monotonic() + timeout
        while True:
            remaining = deadline - time.monotonic()
            if remaining <= 0:
                raise TimeoutError(
                    f"timed out waiting for {method!r}; stderr:\n{self.stderr_text}"
                )
            try:
                message = self._responses.get(timeout=remaining)
            except queue.Empty:
                raise TimeoutError(
                    f"timed out waiting for {method!r}; stderr:\n{self.stderr_text}"
                )
            if message.get("id") != request_id:
                # Ignore notifications and unrelated responses.
                continue
            if "error" in message:
                raise MCPError(message["error"])
            return message.get("result", {})

    def notify(self, method, params=None):
        payload = {"jsonrpc": "2.0", "method": method}
        if params is not None:
            payload["params"] = params
        self._send(payload)

    def initialize(self, timeout=60):
        result = self.request(
            "initialize",
            {
                "protocolVersion": "2024-11-05",
                "capabilities": {},
                "clientInfo": {"name": "excel-mcp-tests", "version": "1.0"},
            },
            timeout=timeout,
        )
        self.notify("notifications/initialized")
        return result

    def list_tools(self, timeout=60):
        result = self.request("tools/list", {}, timeout=timeout)
        return result.get("tools", [])

    def call_tool(self, name, arguments=None, timeout=120):
        result = self.request(
            "tools/call",
            {"name": name, "arguments": arguments or {}},
            timeout=timeout,
        )
        items = result.get("content", [])
        text = "\n".join(
            item.get("text", "")
            for item in items
            if item.get("type") == "text"
        )
        return result.get("isError", False), text

    def call_tool_json(self, name, arguments=None, timeout=120):
        is_error, text = self.call_tool(name, arguments, timeout=timeout)
        try:
            data = json.loads(text)
        except json.JSONDecodeError as exc:
            raise AssertionError(
                f"{name} did not return JSON (isError={is_error}):\n{text}"
            ) from exc
        return is_error, data

    def close(self):
        if self.proc.stdin is not None:
            try:
                self.proc.stdin.close()
            except OSError:
                pass
        try:
            self.proc.terminate()
            self.proc.wait(timeout=10)
        except subprocess.TimeoutExpired:
            self.proc.kill()
            self.proc.wait(timeout=10)
