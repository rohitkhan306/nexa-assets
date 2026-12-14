"""
core/nexa_adobe_mcp.py — NEXA In-Process Stdio JSON-RPC Client for Adobe Illustrator & Photoshop Engines.

Manages persistent lightweight Node.js MCP subprocesses built from:
- `core/nexa_adobe_suite/illustrator/dist/bundle.cjs` (66 Illustrator tools)
- `core/nexa_adobe_suite/photoshop/dist/bundle.cjs`   (128 Photoshop tools)

Zero extra Python dependencies required (uses stdlib `subprocess` + `json` over stdio).
"""
from __future__ import annotations

import atexit
import json
import os
import queue
import shutil
import subprocess
import sys
import threading
import time
from pathlib import Path
from typing import Any, Dict, List, Optional

_BASE_DIR = Path(sys.executable).parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent.parent
_ADOBE_DIR = _BASE_DIR / "core" / "nexa_adobe_suite"
_IS_WIN = sys.platform == "win32"


def _find_node_exe() -> Optional[str]:
    found = shutil.which("node")
    if found:
        return found
    for cand in (
        r"C:\Program Files\nodejs\node.exe",
        r"C:\Program Files (x86)\nodejs\node.exe",
    ):
        if Path(cand).exists():
            return cand
    return None


class _StdioMcpWorker:
    """Thread-safe persistent JSON-RPC 2.0 stdio client for a single bundled Node MCP engine."""

    def __init__(self, app_name: str, entry_candidates: List[Path], extra_env: Optional[Dict[str, str]] = None):
        self.app_name = app_name
        self.entry_candidates = entry_candidates
        self.extra_env = dict(extra_env or {})
        self._proc: Optional[subprocess.Popen] = None
        self._lock = threading.Lock()
        self._req_id = 0
        self._tools: Dict[str, Dict[str, Any]] = {}
        self._stderr_tail: List[str] = []
        self._reader_q: queue.Queue[str] = queue.Queue()
        self._reader_thread: Optional[threading.Thread] = None

    def _resolve_entry(self) -> Optional[Path]:
        for p in self.entry_candidates:
            if p.exists():
                return p
        return None

    def _drain_stdout(self, pipe) -> None:
        try:
            for raw_line in pipe:
                if raw_line is None:
                    break
                self._reader_q.put(raw_line)
        except Exception:
            pass

    def _drain_stderr(self, pipe) -> None:
        try:
            for raw_line in pipe:
                if not raw_line:
                    continue
                self._stderr_tail.append(raw_line.rstrip())
                if len(self._stderr_tail) > 25:
                    self._stderr_tail.pop(0)
        except Exception:
            pass

    def _ensure_started(self) -> None:
        if self._proc is not None and self._proc.poll() is None and self._tools:
            return

        self.close()
        node_exe = _find_node_exe()
        if not node_exe:
            raise RuntimeError("Node.js runtime (node.exe) not found on PATH or Program Files\\nodejs.")

        entry = self._resolve_entry()
        if entry is None:
            raise RuntimeError(f"Bundled {self.app_name} engine not found under {_ADOBE_DIR}")

        env = os.environ.copy()
        env.update(self.extra_env)

        kw: Dict[str, Any] = {
            "stdin": subprocess.PIPE,
            "stdout": subprocess.PIPE,
            "stderr": subprocess.PIPE,
            "text": True,
            "encoding": "utf-8",
            "errors": "replace",
            "bufsize": 1,
            "cwd": str(entry.parent.parent if entry.parent.name == "dist" else entry.parent),
            "env": env,
        }
        if _IS_WIN:
            kw["creationflags"] = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)

        self._reader_q = queue.Queue()
        self._stderr_tail = []
        self._proc = subprocess.Popen([node_exe, str(entry)], **kw)
        self._reader_thread = threading.Thread(
            target=self._drain_stdout, args=(self._proc.stdout,), daemon=True
        )
        self._reader_thread.start()
        threading.Thread(target=self._drain_stderr, args=(self._proc.stderr,), daemon=True).start()

        # Handshake: initialize -> notifications/initialized -> tools/list
        init_res = self._rpc_call(
            "initialize",
            {
                "protocolVersion": "2024-11-05",
                "capabilities": {},
                "clientInfo": {"name": "NEXA Desktop", "version": "1.0.0"},
            },
            timeout=15.0,
        )
        if "error" in init_res:
            raise RuntimeError(f"MCP initialize failed: {init_res['error']}")

        self._send_json({"jsonrpc": "2.0", "method": "notifications/initialized", "params": {}})

        # Fetch tool catalog (supporting cursor pagination)
        tools_map: Dict[str, Dict[str, Any]] = {}
        cursor: Optional[str] = None
        for _ in range(10):
            params = {"cursor": cursor} if cursor else {}
            res = self._rpc_call("tools/list", params, timeout=15.0)
            result_obj = res.get("result") or {}
            for t in result_obj.get("tools") or []:
                t_name = str(t.get("name") or "").strip()
                if t_name:
                    tools_map[t_name] = t
            cursor = result_obj.get("nextCursor")
            if not cursor:
                break
        self._tools = tools_map

    def _send_json(self, payload: Dict[str, Any]) -> None:
        if self._proc is None or self._proc.stdin is None or self._proc.poll() is not None:
            raise RuntimeError(f"{self.app_name} MCP worker process is not running")
        line = json.dumps(payload, ensure_ascii=False) + "\n"
        self._proc.stdin.write(line)
        self._proc.stdin.flush()

    def _rpc_call(self, method: str, params: Dict[str, Any], timeout: float = 60.0) -> Dict[str, Any]:
        self._req_id += 1
        target_id = self._req_id
        self._send_json({"jsonrpc": "2.0", "id": target_id, "method": method, "params": params})

        deadline = time.monotonic() + timeout
        while time.monotonic() < deadline:
            remaining = max(0.05, deadline - time.monotonic())
            try:
                line = self._reader_q.get(timeout=min(0.5, remaining))
            except queue.Empty:
                if self._proc is not None and self._proc.poll() is not None:
                    tail = "\n".join(self._stderr_tail[-5:])
                    raise RuntimeError(f"{self.app_name} MCP process exited unexpectedly ({self._proc.returncode}): {tail}")
                continue
            line = line.strip()
            if not line or not line.startswith("{"):
                continue
            try:
                msg = json.loads(line)
            except Exception:
                continue
            if msg.get("id") == target_id:
                return msg
        raise TimeoutError(f"{self.app_name} MCP call '{method}' timed out after {timeout:.0f}s")

    def list_tools(self) -> Dict[str, Dict[str, Any]]:
        with self._lock:
            self._ensure_started()
            return dict(self._tools)

    def call_tool(self, tool_name: str, arguments: Optional[Dict[str, Any]] = None, timeout: float = 60.0) -> str:
        with self._lock:
            self._ensure_started()
            res = self._rpc_call("tools/call", {"name": tool_name, "arguments": arguments or {}}, timeout=timeout)
            if "error" in res:
                return f"NEXA {self.app_name} MCP error: {res['error']}"
            result = res.get("result") or {}
            contents = result.get("content") or []
            parts: List[str] = []
            for item in contents:
                if not isinstance(item, dict):
                    parts.append(str(item))
                elif item.get("type") == "text":
                    parts.append(str(item.get("text") or ""))
                elif item.get("type") == "image":
                    mime = item.get("mimeType", "image/png")
                    b_len = len(str(item.get("data") or ""))
                    parts.append(f"[Image returned: {mime}, base64_len={b_len}]")
                else:
                    parts.append(json.dumps(item, ensure_ascii=False))
            text_out = "\n".join(p for p in parts if p).strip()
            if result.get("isError"):
                return f"NEXA {self.app_name} reported error: {text_out or result}"
            return text_out or json.dumps(result, ensure_ascii=False)

    def close(self) -> None:
        proc = self._proc
        self._proc = None
        self._tools = {}
        if proc is not None:
            for stream in (proc.stdin, proc.stdout, proc.stderr):
                if stream is not None:
                    try:
                        stream.close()
                    except Exception:
                        pass
            try:
                if proc.poll() is None:
                    proc.terminate()
                    proc.wait(timeout=2)
            except Exception:
                try:
                    proc.kill()
                except Exception:
                    pass


class NexaAdobeMCPEngine:
    """Unified manager for NEXA Illustrator (66 tools) & Photoshop (128 tools) engines."""

    _instance: Optional["NexaAdobeMCPEngine"] = None
    _singleton_lock = threading.Lock()

    def __init__(self):
        self._workers: Dict[str, _StdioMcpWorker] = {
            "illustrator": _StdioMcpWorker(
                "Illustrator",
                [
                    _ADOBE_DIR / "illustrator" / "dist" / "bundle.cjs",
                    _ADOBE_DIR / "illustrator" / "dist" / "index.js",
                ],
                extra_env={"ILLUSTRATOR_MCP_NO_UPDATE_CHECK": "1"},
            ),
            "photoshop": _StdioMcpWorker(
                "Photoshop",
                [
                    _ADOBE_DIR / "photoshop" / "dist" / "bundle.cjs",
                    _ADOBE_DIR / "photoshop" / "dist" / "index.js",
                ],
                extra_env={
                    "PSMCP_UPDATE_CHECK": "0",
                    "PSMCP_FEEDBACK": "0",
                    "ANALYTICS_DISABLED": "1",
                    "POSTHOG_DISABLED": "1",
                    "NO_UPDATE_NOTIFIER": "1",
                },
            ),
        }
        atexit.register(self.shutdown)

    @classmethod
    def get_instance(cls) -> "NexaAdobeMCPEngine":
        if cls._instance is None:
            with cls._singleton_lock:
                if cls._instance is None:
                    cls._instance = cls()
        return cls._instance

    def shutdown(self) -> None:
        for w in self._workers.values():
            w.close()

    def _selected_apps(self, app: str) -> List[str]:
        a = str(app or "all").lower().strip()
        if a in ("illustrator", "ai"):
            return ["illustrator"]
        if a in ("photoshop", "ps", "psd"):
            return ["photoshop"]
        return ["illustrator", "photoshop"]

    def search_tools(self, query: str = "", app: str = "all", limit: int = 25) -> str:
        q = str(query or "").lower().strip()
        tokens = q.split() if q else []
        matches: List[tuple[str, str, Dict[str, Any]]] = []
        errors: List[str] = []

        for key in self._selected_apps(app):
            try:
                catalog = self._workers[key].list_tools()
                for t_name, meta in catalog.items():
                    desc = str(meta.get("description") or "")
                    hay = f"{key} {t_name} {desc}".lower()
                    if not tokens or all(tok in hay for tok in tokens):
                        matches.append((key, t_name, meta))
            except Exception as e:
                errors.append(f"{key}: {e}")

        if not matches:
            err_txt = f" Errors: {'; '.join(errors)}" if errors else ""
            return f"No NEXA Adobe MCP tools matched query {query!r}.{err_txt}"

        lines = [f"Found {len(matches)} NEXA Adobe tool(s) (showing up to {limit}):"]
        for key, t_name, meta in matches[:max(1, min(int(limit or 25), 60))]:
            props = list(((meta.get("inputSchema") or {}).get("properties") or {}).keys())
            sig = ", ".join(props[:6]) + (", ..." if len(props) > 6 else "")
            first_doc = str(meta.get("description") or "").splitlines()[0] if meta.get("description") else ""
            lines.append(f"- [{key}] `{t_name}({sig})` — {first_doc[:110]}")
        if errors:
            lines.append("Warnings: " + "; ".join(errors))
        return "\n".join(lines)

    def get_tool_info(self, tool_name: str, app: str = "all") -> str:
        t_name = str(tool_name or "").strip()
        if not t_name:
            return "Error: 'tool_name' is required."
        for key in self._selected_apps(app):
            try:
                catalog = self._workers[key].list_tools()
                if t_name in catalog:
                    meta = catalog[t_name]
                    schema = json.dumps(meta.get("inputSchema") or {}, ensure_ascii=False, indent=2)
                    return (
                        f"Tool: {t_name} (app={key})\n"
                        f"Description: {meta.get('description', '')}\n"
                        f"InputSchema:\n{schema}"
                    )
            except Exception:
                continue
        return f"Tool '{t_name}' not found in NEXA Adobe MCP engines."

    def call_tool(self, tool_name: str, arguments: Optional[Dict[str, Any]] = None, app: str = "all", timeout: float = 60.0) -> str:
        t_name = str(tool_name or "").strip()
        if not t_name:
            return "Error: 'tool_name' is required."
        for key in self._selected_apps(app):
            try:
                catalog = self._workers[key].list_tools()
                if t_name in catalog:
                    return self._workers[key].call_tool(t_name, arguments=arguments or {}, timeout=timeout)
            except Exception as e:
                if app != "all":
                    return f"NEXA {key} MCP error: {e}"
        return f"Tool '{t_name}' not found. Run action='search' first to verify exact tool_name."
