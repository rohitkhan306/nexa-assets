"""
core/nexa_office_mcp.py — NEXA In-Process Office Engine Bridge (Excel 152 + Word 206 tools).

Loads the bundled `core/nexa_office_suite/excel_mcp` and `word_document_server`
modules in-process with zero external MCP daemon overhead and zero Gemini Live schema bloat.
"""
from __future__ import annotations

import asyncio
import inspect
import json
import os
import sys
import threading
import types
from contextlib import contextmanager
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional

_BASE_DIR = Path(sys.executable).parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent.parent
_SUITE_DIR = _BASE_DIR / "core" / "nexa_office_suite"
_IS_WIN = sys.platform == "win32"


@contextmanager
def _com_scope():
    com_mod = None
    inited = False
    if _IS_WIN:
        try:
            import pythoncom  # type: ignore
            com_mod = pythoncom
            pythoncom.CoInitialize()
            inited = True
        except Exception:
            pass
    try:
        yield
    finally:
        if inited and com_mod is not None:
            try:
                com_mod.CoUninitialize()
            except Exception:
                pass


class _NexaToolEntry:
    __slots__ = ("name", "func", "title", "description", "signature", "suite")

    def __init__(self, name: str, func: Callable[..., Any], suite: str, title: str = "", description: str = ""):
        self.name = name
        self.func = func
        self.suite = suite
        self.title = title or name
        self.description = (description or inspect.getdoc(func) or "").strip()
        try:
            self.signature = str(inspect.signature(func))
        except Exception:
            self.signature = "(*args, **kwargs)"


class _NexaFastMCPShim:
    """Drop-in lightweight FastMCP replacement capturing @mcp.tool / mcp.tool()(fn) in-process."""

    def __init__(self, name: str = "NEXA", instructions: str = "", **kwargs):
        self.name = name
        self.instructions = instructions
        self._registered: Dict[str, _NexaToolEntry] = {}
        self._suite_label = "excel" if "excel" in str(name).lower() else "word"

    def tool(self, name: Optional[str] = None, description: Optional[str] = None, annotations: Any = None, **kwargs):
        title = getattr(annotations, "title", "") if annotations is not None else ""

        def _decorator(fn: Callable[..., Any]):
            t_name = str(name or getattr(fn, "__name__", "")).strip()
            if t_name:
                self._registered[t_name] = _NexaToolEntry(
                    name=t_name,
                    func=fn,
                    suite=self._suite_label,
                    title=str(title or t_name),
                    description=str(description or inspect.getdoc(fn) or ""),
                )
            return fn

        return _decorator

    def run(self, *args, **kwargs):
        pass


def _ensure_suite_imports_and_shims() -> None:
    """Ensure core/nexa_office_suite is on sys.path and lightweight FastMCP/dotenv shims exist if uninstalled."""
    suite_str = str(_SUITE_DIR)
    if _SUITE_DIR.exists() and suite_str not in sys.path:
        sys.path.insert(0, suite_str)

    if "dotenv" not in sys.modules:
        try:
            import dotenv  # noqa: F401
        except ImportError:
            dotenv_mod = types.ModuleType("dotenv")
            dotenv_mod.load_dotenv = lambda *a, **kw: False
            sys.modules["dotenv"] = dotenv_mod

    # Always provide lightweight in-process FastMCP shim when fastmcp is absent (or reuse clean shim)
    if "fastmcp" not in sys.modules:
        try:
            import fastmcp  # noqa: F401
        except ImportError:
            fm_mod = types.ModuleType("fastmcp")
            fm_mod.FastMCP = _NexaFastMCPShim
            sys.modules["fastmcp"] = fm_mod

    if "mcp.types" not in sys.modules:
        try:
            import mcp.types  # noqa: F401
        except ImportError:
            mcp_pkg = sys.modules.get("mcp") or types.ModuleType("mcp")
            mcp_types = types.ModuleType("mcp.types")

            class ToolAnnotations:
                def __init__(self, **kwargs):
                    for k, v in kwargs.items():
                        setattr(self, k, v)

            mcp_types.ToolAnnotations = ToolAnnotations
            mcp_pkg.types = mcp_types
            sys.modules["mcp"] = mcp_pkg
            sys.modules["mcp.types"] = mcp_types


def _extract_tools_from_mcp_obj(mcp_obj: Any, suite: str) -> Dict[str, _NexaToolEntry]:
    """Extract registered callables whether backed by _NexaFastMCPShim or real FastMCP."""
    if isinstance(mcp_obj, _NexaFastMCPShim):
        return dict(mcp_obj._registered)

    out: Dict[str, _NexaToolEntry] = {}
    # Real FastMCP 2.x stores tools in _tool_manager._tools
    tm = getattr(mcp_obj, "_tool_manager", None)
    raw_tools = getattr(tm, "_tools", None) if tm is not None else None
    if isinstance(raw_tools, dict):
        for t_name, t_obj in raw_tools.items():
            fn = getattr(t_obj, "fn", None)
            if callable(fn):
                out[t_name] = _NexaToolEntry(
                    name=t_name,
                    func=fn,
                    suite=suite,
                    title=str(getattr(t_obj, "title", "") or t_name),
                    description=str(getattr(t_obj, "description", "") or inspect.getdoc(fn) or ""),
                )
    return out


class NexaOfficeMCPEngine:
    """Lazy singleton manager for NEXA's bundled Excel (152) and Word (206) automation tools."""

    _instance: Optional["NexaOfficeMCPEngine"] = None
    _lock = threading.Lock()

    def __init__(self):
        self._excel_tools: Dict[str, _NexaToolEntry] = {}
        self._word_tools: Dict[str, _NexaToolEntry] = {}
        self._loaded_suites: set[str] = set()
        self._load_errors: Dict[str, str] = {}

    @classmethod
    def get_instance(cls) -> "NexaOfficeMCPEngine":
        if cls._instance is None:
            with cls._lock:
                if cls._instance is None:
                    cls._instance = cls()
        return cls._instance

    def _ensure_loaded(self, suite: str = "all") -> None:
        want = str(suite or "all").lower().strip()
        with self._lock:
            _ensure_suite_imports_and_shims()

            if want in ("all", "excel") and "excel" not in self._loaded_suites:
                try:
                    import excel_mcp.main as excel_main  # type: ignore
                    self._excel_tools = _extract_tools_from_mcp_obj(excel_main.mcp, "excel")
                    self._loaded_suites.add("excel")
                except Exception as e:
                    self._load_errors["excel"] = str(e)

            if want in ("all", "word") and "word" not in self._loaded_suites:
                try:
                    from fastmcp import FastMCP  # type: ignore
                    from word_document_server.tool_registry import register_all_tools  # type: ignore
                    word_mcp = FastMCP("NEXA Word Engine")
                    register_all_tools(word_mcp)
                    self._word_tools = _extract_tools_from_mcp_obj(word_mcp, "word")
                    self._loaded_suites.add("word")
                except Exception as e:
                    self._load_errors["word"] = str(e)

    def _pool_for(self, suite: str = "all") -> Dict[str, _NexaToolEntry]:
        s = str(suite or "all").lower().strip()
        self._ensure_loaded(s)
        if s == "excel":
            return self._excel_tools
        if s == "word":
            return self._word_tools
        merged = dict(self._word_tools)
        merged.update(self._excel_tools)
        return merged

    def search_tools(self, query: str = "", suite: str = "all", limit: int = 25) -> str:
        pool = self._pool_for(suite)
        q = str(query or "").lower().strip()
        matches: List[_NexaToolEntry] = []
        for entry in pool.values():
            hay = f"{entry.suite} {entry.name} {entry.title} {entry.description}".lower()
            if not q or all(tok in hay for tok in q.split()):
                matches.append(entry)
        if not matches:
            err_note = f" (Load errors: {self._load_errors})" if self._load_errors else ""
            return f"No NEXA Office tools matched query {query!r} in suite '{suite}'.{err_note}"

        lines = [f"Found {len(matches)} tool(s) in NEXA Office Engine (showing up to {limit}):"]
        for entry in matches[:max(1, min(int(limit or 25), 60))]:
            first_doc = (entry.description.splitlines()[0] if entry.description else "").strip()
            lines.append(f"- [{entry.suite}] `{entry.name}{entry.signature}` — {first_doc[:110]}")
        return "\n".join(lines)

    def get_tool_info(self, tool_name: str, suite: str = "all") -> str:
        pool = self._pool_for(suite)
        entry = pool.get(str(tool_name or "").strip())
        if not entry:
            return f"Tool '{tool_name}' not found in NEXA Office Engine."
        return (
            f"Tool: {entry.name} (suite={entry.suite})\n"
            f"Signature: {entry.name}{entry.signature}\n"
            f"Description:\n{entry.description}"
        )

    def call_tool(self, tool_name: str, arguments: Optional[Dict[str, Any]] = None, suite: str = "all") -> str:
        t_name = str(tool_name or "").strip()
        if not t_name:
            return "Error: 'tool_name' is required."
        pool = self._pool_for(suite)
        entry = pool.get(t_name)
        if not entry:
            return f"Error: Tool '{t_name}' not found. Run action='search' first to verify exact tool_name."

        args = dict(arguments or {})
        with _com_scope():
            try:
                res = entry.func(**args)
                if inspect.isawaitable(res):
                    try:
                        loop = asyncio.get_running_loop()
                        if loop.is_running():
                            # Run coroutine on a dedicated worker thread if loop is active
                            box: Dict[str, Any] = {}
                            def _runner():
                                box["val"] = asyncio.run(res)
                            t = threading.Thread(target=_runner)
                            t.start()
                            t.join(timeout=60)
                            res = box.get("val", "Timed out executing async tool.")
                        else:
                            res = asyncio.run(res)
                    except RuntimeError:
                        res = asyncio.run(res)
                if isinstance(res, (dict, list)):
                    return json.dumps(res, ensure_ascii=False, indent=2)
                return str(res)
            except Exception as e:
                return f"NEXA Office tool '{t_name}' error: {e}"
