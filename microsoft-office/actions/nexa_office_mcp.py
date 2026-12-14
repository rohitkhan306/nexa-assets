"""
actions/nexa_office_mcp.py — Unified NEXA Office Automation Action (152 Excel + 206 Word tools).

Exposes a single lightweight tool declaration to Gemini Live while giving instant
in-process access to Pivot Tables, Slicers, VBA Macros, Named Ranges, Snapshot Undo/Diff,
Word Live Tracked Changes, Comments, Mail Merge, Footnotes, and Native Ctrl+Z Undo.
"""
from __future__ import annotations

from typing import Any, Dict

from core.nexa_office_mcp import NexaOfficeMCPEngine


def nexa_office_mcp(
    parameters: dict,
    response=None,
    player=None,
    session_memory=None,
) -> str:
    params: Dict[str, Any] = parameters or {}
    action = str(params.get("action", "search")).lower().strip()
    suite = str(params.get("suite", "all")).lower().strip()
    tool_name = str(params.get("tool_name", "")).strip()
    query = str(params.get("query", "")).strip()
    arguments = params.get("arguments") or {}
    limit = int(params.get("limit", 25) or 25)

    engine = NexaOfficeMCPEngine.get_instance()

    if player:
        player.write_log(f"[NEXA Office Engine] {suite}:{action} {tool_name or query}")

    if action in ("search", "list", "discover"):
        return engine.search_tools(query=query, suite=suite, limit=limit)
    if action in ("info", "describe", "schema"):
        return engine.get_tool_info(tool_name=tool_name, suite=suite)
    if action in ("run", "call", "execute"):
        if not isinstance(arguments, dict):
            return "Error: 'arguments' must be an object/dict matching the tool's parameter names."
        return engine.call_tool(tool_name=tool_name, arguments=arguments, suite=suite)

    return f"Unknown action '{action}' for nexa_office_mcp. Use 'search', 'info', or 'run'."


TOOL = {
    "name": "nexa_office_mcp",
    "description": (
        "NEXA Advanced Office Engine with 358 built-in Python/COM tools (152 Excel + 206 Word): "
        "Use alongside `office_suite` for advanced tasks: "
        "Excel Pivot Tables (`create_pivot_table`), Slicers (`add_slicer`), VBA Macros (`run_vba`), "
        "Named Ranges, Snapshot Undo (`excel_undo`) & Diff (`excel_diff`), Live Sheet Screenshots; "
        "Word Open-Document Live Editing (`live_insert_text`, `live_replace_text`), Single-Step Ctrl+Z Undo, "
        "Tracked Changes/Revisions, Comments, Mail Merge, Footnotes, Column Layouts & Document Diff. "
        "Workflow: call action='search' with query='pivot' (or 'track', 'slicer', 'mail_merge', 'vba', 'undo') "
        "to find the exact tool_name and signature, then call action='run' with tool_name and arguments."
    ),
    "parameters": {
        "type": "OBJECT",
        "properties": {
            "action": {
                "type": "STRING",
                "description": "search (discover tools) | info (inspect exact parameters) | run (execute tool)",
            },
            "suite": {
                "type": "STRING",
                "description": "all | excel | word (default: all)",
            },
            "query": {
                "type": "STRING",
                "description": "Keyword search for action='search' e.g. 'pivot', 'slicer', 'track', 'undo', 'mail_merge'",
            },
            "tool_name": {
                "type": "STRING",
                "description": "Exact tool name returned by search for action='info' or action='run'",
            },
            "arguments": {
                "type": "OBJECT",
                "description": "Key-value parameters dictionary for the selected tool when action='run'",
            },
            "limit": {
                "type": "INTEGER",
                "description": "Max tools to return during search (default 25)",
            },
        },
        "required": ["action"],
    },
    "handler": nexa_office_mcp,
}
