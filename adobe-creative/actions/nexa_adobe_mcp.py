"""
actions/nexa_adobe_mcp.py — Unified NEXA Adobe Creative Engine (66 Illustrator + 128 Photoshop tools).

Connects NEXA Desktop to the compiled `core/nexa_adobe_suite/` engines via a lightweight
stdio JSON-RPC bridge without bloating Gemini Live's tool declarations.
"""
from __future__ import annotations

from typing import Any, Dict

from core.nexa_adobe_mcp import NexaAdobeMCPEngine


def nexa_adobe_mcp(
    parameters: dict,
    response=None,
    player=None,
    session_memory=None,
) -> str:
    params: Dict[str, Any] = parameters or {}
    action = str(params.get("action", "search")).lower().strip()
    app = str(params.get("app", "all")).lower().strip()
    tool_name = str(params.get("tool_name", "")).strip()
    query = str(params.get("query", "")).strip()
    arguments = params.get("arguments") or {}
    limit = int(params.get("limit", 25) or 25)
    timeout = float(params.get("timeout", 60.0) or 60.0)

    engine = NexaAdobeMCPEngine.get_instance()
    if player:
        player.write_log(f"[NEXA Adobe Engine] {app}:{action} {tool_name or query}")

    if action in ("search", "list", "discover"):
        return engine.search_tools(query=query, app=app, limit=limit)
    if action in ("info", "describe", "schema"):
        return engine.get_tool_info(tool_name=tool_name, app=app)
    if action in ("run", "call", "execute"):
        if not isinstance(arguments, dict):
            return "Error: 'arguments' must be a JSON object/dict matching the tool's InputSchema."
        return engine.call_tool(tool_name=tool_name, arguments=arguments, app=app, timeout=timeout)

    return f"Unknown action '{action}' for nexa_adobe_mcp. Use 'search', 'info', or 'run'."


TOOL = {
    "name": "nexa_adobe_mcp",
    "description": (
        "NEXA Advanced Adobe Creative Engine exposing 194 deep tools "
        "(66 Adobe Illustrator vector/preflight/crop-mark/overprint/contrast/SVG/swatch/dataset tools + "
        "128 Adobe Photoshop layer/mask/recipe/sticker-outline/passport/frequency-separation/generative tools). "
        "Use alongside `adobe_illustrator` and `adobe_photoshop`: first call action='search' with query "
        "(e.g. 'contrast', 'crop_marks', 'overprint', 'sticker', 'remove_background', 'passport', 'text') "
        "to inspect exact tool names/parameters, then call action='run' with tool_name and arguments."
    ),
    "parameters": {
        "type": "OBJECT",
        "properties": {
            "action": {
                "type": "STRING",
                "description": "search (list/filter tools) | info (inspect JSON schema) | run (execute tool)",
            },
            "app": {
                "type": "STRING",
                "description": "all | illustrator | photoshop (default: all)",
            },
            "query": {
                "type": "STRING",
                "description": "Keyword search for action='search' e.g. 'crop', 'contrast', 'sticker', 'layer'",
            },
            "tool_name": {
                "type": "STRING",
                "description": "Exact tool name returned by search for action='info' or action='run'",
            },
            "arguments": {
                "type": "OBJECT",
                "description": "Tool arguments object matching InputSchema when action='run'",
            },
            "limit": {
                "type": "INTEGER",
                "description": "Max tools returned during search (default 25)",
            },
        },
        "required": ["action"],
    },
    "handler": nexa_adobe_mcp,
}
