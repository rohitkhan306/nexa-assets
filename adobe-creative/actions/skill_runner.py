"""
actions/skill_runner.py — Connects NEXA's Modular `skills/` (`SKILL.md`) to live Gemini actions.

Supports discovering skills (including `ppt_master` for DrawingML PPTX generation),
reading full `SKILL.md` instructions & bundled script paths, and executing `run.py` / `handler.py`.
"""
from __future__ import annotations

import json
from pathlib import Path
from typing import Any, Dict

from core.nexa_skill_loader import NexaSkillLoader


_LOADER: NexaSkillLoader | None = None


def _get_loader() -> NexaSkillLoader:
    global _LOADER
    if _LOADER is None:
        _LOADER = NexaSkillLoader()
    return _LOADER


def nexa_skill(
    parameters: dict,
    response=None,
    player=None,
    session_memory=None,
) -> str:
    params: Dict[str, Any] = parameters or {}
    action = str(params.get("action", "list")).lower().strip()
    skill_name = str(params.get("skill_name", "")).strip()
    query = str(params.get("query", "")).lower().strip()
    skill_params = params.get("parameters") or {}

    loader = _get_loader()
    if action in ("reload", "refresh"):
        loader.discover_skills()
        return f"Reloaded {len(loader.list_skills())} modular skill(s)."

    if action in ("list", "search"):
        skills = loader.list_skills()
        if query:
            skills = [
                s for s in skills
                if query in s["name"].lower() or query in s["description"].lower() or query in s.get("when_to_use", "").lower()
            ]
        if not skills:
            return f"No modular skills found matching {query!r}."
        lines = [f"Available NEXA Skills ({len(skills)}):"]
        for s in skills[:40]:
            lines.append(f"- `{s['name']}`: {s['description'][:140]}")
        return "\n".join(lines)

    if action in ("read", "inspect", "guide"):
        rec = loader.get_skill(skill_name)
        if not rec:
            return f"Skill '{skill_name}' not found. Call action='list' to see available skills."
        scripts_dir = rec.skill_dir / "scripts"
        script_list = []
        if scripts_dir.exists():
            script_list = [str(p.relative_to(rec.skill_dir)) for p in sorted(scripts_dir.rglob("*.py"))[:30]]
        parts = [
            f"=== NEXA Skill: {rec.name} ===",
            f"Directory: {rec.skill_dir}",
            f"Description: {rec.description}",
        ]
        if script_list:
            parts.append("Bundled Python Scripts:\n- " + "\n- ".join(script_list))
        parts.append("Instructions (`SKILL.md`):\n" + rec.instructions[:8000])
        return "\n\n".join(parts)

    if action in ("run", "execute"):
        res = loader.execute_skill(skill_name, parameters=skill_params if isinstance(skill_params, dict) else {})
        return json.dumps(res, ensure_ascii=False, indent=2)

    return f"Unknown action '{action}' for nexa_skill. Use 'list', 'read', or 'run'."


TOOL = {
    "name": "nexa_skill",
    "description": (
        "Discover, read, and execute modular NEXA skills from `skills/` (including `ppt_master` for converting "
        "PDF/DOCX/URL/Markdown into DrawingML editable `.pptx` presentations with templates & workflows). "
        "Use action='list' to browse skills, action='read' with skill_name='ppt_master' to get full workflow "
        "instructions & script paths, or action='run' to execute a skill's handler."
    ),
    "parameters": {
        "type": "OBJECT",
        "properties": {
            "action": {
                "type": "STRING",
                "description": "list | read | run | reload",
            },
            "skill_name": {
                "type": "STRING",
                "description": "Skill folder/name e.g. 'ppt_master'",
            },
            "query": {
                "type": "STRING",
                "description": "Optional filter keyword when action='list'",
            },
            "parameters": {
                "type": "OBJECT",
                "description": "Optional parameters dict when action='run'",
            },
        },
        "required": ["action"],
    },
    "handler": nexa_skill,
}
