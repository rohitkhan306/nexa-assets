"""Default configuration values, overridable via environment variables."""

import os

DEFAULT_AUTHOR = os.environ.get("NEXA_OFFICE_AUTHOR", os.environ.get("MCP_AUTHOR", "NEXA AI"))
DEFAULT_INITIALS = os.environ.get("NEXA_OFFICE_INITIALS", os.environ.get("MCP_AUTHOR_INITIALS", "NX"))
