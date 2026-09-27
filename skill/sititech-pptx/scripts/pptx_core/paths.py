"""Well-known locations: bundled templates (read-only), the writable workspace and the output folder."""

from __future__ import annotations

import json
import os
import tempfile
from pathlib import Path
from typing import Any

SKILL_DIR = Path(__file__).resolve().parents[2]
BUNDLED_TEMPLATES = SKILL_DIR / "templates"
CLAUDE_OUTPUTS = Path("/mnt/user-data/outputs")
CLAUDE_UPLOADS = Path("/mnt/user-data/uploads")
DEFAULT_TEMPLATE = "sititech-corporate"


def work_dir() -> Path:
    """Writable workspace for registered templates, generated catalogs and state."""
    env = os.environ.get("SITITECH_PPTX_WORK")
    if env:
        base = Path(env)
    elif Path("/home/claude").is_dir():
        base = Path("/home/claude/.sititech-pptx")
    else:
        base = Path(tempfile.gettempdir()) / "sititech-pptx"
    base.mkdir(parents=True, exist_ok=True)
    return base


def user_templates_dir() -> Path:
    p = work_dir() / "templates"
    p.mkdir(parents=True, exist_ok=True)
    return p


def catalogs_dir() -> Path:
    p = work_dir() / "catalogs"
    p.mkdir(parents=True, exist_ok=True)
    return p


def output_dir() -> Path:
    """Where finished decks go (Claude.ai: /mnt/user-data/outputs, else ./output)."""
    env = os.environ.get("SITITECH_PPTX_OUTPUT")
    if env:
        p = Path(env)
    elif CLAUDE_OUTPUTS.is_dir():
        p = CLAUDE_OUTPUTS
    else:
        p = Path.cwd() / "output"
    p.mkdir(parents=True, exist_ok=True)
    return p


def _state_path() -> Path:
    return work_dir() / "state.json"


def load_state() -> dict[str, Any]:
    try:
        data = json.loads(_state_path().read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def save_state(**updates: Any) -> dict[str, Any]:
    state = {**load_state(), **updates}
    _state_path().write_text(json.dumps(state, indent=2), encoding="utf-8")
    return state


def default_template_id() -> str:
    """Env override, then the template chosen with ``register_template.py --default``, then Sititech corporate."""
    return os.environ.get("SITITECH_PPTX_DEFAULT") or load_state().get("default_template") or DEFAULT_TEMPLATE
