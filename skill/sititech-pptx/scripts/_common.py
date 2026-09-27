"""Shared CLI helpers: import path, dependency check, JSON output."""

from __future__ import annotations

import json
import sys
from pathlib import Path
from typing import Any

SCRIPTS = Path(__file__).resolve().parent
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))

REQUIRED = {"pptx": "python-pptx", "pydantic": "pydantic", "PIL": "pillow", "lxml": "lxml"}


def require(extra: dict[str, str] | None = None) -> None:
    """Exit with an actionable message if a required package is missing."""
    missing = []
    for mod, pkg in {**REQUIRED, **(extra or {})}.items():
        try:
            __import__(mod)
        except ImportError:
            missing.append(pkg)
    if missing:
        emit({"status": "error", "error": f"missing packages: {', '.join(missing)}",
              "fix": f"pip install {' '.join(missing)} --break-system-packages"})  # fmt: skip
        sys.exit(2)


def emit(data: Any) -> None:
    """Print JSON to stdout (UTF-8 safe on every platform)."""
    text = json.dumps(data, indent=1, ensure_ascii=False, default=str)
    try:
        sys.stdout.write(text + "\n")
    except UnicodeEncodeError:
        sys.stdout.buffer.write((text + "\n").encode("utf-8"))


def load_json(path_or_dash: str) -> Any:
    if path_or_dash == "-":
        return json.loads(sys.stdin.read())
    return json.loads(Path(path_or_dash).read_text(encoding="utf-8"))
