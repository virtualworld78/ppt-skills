#!/usr/bin/env python3
"""Check that the sandbox has everything the skill needs. Run once per conversation if anything fails.

Usage: python check_env.py
"""

from __future__ import annotations

import importlib
import platform
import shutil
import sys

from _common import emit

PACKAGES = {
    "pptx": ("python-pptx", True),
    "pydantic": ("pydantic", True),
    "PIL": ("pillow", True),
    "lxml": ("lxml", True),
    "matplotlib": ("matplotlib", True),
    "openpyxl": ("openpyxl", False),
    "pypdfium2": ("pypdfium2", False),
    "pypdf": ("pypdf", False),
}


def main() -> None:
    from pptx_core import paths
    from pptx_core.preview import find_soffice

    pkgs, missing_required = {}, []
    for mod, (pkg, required) in PACKAGES.items():
        try:
            m = importlib.import_module(mod)
            pkgs[pkg] = getattr(m, "__version__", "ok")
        except ImportError:
            pkgs[pkg] = None
            if required:
                missing_required.append(pkg)
    tools = {"soffice": find_soffice(), "pdftoppm": shutil.which("pdftoppm"), "pdftotext": shutil.which("pdftotext")}
    ok = not missing_required
    out = {
        "status": "ok" if ok else "missing",
        "python": sys.version.split()[0],
        "platform": platform.platform(),
        "packages": pkgs,
        "tools": tools,
        "paths": {
            "skill": str(paths.SKILL_DIR),
            "work": str(paths.work_dir()),
            "output": str(paths.output_dir()),
            "uploads_exists": paths.CLAUDE_UPLOADS.is_dir(),
        },
        "previews": "available" if tools["soffice"] else "unavailable (no LibreOffice): skip visual QA",
    }
    if missing_required:
        out["fix"] = f"pip install {' '.join(missing_required)} --break-system-packages"
    if pkgs.get("pydantic") and not str(pkgs["pydantic"]).startswith("2"):
        out["status"] = "missing"
        out["fix"] = "pip install 'pydantic>=2' --break-system-packages"
    emit(out)


if __name__ == "__main__":
    main()
