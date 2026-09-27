"""Validate the skill folder and build dist/sititech-pptx.zip for upload to Claude.ai / Claude Desktop.

Usage: python tools/package_skill.py [--skip-tests]
"""

from __future__ import annotations

import argparse
import re
import subprocess
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SKILL = ROOT / "skill" / "sititech-pptx"
DIST = ROOT / "dist"
EXCLUDE_DIRS = {"__pycache__", ".pytest_cache", ".ruff_cache", "output"}
EXCLUDE_SUFFIX = {".pyc", ".pyo"}
EXCLUDE_NAMES = {"catalog.generated.json", ".DS_Store", "Thumbs.db"}
MAX_ZIP_MB = 30


def frontmatter(text: str) -> dict[str, str]:
    m = re.match(r"^---\n(.*?)\n---\n", text.replace("\r\n", "\n"), re.S)
    if not m:
        raise SystemExit("SKILL.md must start with YAML frontmatter (--- ... ---)")
    out = {}
    for line in m.group(1).splitlines():
        if ":" in line:
            k, v = line.split(":", 1)
            out[k.strip()] = v.strip()
    return out


def check() -> list[str]:
    problems = []
    fm = frontmatter((SKILL / "SKILL.md").read_text(encoding="utf-8"))
    name, desc = fm.get("name", ""), fm.get("description", "")
    if not re.fullmatch(r"[a-z0-9-]{1,64}", name):
        problems.append(f"name '{name}' must be lowercase letters, digits and hyphens (max 64)")
    if name in ("anthropic", "claude") or "anthropic" in name or "claude" in name:
        problems.append("name must not contain 'anthropic' or 'claude'")
    if not desc or len(desc) > 1024:
        problems.append(f"description must be 1-1024 chars (has {len(desc)})")
    if "<" in desc or ">" in desc:
        problems.append("description must not contain XML tags")
    body_lines = (SKILL / "SKILL.md").read_text(encoding="utf-8").count("\n")
    if body_lines > 500:
        problems.append(f"SKILL.md has {body_lines} lines; keep it under 500 and move detail to reference/")
    for ref in re.findall(r"\]\((reference/[^)]+)\)", (SKILL / "SKILL.md").read_text(encoding="utf-8")):
        if not (SKILL / ref).is_file():
            problems.append(f"SKILL.md links to missing file {ref}")
    for t in ("sititech-corporate", "sititech-dark", "sititech-light"):
        if not (SKILL / "templates" / t / "master.pptx").is_file():
            problems.append(f"missing bundled template {t}")
    return problems


def files() -> list[Path]:
    out = []
    for p in sorted(SKILL.rglob("*")):
        if not p.is_file():
            continue
        rel = p.relative_to(SKILL)
        if any(part in EXCLUDE_DIRS for part in rel.parts) or p.suffix in EXCLUDE_SUFFIX or p.name in EXCLUDE_NAMES:
            continue
        out.append(p)
    return out


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--skip-tests", action="store_true")
    args = ap.parse_args()
    problems = check()
    if problems:
        print("Skill check failed:\n  - " + "\n  - ".join(problems))
        raise SystemExit(1)
    if not args.skip_tests:
        rc = subprocess.run([sys.executable, "-m", "pytest", "-q"], cwd=ROOT).returncode
        if rc:
            raise SystemExit("tests failed; not packaging")
    DIST.mkdir(exist_ok=True)
    target = DIST / "sititech-pptx.zip"
    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as z:
        for p in files():
            z.write(p, Path("sititech-pptx") / p.relative_to(SKILL))
    mb = target.stat().st_size / 1024 / 1024
    print(f"built {target} ({mb:.1f} MB, {len(files())} files)")
    if mb > MAX_ZIP_MB:
        print(f"WARNING: zip is larger than {MAX_ZIP_MB} MB; upload may be rejected")


if __name__ == "__main__":
    main()
