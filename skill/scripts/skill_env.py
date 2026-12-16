# -*- coding: utf-8 -*-
"""Resolve optional companion resources without importing them at module load."""
from __future__ import annotations

import os
import re
from pathlib import Path

# The exporter integration in v0.1.1 was exercised with this release.
# A different version is reported as a warning, not a hard failure.
TESTED_PPT_MASTER_VERSION = "6.10.0"


def resolve_ppt_master_skill_dir() -> Path:
    """Return the configured ppt-master-comfyui skill directory (it may not exist)."""
    override = os.environ.get("PPT_MASTER_SKILL_DIR")
    if override:
        return Path(os.path.expanduser(override))
    return Path.home() / ".dsh" / "skills" / "ppt-master-comfyui"


def read_ppt_master_version(skill_dir: Path) -> str | None:
    """Read metadata.version from SKILL.md without a YAML dependency."""
    skill_file = Path(skill_dir) / "SKILL.md"
    try:
        lines = skill_file.read_text(encoding="utf-8").splitlines()
    except OSError:
        return None
    in_metadata = False
    for line in lines:
        if re.match(r"^metadata:\s*$", line):
            in_metadata = True
            continue
        if in_metadata:
            if line and not line.startswith((" ", "\t")):
                break
            match = re.search(r"^\s+version:\s*[\"']?([^\"'\s#]+)", line)
            if match:
                return match.group(1)
    return None


def ppt_master_status() -> dict:
    skill_dir = resolve_ppt_master_skill_dir()
    required = (
        skill_dir / "SKILL.md",
        skill_dir / "scripts" / "svg_to_pptx.py",
        skill_dir / "scripts" / "attribution_guard.py",
    )
    missing = [str(p) for p in required if not p.is_file()]
    return {
        "configured_dir": str(skill_dir),
        "available": not missing,
        "missing": missing,
        "version": read_ppt_master_version(skill_dir),
        "tested_version": TESTED_PPT_MASTER_VERSION,
    }
