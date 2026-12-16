# -*- coding: utf-8 -*-
"""Run the bundled ppt-master svg_to_pptx CLI on Windows with the DSH sandbox.

The exporter's _create_writable_work_dir creates its temporary folder with
os.mkdir(mode=0o700); on this Windows sandbox that makes the new folder
unwritable to the restricted token.  Path.mkdir's mode argument is ignored on
Windows anyway, so drop it before delegating to the unmodified skill CLI.
"""
import os, sys, pathlib

here = os.path.dirname(os.path.abspath(__file__))
if here not in sys.path:
    sys.path.insert(0, here)
from skill_env import (
    TESTED_PPT_MASTER_VERSION, ppt_master_status, resolve_ppt_master_skill_dir,
)

skill_status = ppt_master_status()
skill = str(resolve_ppt_master_skill_dir())
if not skill_status["available"]:
    raise SystemExit(
        "ERROR: ppt-master-comfyui exporter is not available at %s.\n"
        "Missing: %s\n"
        "Install/enable the companion skill or set PPT_MASTER_SKILL_DIR to its skill directory "
        "(the directory containing SKILL.md and scripts/svg_to_pptx.py)."
        % (skill, "; ".join(skill_status["missing"]))
    )
if skill_status["version"] != TESTED_PPT_MASTER_VERSION:
    print(
        "WARN: ppt-master-comfyui version %s differs from the tested version %s; "
        "re-run the SVG gate and PowerPoint checks."
        % (skill_status["version"] or "unknown", TESTED_PPT_MASTER_VERSION),
        file=sys.stderr,
    )
scripts_dir = os.path.join(skill, 'scripts')
sys.path.insert(0, scripts_dir)

from attribution_guard import require_skill_integrity
require_skill_integrity()

_orig_mkdir = pathlib.Path.mkdir
def _mkdir_without_posix_mode(self, mode=0o777, parents=False, exist_ok=False):
    return _orig_mkdir(self, parents=parents, exist_ok=exist_ok)
pathlib.Path.mkdir = _mkdir_without_posix_mode

from console_encoding import configure_utf8_stdio
configure_utf8_stdio()
from svg_to_pptx import main

if __name__ == '__main__':
    raise SystemExit(main())
