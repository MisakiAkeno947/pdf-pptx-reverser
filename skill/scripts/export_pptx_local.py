# -*- coding: utf-8 -*-
"""Run the bundled ppt-master svg_to_pptx CLI on Windows with the DSH sandbox.

The exporter's _create_writable_work_dir creates its temporary folder with
os.mkdir(mode=0o700); on this Windows sandbox that makes the new folder
unwritable to the restricted token.  Path.mkdir's mode argument is ignored on
Windows anyway, so drop it before delegating to the unmodified skill CLI.
"""
import os, sys, pathlib

here = os.path.dirname(os.path.abspath(__file__))
default_skill = os.path.normpath(os.path.join(here, '..', '..', '..', '..', '..', '.dsh', 'skills', 'ppt-master-comfyui'))
skill = os.environ.get('PPT_MASTER_SKILL_DIR', os.path.expanduser('~/.dsh/skills/ppt-master-comfyui'))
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
