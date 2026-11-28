#!/usr/bin/env python3
"""Compatibility wrapper -> skills/paper-docx/scripts/docx_fix.py."""
import runpy
from pathlib import Path

runpy.run_path(
    str(Path(__file__).resolve().parents[1] / "skills" / "paper-docx" / "scripts" / "docx_fix.py"),
    run_name="__main__",
)
