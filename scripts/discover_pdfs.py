#!/usr/bin/env python3
"""Compatibility wrapper -> skills/paper-language/scripts/discover_pdfs.py."""
import runpy
from pathlib import Path

runpy.run_path(
    str(Path(__file__).resolve().parents[1] / "skills" / "paper-language" / "scripts" / "discover_pdfs.py"),
    run_name="__main__",
)
