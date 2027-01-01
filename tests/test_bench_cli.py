#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Lightweight CLI guard tests for benchmarks/run_bench.py and examples/make_demo_files.py."""
from __future__ import annotations

import subprocess
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parents[1]
BENCH_SCRIPT = REPO_ROOT / "benchmarks" / "run_bench.py"
DEMO_SCRIPT = REPO_ROOT / "examples" / "make_demo_files.py"
AUDIT_SCRIPT = REPO_ROOT / "scripts" / "docx_audit.py"
FIX_SCRIPT = REPO_ROOT / "scripts" / "docx_fix.py"
LINT_SCRIPT = REPO_ROOT / "scripts" / "lint_draft.py"


def _run(script: Path, *args: str) -> subprocess.CompletedProcess[str]:
    return subprocess.run(
        [sys.executable, str(script), *args],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        check=False,
    )


def test_run_bench_help_and_bad_args(tmp_path: Path):
    res_help = _run(BENCH_SCRIPT, "--help")
    assert res_help.returncode == 0, res_help.stderr
    assert "Examples:" in res_help.stdout

    res_bad_rep = _run(BENCH_SCRIPT, "--repeats", "0")
    assert res_bad_rep.returncode == 2
    assert "Traceback" not in res_bad_rep.stderr

    res_bad_flag = _run(BENCH_SCRIPT, "--unknown-flag")
    assert res_bad_flag.returncode == 2
    assert "Traceback" not in res_bad_flag.stderr

    blocker = tmp_path / "not_a_dir.txt"
    blocker.write_text("x", encoding="utf-8")
    res_bad_out = _run(BENCH_SCRIPT, "--out-dir", str(blocker))
    assert res_bad_out.returncode == 2
    assert "Traceback" not in res_bad_out.stderr


def test_make_demo_files_help_and_end_to_end_smoke(tmp_path: Path):
    res_help = _run(DEMO_SCRIPT, "--help")
    assert res_help.returncode == 0, res_help.stderr
    assert "Examples:" in res_help.stdout

    out_dir = tmp_path / "demo"
    res_gen = _run(DEMO_SCRIPT, "--out-dir", str(out_dir))
    assert res_gen.returncode == 0, res_gen.stderr
    demo_docx = out_dir / "demo_paper.docx"
    demo_draft = out_dir / "demo_draft.md"
    assert demo_docx.is_file()
    assert demo_draft.is_file()

    assert _run(AUDIT_SCRIPT, str(demo_docx)).returncode == 0
    assert _run(
        FIX_SCRIPT,
        str(demo_docx),
        "--backup-dir",
        str(out_dir / "bak"),
        "--preset",
        "p1",
        "--fix-encoding",
        "--fix-cjk-spacing",
        "--fix-provenance",
        "--author",
        "Demo Author",
        "--yes",
    ).returncode == 0
    assert _run(AUDIT_SCRIPT, str(demo_docx)).returncode == 0
    assert _run(LINT_SCRIPT, str(demo_draft)).returncode == 0

    blocker = tmp_path / "blocker.txt"
    blocker.write_text("x", encoding="utf-8")
    res_bad = _run(DEMO_SCRIPT, "--out-dir", str(blocker))
    assert res_bad.returncode == 2
    assert "Traceback" not in res_bad.stderr
