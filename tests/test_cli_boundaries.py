#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""CLI boundary, error-handling, and wrapper smoke tests for all 6 draftgauge scripts."""
import json
import subprocess
import sys
from pathlib import Path

from docx import Document
import pytest

REPO_ROOT = Path(__file__).resolve().parents[1]
SCRIPTS_DIR = REPO_ROOT / "scripts"
ALL_WRAPPERS = [
    "discover_pdfs.py",
    "corpus_stats.py",
    "lint_draft.py",
    "diff_revisions.py",
    "docx_audit.py",
    "docx_fix.py",
]


def _run(script_name: str, *args: str) -> subprocess.CompletedProcess:
    return subprocess.run(
        [sys.executable, str(SCRIPTS_DIR / script_name), *args],
        capture_output=True,
        text=True,
        encoding="utf-8",
        check=False,
    )


def _assert_clean_error(res: subprocess.CompletedProcess, expected_rc: int = 1) -> None:
    assert res.returncode == expected_rc, f"rc={res.returncode}, stdout={res.stdout!r}, stderr={res.stderr!r}"
    assert "Traceback (most recent call last)" not in res.stderr
    assert "Traceback (most recent call last)" not in res.stdout
    assert res.stderr.strip(), "Expected a clear error message on stderr"


def _has_pdf_backend() -> bool:
    try:
        import fitz  # noqa: F401
        return True
    except ImportError:
        pass
    try:
        import pypdf  # noqa: F401
        return True
    except ImportError:
        return False


@pytest.mark.parametrize("script_name", ALL_WRAPPERS)
def test_wrapper_help_smoke(script_name: str):
    res = _run(script_name, "--help")
    assert res.returncode == 0, res.stderr
    assert "usage:" in res.stdout.lower()
    assert "Examples:" in res.stdout


def test_discover_pdfs_boundaries(tmp_path: Path):
    _assert_clean_error(_run("discover_pdfs.py", str(tmp_path / "missing_dir")))

    a_file = tmp_path / "not_a_dir.txt"
    a_file.write_text("hi", encoding="utf-8")
    _assert_clean_error(_run("discover_pdfs.py", str(a_file)))

    _assert_clean_error(_run("discover_pdfs.py", "--zotero-collection", "NoSuchCollection", "--zotero-dir", str(tmp_path)))

    # --out inside a regular file path fails cleanly
    _assert_clean_error(_run("discover_pdfs.py", "--auto", "--out", str(a_file / "report.txt")))

    # --out into a nested new directory succeeds
    nested_out = tmp_path / "nested" / "sub" / "auto.json"
    res_ok = _run("discover_pdfs.py", "--auto", "--json", "--out", str(nested_out))
    assert res_ok.returncode == 0, res_ok.stderr
    assert nested_out.is_file()
    assert isinstance(json.loads(nested_out.read_text(encoding="utf-8")), dict)

    if _has_pdf_backend():
        empty_dir = tmp_path / "empty_pdfs"
        empty_dir.mkdir()
        _assert_clean_error(_run("discover_pdfs.py", str(empty_dir), "--exclude-pattern", "[unclosed"))


def test_corpus_stats_boundaries(tmp_path: Path):
    a_file = tmp_path / "blocker.txt"
    a_file.write_text("hi", encoding="utf-8")

    if not _has_pdf_backend():
        pytest.skip("PDF backend (PyMuPDF or pypdf) not installed")

    _assert_clean_error(_run("corpus_stats.py", str(tmp_path / "missing_dir")))
    _assert_clean_error(_run("corpus_stats.py", str(a_file)))
    _assert_clean_error(_run("corpus_stats.py", "--file-list", str(tmp_path / "missing.json")))

    bad_json = tmp_path / "bad.json"
    bad_json.write_text("{not valid json", encoding="utf-8")
    res_bad = _run("corpus_stats.py", "--file-list", str(bad_json))
    _assert_clean_error(res_bad)
    assert "Invalid --file-list" in res_bad.stderr

    for idx, payload in enumerate(["[]", "{}", '{"valid_paths": "not_a_list"}', '{"recommended_sample": [{}]}']):
        fp = tmp_path / f"schema_{idx}.json"
        fp.write_text(payload, encoding="utf-8")
        res_s = _run("corpus_stats.py", "--file-list", str(fp))
        _assert_clean_error(res_s)
        assert "Invalid --file-list" in res_s.stderr

    empty_txt = tmp_path / "empty.txt"
    empty_txt.write_text("", encoding="utf-8")
    res_empty = _run("corpus_stats.py", "--file-list", str(empty_txt), "--json")
    assert res_empty.returncode == 0, res_empty.stderr
    assert json.loads(res_empty.stdout)["valid_papers"] == 0

    _assert_clean_error(_run("corpus_stats.py", "--file-list", str(empty_txt), "--exclude-pattern", "[unclosed"))
    _assert_clean_error(_run("corpus_stats.py", "--file-list", str(empty_txt), "--out", str(a_file / "stats.md")))
    _assert_clean_error(_run("corpus_stats.py", "--file-list", str(empty_txt), "--lexicon-out", str(a_file / "lex.json")))


def test_lint_draft_boundaries(tmp_path: Path):
    _assert_clean_error(_run("lint_draft.py", str(tmp_path / "missing.md")))

    bad_ext = tmp_path / "paper.pdf"
    bad_ext.write_bytes(b"%PDF-1.4")
    _assert_clean_error(_run("lint_draft.py", str(bad_ext)))

    empty_md = tmp_path / "empty.md"
    empty_md.write_text("", encoding="utf-8")
    res_empty = _run("lint_draft.py", str(empty_md), "--json")
    assert res_empty.returncode == 0, res_empty.stderr
    assert json.loads(res_empty.stdout)["telemetry"]["units_scanned"] == 0

    corrupt_docx = tmp_path / "corrupt.docx"
    corrupt_docx.write_bytes(b"not a zip file")
    _assert_clean_error(_run("lint_draft.py", str(corrupt_docx)))

    _assert_clean_error(_run("lint_draft.py", str(empty_md), "--lexicon", str(tmp_path / "missing_lex.json")))

    bad_lex = tmp_path / "bad_lex.json"
    bad_lex.write_text("{bad json", encoding="utf-8")
    _assert_clean_error(_run("lint_draft.py", str(empty_md), "--lexicon", str(bad_lex)))

    list_lex = tmp_path / "list_lex.json"
    list_lex.write_text("[]", encoding="utf-8")
    _assert_clean_error(_run("lint_draft.py", str(empty_md), "--lexicon", str(list_lex)))

    _assert_clean_error(_run("lint_draft.py", str(empty_md), "--out", str(empty_md / "report.md")))


def test_diff_revisions_boundaries(tmp_path: Path):
    empty_a = tmp_path / "a.md"
    empty_b = tmp_path / "b.md"
    empty_a.write_text("", encoding="utf-8")
    empty_b.write_text("", encoding="utf-8")

    _assert_clean_error(_run("diff_revisions.py", str(tmp_path / "missing.md"), str(empty_b)))
    _assert_clean_error(_run("diff_revisions.py", str(empty_a), str(tmp_path / "missing.md")))

    res_empty = _run("diff_revisions.py", str(empty_a), str(empty_b), "--json")
    assert res_empty.returncode == 0, res_empty.stderr
    assert json.loads(res_empty.stdout)["meta"]["total_items"] == 0

    corrupt_docx = tmp_path / "corrupt.docx"
    corrupt_docx.write_bytes(b"not a docx")
    _assert_clean_error(_run("diff_revisions.py", str(corrupt_docx), str(empty_b)))

    _assert_clean_error(_run("diff_revisions.py", str(empty_a), str(empty_b), "--out", str(empty_a / "diff.md")))


def test_docx_audit_boundaries(tmp_path: Path):
    _assert_clean_error(_run("docx_audit.py", str(tmp_path / "missing.docx")))

    empty_dir = tmp_path / "empty_dir"
    empty_dir.mkdir()
    _assert_clean_error(_run("docx_audit.py", str(empty_dir)))

    zero_docx = tmp_path / "zero.docx"
    zero_docx.write_bytes(b"")
    _assert_clean_error(_run("docx_audit.py", str(zero_docx)))

    corrupt_docx = tmp_path / "corrupt.docx"
    corrupt_docx.write_bytes(b"PK\x03\x04broken")
    _assert_clean_error(_run("docx_audit.py", str(corrupt_docx)))

    valid_empty = tmp_path / "valid_empty.docx"
    Document().save(str(valid_empty))
    res_ok = _run("docx_audit.py", str(valid_empty), "--json")
    assert res_ok.returncode == 0, res_ok.stderr
    assert json.loads(res_ok.stdout)["format"]["package"]["paragraphs"] == 0

    blocker = tmp_path / "blocker.txt"
    blocker.write_text("hi", encoding="utf-8")
    _assert_clean_error(_run("docx_audit.py", str(valid_empty), "--out", str(blocker / "audit.txt")))


def test_docx_fix_boundaries(tmp_path: Path):
    valid_empty = tmp_path / "valid_empty.docx"
    Document().save(str(valid_empty))

    # Missing required --backup-dir and invalid --preset exit cleanly via argparse (rc=2)
    _assert_clean_error(_run("docx_fix.py", str(valid_empty)), expected_rc=2)
    _assert_clean_error(
        _run("docx_fix.py", str(valid_empty), "--backup-dir", str(tmp_path / "bak"), "--preset", "p9"),
        expected_rc=2,
    )

    bak = tmp_path / "bak_err"
    _assert_clean_error(_run("docx_fix.py", str(tmp_path / "missing.docx"), "--backup-dir", str(bak)))

    a_dir = tmp_path / "some_dir"
    a_dir.mkdir()
    _assert_clean_error(_run("docx_fix.py", str(a_dir), "--backup-dir", str(bak)))

    corrupt_docx = tmp_path / "corrupt.docx"
    corrupt_docx.write_bytes(b"not a valid docx")
    _assert_clean_error(_run("docx_fix.py", str(corrupt_docx), "--backup-dir", str(bak)))
    assert not (bak / "corrupt.docx").exists(), "Should not back up unreadable corrupt input"

    blocker = tmp_path / "file_as_backup_dir.txt"
    blocker.write_text("hi", encoding="utf-8")
    _assert_clean_error(_run("docx_fix.py", str(valid_empty), "--backup-dir", str(blocker)))

    # Valid empty .docx dry-run succeeds cleanly
    bak_ok = tmp_path / "bak_ok"
    res_ok = _run("docx_fix.py", str(valid_empty), "--backup-dir", str(bak_ok), "--fix-encoding")
    assert res_ok.returncode == 0, res_ok.stderr
    assert (bak_ok / "fix_log.txt").is_file()
