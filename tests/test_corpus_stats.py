#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Regression tests for v0.4.0 domain lexicon & sentence-length baseline in corpus_stats.py."""
import json
import subprocess
import sys
from pathlib import Path

import pytest

fitz = pytest.importorskip("fitz")

REPO_ROOT = Path(__file__).resolve().parents[1]
STATS_SCRIPT = REPO_ROOT / "scripts" / "corpus_stats.py"


def make_corpus_pdf(path: Path, repeat: int = 10):
    doc = fitz.open()
    page = doc.new_page()
    text = (
        "1 引言\n"
        + (
            "磨矿介质的充填率与矿浆密度共同决定破碎效率，合理配比可有效抑制过粉碎并改善产品粒度分布。"
            "在提升条作用下，球荷呈现抛落与泻落两种运动状态，系统处理能力与能量利用率均得到显著提升。"
            "当给料粒度粗且硬度较高时，需要增大介质冲击能量以保证合格粒级产率满足后续浮选工艺指标要求，"
            "同时控制衬板磨损与能耗。\n"
        )
        * repeat
        + "\n参考文献\n[1] 示例文献. 仅用于测试排除词表[J]. 测试学报, 2025.\n"
    )
    rc = page.insert_textbox(fitz.Rect(36, 36, 560, 800), text, fontsize=9, fontname="china-s")
    assert rc >= 0
    doc.save(str(path))
    doc.close()


def run_cmd(cmd):
    return subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", check=False)


def test_corpus_stats_lexicon_builtin(tmp_path: Path):
    for i in range(4):
        make_corpus_pdf(tmp_path / f"p{i}.pdf")
    lex_out = tmp_path / "domain_lexicon.json"
    md_out = tmp_path / "stats.md"
    res = run_cmd([
        sys.executable, str(STATS_SCRIPT), str(tmp_path),
        "--min-cjk", "300",
        "--tokenizer", "builtin",
        "--lexicon-min-df", "3",
        "--lexicon-out", str(lex_out),
        "--out", str(md_out),
    ])
    assert res.returncode == 0, res.stderr
    assert lex_out.is_file()
    lex = json.loads(lex_out.read_text(encoding="utf-8"))
    meta = lex["meta"]
    assert meta["tokenizer"] == "builtin_ngram"
    assert meta["zh_paper_count"] == 4
    assert meta["source_name"] == tmp_path.name
    assert "\\" not in meta["source_name"] and "/" not in meta["source_name"]
    assert meta["sentence_length_stats"]["count"] > 0
    assert meta["sentence_length_stats"]["median"] > 0
    assert meta["sentence_length_stats"]["p95"] >= meta["sentence_length_stats"]["median"]
    assert all(df >= 3 for df in lex["terms_df"].values())
    assert "充填率" in lex["terms_df"]
    assert "过粉碎" in lex["terms_df"]
    # Reference tail must be excluded
    assert "测试排除" not in lex["terms_df"]

    md = md_out.read_text(encoding="utf-8")
    assert "## 6. 领域高频术语与常用搭配" in md
    assert "## 7. 正文单句长度基线" in md


def test_corpus_stats_lexicon_jieba(tmp_path: Path):
    pytest.importorskip("jieba")
    for i in range(4):
        make_corpus_pdf(tmp_path / f"p{i}.pdf")
    lex_out = tmp_path / "domain_lexicon_jieba.json"
    res = run_cmd([
        sys.executable, str(STATS_SCRIPT), str(tmp_path),
        "--min-cjk", "300",
        "--tokenizer", "jieba",
        "--lexicon-min-df", "3",
        "--lexicon-out", str(lex_out),
        "--json",
    ])
    assert res.returncode == 0, res.stderr
    assert "pkg_resources is deprecated" not in res.stderr
    lex = json.loads(lex_out.read_text(encoding="utf-8"))
    assert lex["meta"]["tokenizer"] == "jieba"
    assert lex["meta"]["zh_paper_count"] == 4
    for must_have in ("充填率", "过粉碎", "提升条", "处理能力", "矿浆密度"):
        assert must_have in lex["terms_df"], f"Missing expected domain term: {must_have}"
    stats = json.loads(res.stdout)
    assert stats["tokenizer"] == "jieba"
    assert stats["sentence_length_stats"]["count"] > 0
