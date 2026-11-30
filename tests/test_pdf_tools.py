#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Regression tests for scripts/discover_pdfs.py and scripts/corpus_stats.py."""
import json
import subprocess
import sys
from pathlib import Path

import pytest

fitz = pytest.importorskip("fitz")

REPO_ROOT = Path(__file__).resolve().parents[1]
DISCOVER_SCRIPT = REPO_ROOT / "scripts" / "discover_pdfs.py"
STATS_SCRIPT = REPO_ROOT / "scripts" / "corpus_stats.py"


def make_cn_pdf(path: Path, author: str, affil: str, body_repeat: int = 4, include_arrow: bool = False):
    doc = fitz.open()
    for page_idx in range(3):
        page = doc.new_page()
        if page_idx == 0:
            header = (
                f"某方向实验研究论文\n"
                f"{author}\n"
                f"({affil})\n"
                f"1 引言\n"
                f"2 实验材料与方法\n"
            )
        else:
            header = "3 结果与讨论\n4 结论\n"
        base = (
            "本研究考察了给料粒度与配比参数对系统能耗的影响。"
            "试验采用 Φ25 mm 试件，固相浓度 75%，温度 25 ℃，粒度范围 0.074～0.15 mm。"
            "王五等[1]指出密度差异可能引起颗粒分布变化[2-3]，其结果亦与前人一致。"
            "工业试验表明台时能耗由 420 kW 降至 280 kW，存在协同效应：在低速条件下通常改善过载现象。\n"
        )
        if include_arrow and page_idx == 1:
            base += "表格记录 420→280 kW。\n"
        text = header + (base * body_repeat)
        rect = fitz.Rect(36, 36, 560, 800)
        rc = page.insert_textbox(rect, text, fontsize=9, fontname="china-s")
        assert rc >= 0, f"Synthetic PDF textbox overflowed (rc={rc})"
    doc.set_metadata({"author": author, "title": f"{author}的研究论文"})
    doc.save(str(path))
    doc.close()


def make_blank_scan_pdf(path: Path):
    doc = fitz.open()
    doc.new_page()
    doc.new_page()
    doc.save(str(path))
    doc.close()


def run_cmd(cmd):
    return subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", check=False)


def test_discover_and_corpus_stats(tmp_path: Path):
    authors = [
        ("张一", "甲大学资源学院"),
        ("李二", "乙大学矿业学院"),
        ("王三", "丙研究院选矿所"),
        ("赵四", "丁大学材料学院"),
        ("钱五", "戊大学冶金学院"),
        ("孙六", "己研究院工程中心"),
        ("张一", "甲大学资源学院"),  # duplicate author to verify deduplication
    ]
    for idx, (au, af) in enumerate(authors, 1):
        make_cn_pdf(tmp_path / f"paper_{idx}_{au}.pdf", au, af, include_arrow=(idx == 1))
    make_cn_pdf(tmp_path / "我的综述草稿_v1.0.pdf", "自稿", "本校")
    make_blank_scan_pdf(tmp_path / "scanned_old_paper.pdf")

    # 1. Discover & sample with draft exclusion
    res = run_cmd([
        sys.executable, str(DISCOVER_SCRIPT), str(tmp_path),
        "--select", "6", "--exclude-pattern", "草稿", "--min-cjk", "300", "--json",
    ])
    assert res.returncode == 0, res.stderr
    d = json.loads(res.stdout)
    assert d["excluded_by_pattern"] == 1
    assert d["skipped_scans"] == 1
    assert d["valid_cn_papers"] == 7
    assert d["recommended_sample_size"] == 6
    assert d["distinct_first_authors"] == 6, "Should select 6 distinct first authors"

    # 2. Batch corpus statistics
    res2 = run_cmd([
        sys.executable, str(STATS_SCRIPT), str(tmp_path),
        "--exclude-pattern", "草稿", "--min-cjk", "300", "--json",
    ])
    assert res2.returncode == 0, res2.stderr
    s = json.loads(res2.stdout)
    assert s["valid_papers"] == 7
    assert s["skipped_scans"] == 1
    assert s["arrow_num_docs"] == 1
    assert s["prose_change_docs"] == 7
    assert s["diam_symbols"].get("Φ", 0) > 0
    assert s["unit_spaced"] > 0
    assert s["cite_total"] > 0 and s["cite_narrative"] > 0
    assert "引言" in s["h1_headings"]
    assert s["prose_colon_docs"] == 7 and s["prose_colon_hits"] > 0
    assert s["yi_docs"] == 7 and s["yi_hits"] > 0
    assert s["cjk_slash_hits"] == 0
