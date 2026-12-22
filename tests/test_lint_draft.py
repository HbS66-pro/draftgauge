#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Regression tests for scripts/lint_draft.py (Markdown + DOCX inputs)."""
import json
import subprocess
import sys
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

REPO_ROOT = Path(__file__).resolve().parents[1]
LINT_SCRIPT = REPO_ROOT / "scripts" / "lint_draft.py"


def run_cmd(cmd):
    return subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", check=False)


def test_lint_markdown_rules_and_exemptions(tmp_path: Path):
    profile = tmp_path / "domain-profile.md"
    profile.write_text(
        "# 示例画像\n- 样本构成：研究论文 30 篇 / 综述 4 篇\n- 数值变化：优先使用中文“由…降至…”\n",
        encoding="utf-8",
    )
    draft = tmp_path / "sample_draft.md"
    draft.write_text(
        "# 1 引言\n\n"
        "现有研究尚未系统考察多因素耦合条件，但已有报道给出了初步结果[1]。\n"
        "本工作国内外首次提出该方案，可赋能行业高质量发展，并显著改善了整体性能。\n"
        "研究表明该工艺具有潜力；碰撞行为研究表明机理清晰；另有研究表明[2]指标由 80% 升至 84%，即回收率提高了 4%，"
        "而在优化组中回收率提高了 4 个百分点，转化率相对提高 5%，充填率 35%，电耗和成本分别下降 58% 和 32%。\n"
        "张一等[3]指出能耗由 420→280 kW，同时采用 Φ25 mm 试件与 ⌀20 mm 对照，速度 12 min⁻¹。\n"
        "化学反应 CaO + H2O → Ca(OH)2 不应误报为数值箭头；密度差是颗粒偏析的主要驱动力。\n"
        "并非参数本身不足，而在于缺乏工况边界；对于工程应用来说值得注意。\n\n"
        "| 工况 | 功率 | 回收率变化 |\n"
        "|---|---|---|\n"
        "| A | 400->300 kW | 产率降低 2.5% |\n\n"
        "## 参考文献\n"
        "[1] 张一. 首次测试文献[J]. 示例学报, 2025.\n",
        encoding="utf-8",
    )

    out_md = tmp_path / "report.md"
    res = run_cmd([
        sys.executable, str(LINT_SCRIPT), str(draft),
        "--profile", str(profile), "--json",
    ])
    assert res.returncode == 0, res.stderr
    data = json.loads(res.stdout)
    f = data["findings"]
    t = data["telemetry"]

    # Reference section must be skipped
    assert t["refs_skipped"] == 1
    assert len(t["profile_hints"]) >= 2

    # Numeric arrows: 420→280 and table 400->300, excluding CaO + H2O → Ca(OH)2
    assert len(f["arrow_numeric"]) == 2
    assert any(x["kind"] == "table" for x in f["arrow_numeric"])

    # Pseudo-superscript and homoglyph diameter
    assert len(f["encoding_symbols"]) == 1
    assert "伪上下标" in f["encoding_symbols"][0]["match"]
    assert "直径符号" in f["encoding_symbols"][0]["match"]

    # Exclusive claims: "国内外首次" flagged, normal "尚未" NOT flagged, ref "首次" skipped
    assert len(f["exclusive_claims"]) == 1
    assert "首次" in f["exclusive_claims"][0]["match"]

    # Buzzwords vs domain-exempt watch ("赋能" in buzzwords, "驱动" separated into term_exempt_watch)
    assert any("赋能" in x["match"] for x in f["buzzwords"])
    assert not any("驱动" in x["match"] for x in f["buzzwords"])
    assert any("驱动" in x["match"] for x in f["term_exempt_watch"])

    # Vague citation shells: first "研究表明" without [n] flagged, second with [2] exempted
    assert len(f["vague_citations"]) == 1

    # Percentage-point ambiguity: "提高了 4%" and table "降低 2.5%" flagged; "4 个百分点" and "相对提高 5%" exempted
    assert len(f["pct_point_risk"]) == 2

    # Unsupported degree adverb: "显著改善了整体性能" has no digits or citations
    assert len(f["unsupported_degree"]) == 1

    # Narrative citations tracked
    assert t["cite_narrative"] == 1
    assert t["cite_total"] == 3

    # Guardrail D-level hints
    assert len(f["guardrail_d_hints"]) >= 2

    # Markdown report generation smoke test
    res_md = run_cmd([
        sys.executable, str(LINT_SCRIPT), str(draft),
        "--profile", str(profile), "--out", str(out_md),
    ])
    assert res_md.returncode == 0, res_md.stderr
    assert out_md.is_file() and "草稿只读体检报告" in out_md.read_text(encoding="utf-8")


def test_lint_v030_prose_colon_slash_parens_meta_and_yi(tmp_path: Path):
    draft = tmp_path / "v030_draft.md"
    draft.write_text(
        "# 2 机理讨论\n\n"
        "（1. 某大学材料学院，示例市 100000；2. 某研究院工程中心，示例市 100000）\n"
        "基金项目　示例自然科学基金（编号：20250001）；示例重点项目（编号：20260002）\n"
        "摘要：本段以摘要开头，冒号应豁免。\n"
        "注：本段为表注（含较长的实验背景补充说明信息也不应按正文压缩包括号误报），冒号应豁免。\n"
        "综合前文可得以下结论：\n"
        "（1）参数配比：本段为短标签，冒号应豁免。\n"
        "在低速工况下存在耦合作用：颗粒受重力主导，采用二/三段及混合/偏析表述均应被检出，"
        "但单耗 12 元/吨与 AG/SAG 流程不应误报。\n"
        "仿真研究(DEM)结果（见表 1）表明工况（含小试滚筒直径一百五十毫米及六种次要测试转速档位）"
        "与另一条件（干湿两态混合装填对比）构成压缩包句法。\n"
        "本文在不与早期示范重复的新增案例中给出可落地的务实方向，该结果亦表明规律成立，亦显示趋势一致，亦测得相近数值。\n",
        encoding="utf-8",
    )

    res = run_cmd([sys.executable, str(LINT_SCRIPT), str(draft), "--json"])
    assert res.returncode == 0, res.stderr
    data = json.loads(res.stdout)
    f = data["findings"]
    t = data["telemetry"]

    # Narrative colon: only the one inside "存在耦合作用：" should be flagged (meta/note/list-header/short-label exempted)
    assert len(f["prose_colons"]) == 1
    assert "耦合作用" in f["prose_colons"][0]["snippet"]

    # CJK slashes: "二/三段" and "混合/偏析" flagged; "元/吨" and "AG/SAG" exempted
    slash_matches = [x["match"] for x in f["cjk_slashes"]]
    assert len(slash_matches) == 2
    assert any("二/三" in m for m in slash_matches) and any("混合/偏析" in m for m in slash_matches)
    assert not any("元/吨" in m or "AG/SAG" in m for m in slash_matches)

    # Heavy parens: (DEM) and (见表 1) exempted, long + multi substantive parens flagged once
    assert len(f["heavy_parens"]) == 1
    assert "长括号" in f["heavy_parens"][0]["match"] and "2对内容括号" in f["heavy_parens"][0]["match"]

    # Meta-writing leaks
    meta_matches = [x["match"] for x in f["meta_writing"]]
    assert any("务实方向" in m for m in meta_matches)
    assert any("可落地" in m for m in meta_matches)
    assert any("不与早期示范重复" in m for m in meta_matches)

    # High-frequency "亦"
    assert t["yi_count"] == 3 and t["yi_per_10k"] > 3.0
    assert len(f["yi_occurrences"]) == 3


def test_lint_docx_skips_instrtext_and_refs(tmp_path: Path):
    docx_path = tmp_path / "draft.docx"
    doc = Document()

    # Paragraph with a Zotero-like instrText containing buzzword/arrow that MUST be ignored
    p = doc.add_paragraph()
    r1 = p.add_run("李二等[1]指出在 Φ30 mm 条件下回收率提升了 3.2%。")
    _ = r1
    r_fld = p.add_run()
    instr = OxmlElement("w:instrText")
    instr.text = ' ADDIN ZOTERO_ITEM {"note":"首次 赋能 500→200"} '
    r_fld._r.append(instr)

    tbl = doc.add_table(rows=2, cols=2)
    tbl.cell(0, 0).text = "方案"
    tbl.cell(0, 1).text = "能耗"
    tbl.cell(1, 0).text = "对照"
    tbl.cell(1, 1).text = "350→260 kW"

    doc.add_paragraph("参 考 文 献")
    doc.add_paragraph("[1] 李二. 首次验证研究[J]. 示例期刊, 2024.")
    doc.save(str(docx_path))

    res = run_cmd([sys.executable, str(LINT_SCRIPT), str(docx_path), "--json"])
    assert res.returncode == 0, res.stderr
    data = json.loads(res.stdout)
    f = data["findings"]
    t = data["telemetry"]

    assert t["refs_skipped"] == 1
    assert t["cite_narrative"] == 1
    # instrText content must NOT leak into findings
    assert len(f["exclusive_claims"]) == 0
    assert len(f["buzzwords"]) == 0
    # Only table arrow 350→260 should be flagged
    assert len(f["arrow_numeric"]) == 1
    assert f["arrow_numeric"][0]["kind"] == "table"
    # Percentage-point ambiguity in body paragraph
    assert len(f["pct_point_risk"]) == 1


def test_lint_v032_short_expl_parens_signposting_and_drift(tmp_path: Path):
    draft = tmp_path / "v032_draft.md"
    draft.write_text(
        "# 3 测试章节\n\n"
        "基于此，本文汇总如下。下文按工况展开。"
        "本文首先梳理工艺，进而分析机理，随后比较模型，最后总结趋势。\n"
        "试验可借助新型表征手段（如高频射线追踪技术）开展（如图 1）或参考仿真结果（见表 1）与数值方法(DEM)。\n"
        "未来研究可采用耦合方案。例如，先开展小试标定以统一统计口径。\n"
        "不同公式中同一符号含义不同，例如参数 N 的定义各异。\n",
        encoding="utf-8",
    )

    res = run_cmd([sys.executable, str(LINT_SCRIPT), str(draft), "--json"])
    assert res.returncode == 0, res.stderr
    f = json.loads(res.stdout)["findings"]

    # Short explanatory paren caught; benign figure/table/acronym parens exempted
    assert len(f["heavy_parens"]) == 1
    assert "举例/补充括号" in f["heavy_parens"][0]["match"]
    assert "高频射线追踪技术" in f["heavy_parens"][0]["snippet"]

    # Signposting and sentence-initial "例如，" caught; mid-sentence "例如" exempted
    meta_matches = [x["match"] for x in f["meta_writing"]]
    assert any("基于此" in m for m in meta_matches)
    assert any("下文按" in m for m in meta_matches)
    assert any("首先" in m and "最后" in m for m in meta_matches)
    assert sum(1 for m in meta_matches if "例如" in m) == 1

    # Cross-disciplinary drift watch term caught
    assert any("口径" in x["match"] for x in f["term_exempt_watch"])


def test_lint_v033_cjk_spacing_detection_and_unit_exemption(tmp_path: Path):
    draft_spaced = tmp_path / "spaced.md"
    draft_spaced.write_text(
        "# 1 引言\n\n"
        "试验中约 85% 的能耗被浪费，采用 DEM 模拟分析表明功率由 6 357 kW 降至 5 460 kW，"
        "在 30% 充填率下产率提高 5.24 个百分点，使用 30 mm 瓷球与 20 mm 钢球进行对比。"
        "结果表明 Li 等[1]的结论与 43 d 实测数据及 1.00 g/cm3 估算一致。\n",
        encoding="utf-8",
    )
    res_s = run_cmd([sys.executable, str(LINT_SCRIPT), str(draft_spaced), "--json"])
    assert res_s.returncode == 0, res_s.stderr
    ds = json.loads(res_s.stdout)
    assert ds["telemetry"]["cjk_spacing_flag"] is True
    assert ds["telemetry"]["cjk_num_spaced"] >= 8
    assert ds["telemetry"]["cjk_en_spaced"] >= 3
    assert ds["findings"]["cjk_spacing_hints"]

    # Clean Chinese draft keeping GB unit spaces & thousands spaces must NOT trigger cjk_spacing_flag
    draft_clean = tmp_path / "clean.md"
    draft_clean.write_text(
        "# 1 引言\n\n"
        "试验中约85%的能耗被浪费，采用DEM模拟分析表明功率由6 357 kW降至5 460 kW，"
        "在30%充填率下产率提高5.24个百分点，使用30 mm瓷球与20 mm钢球进行对比。"
        "结果表明Li等[1]的结论与43 d实测数据一致。\n",
        encoding="utf-8",
    )
    res_c = run_cmd([sys.executable, str(LINT_SCRIPT), str(draft_clean), "--json"])
    assert res_c.returncode == 0, res_c.stderr
    dc = json.loads(res_c.stdout)
    assert dc["telemetry"]["cjk_spacing_flag"] is False
    assert dc["telemetry"]["cjk_num_spaced"] == 0
    assert dc["telemetry"]["cjk_en_spaced"] == 0
    assert dc["telemetry"]["unit_spaced"] >= 4
    assert not dc["findings"]["cjk_spacing_hints"]


def test_lint_v040_lexicon_active_and_small_corpus_guard(tmp_path: Path):
    profile = tmp_path / "domain-profile.md"
    profile.write_text("# 测试画像\n", encoding="utf-8")

    # Case 1: active lexicon (>=20 papers), auto-discovered next to --profile
    lex_active = tmp_path / "domain_lexicon.json"
    lex_active.write_text(
        json.dumps({
            "meta": {
                "source_name": "synthetic_corpus",
                "zh_paper_count": 25,
                "total_zh_chars": 100000,
                "generated_at": "2026-12-22",
                "tokenizer": "jieba",
                "min_df": 3,
                "sentence_length_stats": {"count": 1000, "median": 50, "p75": 74, "p90": 104, "p95": 127, "p98": 156},
            },
            "terms_df": {"处理能力": 10, "矿浆密度": 12, "颗粒床": 5},
            "low_df_terms": {"服役": 1, "产能": 2},
            "collocations_df": {"降低能耗": 8},
        }, ensure_ascii=False),
        encoding="utf-8",
    )
    draft = tmp_path / "lex_draft.md"
    draft.write_text(
        "# 2 结果与讨论\n\n"
        "在单质瓷球的产能补偿方面，提升条顶部磨损快于谷部，服役前期颗粒床稳定，可维持磨机处理能力与矿浆密度。\n",
        encoding="utf-8",
    )
    res_a = run_cmd([sys.executable, str(LINT_SCRIPT), str(draft), "--profile", str(profile), "--json"])
    assert res_a.returncode == 0, res_a.stderr
    da = json.loads(res_a.stdout)
    assert da["telemetry"]["lexicon_status"] == "active"
    assert da["telemetry"]["long_sent_threshold"] == 127
    z_matches = [x["match"] for x in da["findings"]["lexicon_zero_df"]]
    assert any("产能补偿" in m for m in z_matches)
    assert any("谷部" in m for m in z_matches)
    assert any("服役" in m for m in z_matches)
    # Term with corpus DF >= 2 MUST be exempted automatically
    assert not any("颗粒床" in m for m in z_matches)
    assert not any("处理能力" in m or "矿浆密度" in m for m in z_matches)

    # Case 2: too few papers (<20) must skip zero/low-DF checks
    lex_small = tmp_path / "small_lexicon.json"
    lex_small.write_text(
        json.dumps({
            "meta": {"source_name": "tiny", "zh_paper_count": 19, "min_df": 3, "sentence_length_stats": {}},
            "terms_df": {"处理能力": 5},
            "low_df_terms": {},
            "collocations_df": {},
        }, ensure_ascii=False),
        encoding="utf-8",
    )
    res_s = run_cmd([sys.executable, str(LINT_SCRIPT), str(draft), "--lexicon", str(lex_small), "--json"])
    assert res_s.returncode == 0, res_s.stderr
    ds = json.loads(res_s.stdout)
    assert ds["telemetry"]["lexicon_status"] == "skipped_too_few_papers"
    assert ds["findings"]["lexicon_zero_df"] == []


def test_lint_v040_syntax_bare_en_and_p95_long_sentence(tmp_path: Path):
    draft = tmp_path / "syntax_draft.md"
    draft.write_text(
        "# 3 机理分析\n\n"
        "在以陶瓷介质作对照基准的同时发展出梯度混合方案。\n"
        "由于传统磨机能量利用效率普遍偏低，球磨石英时约85%的输入能量未被有效利用，导致磨矿能耗通常占总电耗的30%至75%。\n"
        "由于筒壁较厚、常规射线衰减较强，且矿浆阻力与翻搅并存，如何直接观测内部真实分布仍是一个值得深入的课题。\n"
        "由于矿石硬度较高，且给料粒度偏粗，因此需要提高冲击能量以保证破碎效率。\n"
        "旋转筒模拟显示构型由S-core转变为Core-and-band，但随后引入小轻聚心构型（S-core）与CFD-DEM模拟及Hertz-Mindlin模型对比并记录S-D指数。\n"
        "已有报道表明，某铁矿二段球磨采用混合介质后，产品细度达到83.51%，运行功率降低41.01%，吨精矿电耗降低54.93%，取得了较好节能效果。\n"
        "考虑到工业球磨机通常运行在高浓度非牛顿矿浆环境中，且矿物力学性质和衬板提升条几何形貌会随运行时间发生演变，后续研究可在现有工作基础上采用分尺度耦合思路，先在小尺度试验与流固耦合模拟中定量标定矿浆黏度、矿浆池阻尼及矿物破碎阈值对碰撞能谱的修正规律，再将修正后的能谱引入群体平衡模型以预测产品粒度变化。\n",
        encoding="utf-8",
    )
    res = run_cmd([sys.executable, str(LINT_SCRIPT), str(draft), "--json"])
    assert res.returncode == 0, res.stderr
    data = json.loads(res.stdout)
    f = data["findings"]
    assert data["telemetry"]["long_sent_threshold"] == 120

    # AI compression pack
    assert len(f["ai_compression_packs"]) == 1
    assert "的同时" in f["ai_compression_packs"][0]["match"]

    # Causal breaks: bare numeric middle clause + missing connector caught; normal "由于...因此..." exempted
    assert len(f["causal_breaks"]) == 2
    assert any("量化分句" in x["match"] for x in f["causal_breaks"])
    assert any("缺因果连词" in x["match"] for x in f["causal_breaks"])

    # Bare English hyphenated terms: S-core & Core-and-band caught once; CFD-DEM, Hertz-Mindlin, S-D exempted
    bare_matches = [x["match"] for x in f["bare_en_terms"]]
    assert "S-core" in bare_matches
    assert "Core-and-band" in bare_matches
    assert not any(t in bare_matches for t in ("CFD-DEM", "Hertz-Mindlin", "S-D"))

    # Super long sentence: ~67-char 4-comma sentence exempted; ~140-char 4-comma no-semicolon sentence caught
    assert len(f["super_long_sentences"]) == 1
    assert "字 / " in f["super_long_sentences"][0]["match"]

    # Explicit override --long-sent-chars 160 hides the ~140-char sentence
    res_ov = run_cmd([sys.executable, str(LINT_SCRIPT), str(draft), "--long-sent-chars", "160", "--json"])
    assert res_ov.returncode == 0, res_ov.stderr
    dov = json.loads(res_ov.stdout)
    assert dov["telemetry"]["long_sent_threshold"] == 160
    assert dov["findings"]["super_long_sentences"] == []
