#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Reproducible dual-track benchmark suite for draftgauge.

Track 1 (paper-docx):
  Deterministic dirty .docx -> docx_audit -> docx_fix (--yes) -> re-audit.
  Measures auto-fixable closure rate, protected-item false-modification rate,
  read-only X-blocker detection rate, and wall-clock latency (median / P95 ms).

Track 2 (paper-language):
  Annotated synthetic Chinese draft + domain_lexicon.json -> lint_draft --json.
  Measures planted-defect recall and exemption false-positive rate.
  Also evaluates diff_revisions --json --ignore-cite-nums on synthetic
  Markdown and DOCX revision pairs with known edits, splits, merges, table
  changes, pure [n] renumbering, and Word XML noise.

Negative boundary suite:
  Missing files, empty .docx, corrupt .docx, invalid UTF-8 lexicon JSON,
  missing mandatory --backup-dir, invalid CLI flags, and tolerant UTF-8 text
  decode observation. Verifies zero Traceback and unchanged input SHA-256.

All scratch files live inside tempfile.TemporaryDirectory().
Only non-identifying env metadata and repo-relative POSIX paths are saved.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import math
import os
import platform
import re
import statistics
import subprocess
import sys
import tempfile
import time
import zipfile
from pathlib import Path
from typing import Any

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree

for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        try:
            _stream.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, OSError, ValueError) as _exc:
            if sys.__stderr__ is not None:
                sys.__stderr__.write(f"[run_bench] utf-8 reconfigure skipped: {_exc}\n")

REPO_ROOT = Path(__file__).resolve().parents[1]
AUDIT_SCRIPT = REPO_ROOT / "scripts" / "docx_audit.py"
FIX_SCRIPT = REPO_ROOT / "scripts" / "docx_fix.py"
LINT_SCRIPT = REPO_ROOT / "scripts" / "lint_draft.py"
DIFF_SCRIPT = REPO_ROOT / "scripts" / "diff_revisions.py"

W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _percentile(values: list[float], pct: float) -> float:
    if not values:
        return 0.0
    ordered = sorted(values)
    idx = math.ceil((pct / 100.0) * len(ordered)) - 1
    idx = max(0, min(len(ordered) - 1, idx))
    return ordered[idx]


def _latency_stats(samples_ms: list[float]) -> dict[str, float]:
    return {
        "repeats": len(samples_ms),
        "median_ms": round(statistics.median(samples_ms), 2),
        "p95_ms": round(_percentile(samples_ms, 95.0), 2),
        "min_ms": round(min(samples_ms), 2),
        "max_ms": round(max(samples_ms), 2),
    }


def _run_py(script: Path, *args: str) -> tuple[subprocess.CompletedProcess[str], float]:
    t0 = time.perf_counter()
    proc = subprocess.run(
        [sys.executable, str(script), *args],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        check=False,
    )
    elapsed_ms = (time.perf_counter() - t0) * 1000.0
    return proc, elapsed_ms


def _add_zotero_field(p_el: Any, instr_text: str, visible_text: str) -> None:
    for kind in ("begin", "instr", "separate", "text", "end"):
        r = OxmlElement("w:r")
        if kind in ("begin", "separate", "end"):
            fc = OxmlElement("w:fldChar")
            fc.set(qn("w:fldCharType"), kind)
            r.append(fc)
        elif kind == "instr":
            it = OxmlElement("w:instrText")
            it.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            it.text = instr_text
            r.append(it)
        else:
            t = OxmlElement("w:t")
            t.text = visible_text
            r.append(t)
        p_el.append(r)


def _add_proof_err(p_el: Any, err_type: str) -> None:
    pe = OxmlElement("w:proofErr")
    pe.set(qn("w:type"), err_type)
    p_el.append(pe)


def _add_run_text(p_el: Any, text: str) -> None:
    r = OxmlElement("w:r")
    t = OxmlElement("w:t")
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = text
    r.append(t)
    p_el.append(r)


def _add_deleted_text(p_el: Any, text: str) -> None:
    d = OxmlElement("w:del")
    d.set(qn("w:id"), "2")
    d.set(qn("w:author"), "Reviewer")
    r = OxmlElement("w:r")
    dt = OxmlElement("w:delText")
    dt.text = text
    r.append(dt)
    d.append(r)
    p_el.append(d)


def _build_dirty_docx(path: Path) -> str:
    """Create a deterministic dirty .docx for Track 1 benchmarking.

    Returns the exact Zotero instrText string injected for byte-level protection verification.
    """
    zotero_instr = ' ADDIN ZOTERO_ITEM CSL_CITATION {"title":"Ratio 3∶1 in Sn–Ta–Nb"} '
    doc = Document()
    doc.add_paragraph("多相颗粒体系能耗与介质匹配研究基准文档")
    doc.add_paragraph("摘要：本文采用确定性合成文档验证编码修复、空格清理、顺序重排与域保护。")
    doc.add_paragraph("1\u3000引言")

    # Encoding issues: Unicode super/subscripts, invisible zero-width space, homoglyphs, w:tab
    p_enc = doc.add_paragraph()
    r_enc = p_enc.add_run(
        "颗粒堆积密度为 7.8 kg/m³，转速 15 min⁻¹，含水 H₂O，离子 SO₄²⁻，下标 x₍₁₎，"
        "比例 3∶1，直径 ⌀25 mm，温度 −5 ℃。\u200b"
    )
    r_enc._element.append(OxmlElement("w:tab"))

    # Manual CJK/ASCII spacing (>=10 spaces, >=50% ratio) + protected GB unit & thousands spaces
    doc.add_paragraph(
        "试验中约 85% 的能耗损耗来自无效碰撞，采用 DEM 模拟表明功率由 6 357 kW 降至 5 460 kW，"
        "在 30% 充填率下使用 530 kW 机组、25 mm 介质与 43 d 周期完成验证。"
        "纯文本 Al2O3 不应自动改动。"
    )

    # Protected Zotero field with homoglyphs in instrText
    p_z = doc.add_paragraph()
    p_z.add_run("已有研究表明混合介质可降低单位能耗")
    _add_zotero_field(p_z._element, zotero_instr, "[1]")
    p_z.add_run("。")

    # Read-only X blockers: vanish run + tracked insert/delete + comment anchor
    p_blk = doc.add_paragraph()
    r_vis = p_blk.add_run("审稿前检查：")
    _ = r_vis
    r_van = p_blk.add_run("隐藏审阅备注")
    r_van_pr = r_van._element.get_or_add_rPr()
    r_van_pr.append(OxmlElement("w:vanish"))

    w_ins = OxmlElement("w:ins")
    w_ins.set(qn("w:id"), "1")
    w_ins.set(qn("w:author"), "Reviewer")
    r_ins = OxmlElement("w:r")
    t_ins = OxmlElement("w:t")
    t_ins.text = "新增修订文字"
    r_ins.append(t_ins)
    w_ins.append(r_ins)
    p_blk._element.append(w_ins)

    _add_deleted_text(p_blk._element, "待删修订文字")

    r_cmt = OxmlElement("w:r")
    cmt_ref = OxmlElement("w:commentReference")
    cmt_ref.set(qn("w:id"), "0")
    r_cmt.append(cmt_ref)
    p_blk._element.append(r_cmt)

    # Deliberately out-of-order w:pPr (jc before spacing) and w:rPr (sz before rFonts)
    p_ord = doc.add_paragraph()
    ppr = p_ord._element.get_or_add_pPr()
    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), "left")
    sp = OxmlElement("w:spacing")
    sp.set(qn("w:after"), "60")
    ppr.append(jc)
    ppr.append(sp)
    r_ord = p_ord.add_run("顺序异常测试段落。")
    rpr = r_ord._element.get_or_add_rPr()
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "24")
    rf = OxmlElement("w:rFonts")
    rf.set(qn("w:ascii"), "Times New Roman")
    rpr.append(sz)
    rpr.append(rf)

    # Caption + table + reference with foreign diacritics and en dash
    doc.add_paragraph("表 1\u3000工业试验能耗对比")
    doc.add_paragraph("Table 1\u3000Energy comparison in industrial tests")
    doc.add_paragraph("注：该表注置于表上方用于只读提示。")
    tbl = doc.add_table(rows=2, cols=2)
    tbl.cell(0, 0).text = "工况"
    tbl.cell(0, 1).text = "功率"
    tbl.cell(1, 0).text = "方案 A"
    tbl.cell(1, 1).text = "420→280 kW"

    doc.add_paragraph("参考文献")
    doc.add_paragraph("[1] DA CONCEIÇÃO A. Sn–Ta–Nb ore grinding[J]. Synthetic Minerals, 2025.")
    doc.save(str(path))

    # Inject provenance signals and wire valid word/comments.xml
    with zipfile.ZipFile(path) as zin:
        items = {i.filename: zin.read(i.filename) for i in zin.infolist()}

    core = items["docProps/core.xml"].decode("utf-8")
    if "<dc:description" not in core:
        core = core.replace(
            "</cp:coreProperties>",
            "<dc:description>generated by python-docx</dc:description></cp:coreProperties>",
        )
    if "<dc:creator>" in core:
        core = re.sub(r"<dc:creator[^>]*>.*?</dc:creator>", "<dc:creator/>", core, flags=re.S)
    elif "<dc:creator" not in core:
        core = core.replace("</cp:coreProperties>", "<dc:creator/></cp:coreProperties>")
    items["docProps/core.xml"] = core.encode("utf-8")

    items["docProps/thumbnail.jpeg"] = b"\xff\xd8\xff\xe0FAKEJPEG"
    rels = items["_rels/.rels"].decode("utf-8")
    rels = rels.replace(
        "</Relationships>",
        '<Relationship Id="rId99" '
        'Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail" '
        'Target="docProps/thumbnail.jpeg"/></Relationships>',
    )
    items["_rels/.rels"] = rels.encode("utf-8")

    comments_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:comment w:id="0" w:author="Reviewer" w:date="2026-01-01T00:00:00Z">'
        '<w:p><w:r><w:t>请核对单位。</w:t></w:r></w:p></w:comment></w:comments>'
    )
    items["word/comments.xml"] = comments_xml.encode("utf-8")

    doc_rels = items["word/_rels/document.xml.rels"].decode("utf-8")
    doc_rels = doc_rels.replace(
        "</Relationships>",
        f'<Relationship Id="rId98" Type="{REL_NS}/comments" Target="comments.xml"/></Relationships>',
    )
    items["word/_rels/document.xml.rels"] = doc_rels.encode("utf-8")

    ct = items["[Content_Types].xml"].decode("utf-8")
    ct = ct.replace(
        "</Types>",
        '<Override PartName="/docProps/thumbnail.jpeg" ContentType="image/jpeg"/>'
        '<Override PartName="/word/comments.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>'
        "</Types>",
    )
    items["[Content_Types].xml"] = ct.encode("utf-8")

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in items.items():
            zout.writestr(name, data)
    return zotero_instr


def _extract_instr_texts(docx_path: Path) -> list[str]:
    with zipfile.ZipFile(docx_path) as z:
        root = etree.fromstring(z.read("word/document.xml"))
    return [el.text or "" for el in root.iter(f"{W_NS}instrText")]


def _run_track1(tmp_root: Path, repeats: int) -> dict[str, Any]:
    """Benchmark paper-docx audit -> fix -> re-audit cycle."""
    seed_docx = tmp_root / "track1_seed.docx"
    zotero_instr = _build_dirty_docx(seed_docx)

    audit_pre_ms: list[float] = []
    fix_ms: list[float] = []
    audit_post_ms: list[float] = []
    roundtrip_ms: list[float] = []

    last_pre: dict[str, Any] = {}
    last_post: dict[str, Any] = {}
    last_target_docx: Path | None = None
    last_bak_docx: Path | None = None
    orig_sha = _sha256(seed_docx)

    for idx in range(repeats):
        work_dir = tmp_root / f"t1_run_{idx}"
        work_dir.mkdir(parents=True, exist_ok=True)
        target = work_dir / "dirty.docx"
        target.write_bytes(seed_docx.read_bytes())
        bak_dir = work_dir / "bak"

        p1, dt1 = _run_py(AUDIT_SCRIPT, str(target), "--json")
        if p1.returncode != 0:
            raise RuntimeError(f"docx_audit pre-fix failed (rc={p1.returncode}): {p1.stderr}")
        pre_report = json.loads(p1.stdout)

        p2, dt2 = _run_py(
            FIX_SCRIPT,
            str(target),
            "--backup-dir",
            str(bak_dir),
            "--preset",
            "p1",
            "--fix-encoding",
            "--fix-cjk-spacing",
            "--body",
            "--headings",
            "--captions",
            "--page-number",
            "--fix-provenance",
            "--author",
            "Benchmark Author",
            "--yes",
        )
        if p2.returncode != 0:
            raise RuntimeError(f"docx_fix failed (rc={p2.returncode}): {p2.stderr} {p2.stdout}")

        p3, dt3 = _run_py(AUDIT_SCRIPT, str(target), "--json")
        if p3.returncode != 0:
            raise RuntimeError(f"docx_audit post-fix failed (rc={p3.returncode}): {p3.stderr}")
        post_report = json.loads(p3.stdout)

        audit_pre_ms.append(dt1)
        fix_ms.append(dt2)
        audit_post_ms.append(dt3)
        roundtrip_ms.append(dt1 + dt2 + dt3)
        last_pre = pre_report
        last_post = post_report
        last_target_docx = target
        last_bak_docx = bak_dir / "dirty.docx"

    assert last_target_docx is not None and last_bak_docx is not None

    # Auto-fixable target issue checks (pre must detect, post must close to 0)
    def _prov_map(rep: dict[str, Any]) -> dict[str, dict[str, Any]]:
        return {it["item"]: it for it in rep["provenance"]["items"]}

    pre_enc = last_pre["format"]["encoding"]
    post_enc = last_post["format"]["encoding"]
    pre_sym = last_pre["format"]["symbols"]
    post_sym = last_post["format"]["symbols"]
    pre_pkg = last_pre["format"]["package"]
    post_pkg = last_post["format"]["package"]
    pre_cjk = last_pre["format"]["conventions"]["cjk_spacing"]
    post_cjk = last_post["format"]["conventions"]["cjk_spacing"]
    pre_prov = _prov_map(last_pre)
    post_prov = _prov_map(last_post)

    autofix_targets = [
        ("unicode_superscripts", bool(pre_enc["unicode_superscripts"]), not post_enc["unicode_superscripts"]),
        ("unicode_subscripts", bool(pre_enc["unicode_subscripts"]), not post_enc["unicode_subscripts"]),
        ("invisible_chars", bool(pre_enc["invisible_chars"]), not post_enc["invisible_chars"]),
        (
            "body_homoglyphs",
            (pre_sym["variant_count"] - pre_sym["variant_ref_only_count"]) > 0,
            (post_sym["variant_count"] - post_sym["variant_ref_only_count"]) == 0,
        ),
        (
            "cjk_manual_spacing",
            (pre_cjk["zh_num_spaced"] + pre_cjk["zh_en_spaced"]) > 0,
            (post_cjk["zh_num_spaced"] + post_cjk["zh_en_spaced"]) == 0,
        ),
        ("schema_disorder", bool(pre_pkg["schema_disorder"]), not post_pkg["schema_disorder"]),
        ("generator_description", "core.xml dc:description" in pre_prov, "core.xml dc:description" not in post_prov),
        ("empty_creator", "core.xml dc:creator" in pre_prov, "core.xml dc:creator" not in post_prov),
        ("template_thumbnail", "docProps/thumbnail.jpeg" in pre_prov, "docProps/thumbnail.jpeg" not in post_prov),
    ]
    autofix_detected = sum(1 for _, pre_ok, _ in autofix_targets if pre_ok)
    autofix_closed = sum(1 for _, pre_ok, post_ok in autofix_targets if pre_ok and post_ok)
    autofix_closure_rate = (autofix_closed / len(autofix_targets)) if autofix_targets else 0.0

    # Read-only X submission blockers (detected by audit, intentionally left for author review)
    blocker_keys = [
        ("comments_xml", "word/comments.xml"),
        ("tracked_insert", "修订痕迹 w:ins"),
        ("tracked_delete", "修订痕迹 w:del"),
        ("hidden_text", "隐藏文字 w:vanish"),
    ]
    blocker_detected = sum(1 for _, key in blocker_keys if key in pre_prov)
    blocker_still_flagged = sum(1 for _, key in blocker_keys if key in post_prov)

    # Protected items (0% false-modification required)
    doc_after = Document(str(last_target_docx))
    all_text_after = "\n".join(p.text for p in doc_after.paragraphs)
    ref_line = next((p.text for p in doc_after.paragraphs if p.text.startswith("[1]")), "")
    ps_after = {x["match"] for x in last_post["format"]["conventions"]["plain_text_script_candidates"]}
    instr_after = _extract_instr_texts(last_target_docx)

    protected_checks = [
        ("backup_sha256_matches_original", _sha256(last_bak_docx) == orig_sha),
        ("zotero_field_count_preserved", post_pkg["reference_fields"]["zotero_item"] == 1),
        ("zotero_instrtext_exact", any(t == zotero_instr for t in instr_after)),
        ("structural_tab_preserved", post_pkg["structural_elements"]["tab"] >= pre_pkg["structural_elements"]["tab"]),
        ("gb_unit_space_530_kw", "530 kW" in all_text_after),
        ("gb_unit_space_25_mm", "25 mm" in all_text_after),
        ("gb_unit_space_43_d", "43 d" in all_text_after),
        ("thousands_sep_6_357", "6 357 kW" in all_text_after),
        ("thousands_sep_5_460", "5 460 kW" in all_text_after),
        ("reference_diacritics_intact", "DA CONCEIÇÃO" in ref_line and "Sn–Ta–Nb" in ref_line),
        ("plain_text_formula_not_rewritten", "Al2O3" in ps_after and "Al2O3" in all_text_after),
        ("post_fix_xml_parse_ok", len(post_pkg["xml_errors"]) == 0),
    ]
    protected_violated = sum(1 for _, ok in protected_checks if not ok)
    false_mod_rate = protected_violated / len(protected_checks)

    passed = (
        autofix_detected == len(autofix_targets)
        and autofix_closed == len(autofix_targets)
        and blocker_detected == len(blocker_keys)
        and protected_violated == 0
    )

    return {
        "passed": passed,
        "autofix_targets_total": len(autofix_targets),
        "autofix_detected": autofix_detected,
        "autofix_closed": autofix_closed,
        "autofix_closure_rate": round(autofix_closure_rate, 4),
        "autofix_details": [
            {"name": n, "detected_pre": pre_ok, "closed_post": post_ok}
            for n, pre_ok, post_ok in autofix_targets
        ],
        "readonly_blockers_total": len(blocker_keys),
        "readonly_blockers_detected": blocker_detected,
        "readonly_blockers_preserved_for_review": blocker_still_flagged,
        "protected_items_total": len(protected_checks),
        "protected_items_modified": protected_violated,
        "protected_false_mod_rate": round(false_mod_rate, 4),
        "protected_details": [{"name": n, "intact": ok} for n, ok in protected_checks],
        "latency": {
            "audit_pre": _latency_stats(audit_pre_ms),
            "docx_fix": _latency_stats(fix_ms),
            "audit_post": _latency_stats(audit_post_ms),
            "full_roundtrip": _latency_stats(roundtrip_ms),
        },
    }


def _match_in_rule(findings: dict[str, Any], rule: str, needle: str, *, match_only: bool = False) -> bool:
    for item in findings.get(rule, []):
        if needle in item.get("match", ""):
            return True
        if not match_only and needle in item.get("snippet", ""):
            return True
    return False


def _run_track2(tmp_root: Path, repeats: int) -> dict[str, Any]:
    """Benchmark paper-language lint_draft and diff_revisions."""
    lex_path = tmp_root / "domain_lexicon.json"
    lex_path.write_text(
        json.dumps(
            {
                "meta": {
                    "source_name": "synthetic_bench",
                    "zh_paper_count": 25,
                    "total_zh_chars": 100000,
                    "generated_at": "2027-01-01",
                    "tokenizer": "builtin",
                    "min_df": 3,
                    "sentence_length_stats": {
                        "count": 1000,
                        "median": 48,
                        "p75": 72,
                        "p90": 102,
                        "p95": 125,
                        "p98": 152,
                    },
                },
                "terms_df": {"处理能力": 10, "矿浆密度": 12, "颗粒床": 5},
                "low_df_terms": {"服役": 1},
                "collocations_df": {"降低能耗": 8},
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )

    draft_path = tmp_root / "bench_draft.md"
    draft_path.write_text(
        "# 1 引言\n\n"
        "摘要：本段以摘要开头，冒号应豁免。\n"
        "（1）参数配比：短标签冒号应豁免。\n"
        "现有研究尚未充分考虑多因素耦合条件，但已有报道给出了初步结果[1]。\n"
        "本工作国内外首次提出该方案，可赋能行业高质量发展，并显著改善了整体性能。\n"
        "研究表明该工艺具有潜力；另有研究表明[2]回收率提高了 4%，"
        "而在优化组中回收率提高了 4 个百分点，转化率相对提高 5%，电耗下降 32%。\n"
        "张一等[3]指出能耗由 420→280 kW，同时采用 Φ25 mm 试件与 ⌀20 mm 对照，速度 12 min⁻¹。\n"
        "化学反应 CaO + H2O → Ca(OH)2 不应误报为数值箭头；密度差是颗粒偏析的主要驱动力。\n"
        "并非参数本身不足，而在于缺乏工况边界。\n"
        "在低速工况下存在耦合作用：颗粒采用混合/偏析表述，但单耗 12 元/吨与 AG/SAG 流程不应误报。\n"
        "仿真研究(DEM)结果（见表 1）表明工况（含小试滚筒直径一百五十毫米及六种次要测试转速档位）"
        "与另一条件（干湿两态混合装填对比）构成压缩包句法。\n"
        "在以陶瓷介质作对照基准的同时发展出梯度混合方案。\n"
        "由于筒壁较厚、常规射线衰减较强，且矿浆阻力与翻搅并存，如何直接观测内部真实分布仍是一个值得深入的课题。\n"
        "由于矿石硬度较高，且给料粒度偏粗，因此需要提高冲击能量以保证破碎效率。\n"
        "旋转筒模拟显示构型由S-core转变为目标态，随后对比CFD-DEM模型。\n"
        "在单质瓷球的产能补偿方面，提升条顶部磨损快于谷部，服役前期颗粒床稳定，可维持处理能力。\n"
        "基于此，本文给出可落地的务实方向。\n"
        "考虑到工业球磨机通常运行在高浓度非牛顿矿浆环境中，且矿物力学性质和衬板提升条几何形貌会随运行时间发生演变，"
        "后续研究可在现有工作基础上采用分尺度耦合思路，先在小尺度试验与流固耦合模拟中定量标定矿浆黏度、矿浆池阻尼及矿物破碎阈值对碰撞能谱的修正规律，"
        "再将修正后的能谱引入群体平衡模型以预测产品粒度变化。\n\n"
        "| 工况 | 功率 | 回收率变化 |\n"
        "|---|---|---|\n"
        "| A | 400->300 kW | 产率降低 2.5% |\n\n"
        "```text\n"
        "首次 赋能 420→280\n"
        "```\n\n"
        "## 参考文献\n"
        "[1] 张一. 首次测试文献[J]. 示例学报, 2025.\n",
        encoding="utf-8",
    )

    clean_spacing_path = tmp_root / "clean_spacing.md"
    clean_spacing_path.write_text(
        "# 1 测试\n\n"
        "试验中约85%的能耗被浪费，采用DEM模拟表明功率由6 357 kW降至5 460 kW，"
        "在30%充填率下使用30 mm瓷球与43 d实测数据完成验证。\n",
        encoding="utf-8",
    )

    lint_ms: list[float] = []
    last_lint: dict[str, Any] = {}
    for _ in range(repeats):
        proc, dt = _run_py(
            LINT_SCRIPT,
            str(draft_path),
            "--lexicon",
            str(lex_path),
            "--tokenizer",
            "builtin",
            "--json",
        )
        if proc.returncode != 0:
            raise RuntimeError(f"lint_draft failed (rc={proc.returncode}): {proc.stderr}")
        lint_ms.append(dt)
        last_lint = json.loads(proc.stdout)

    sp_proc, _ = _run_py(LINT_SCRIPT, str(clean_spacing_path), "--json")
    if sp_proc.returncode != 0:
        raise RuntimeError(f"lint_draft clean_spacing failed: {sp_proc.stderr}")
    sp_data = json.loads(sp_proc.stdout)

    findings = last_lint["findings"]
    telemetry = last_lint["telemetry"]

    planted_defects = [
        ("arrow_numeric", "420→280"),
        ("arrow_numeric", "400->300"),
        ("encoding_symbols", "min⁻¹"),
        ("encoding_symbols", "⌀"),
        ("exclusive_claims", "国内外首次"),
        ("buzzwords", "赋能"),
        ("meta_writing", "基于此"),
        ("meta_writing", "务实方向"),
        ("vague_citations", "研究表明该工艺"),
        ("pct_point_risk", "提高了 4%"),
        ("pct_point_risk", "降低 2.5%"),
        ("unsupported_degree", "显著"),
        ("guardrail_d_hints", "并非参数本身不足"),
        ("prose_colons", "耦合作用"),
        ("cjk_slashes", "混合/偏析"),
        ("heavy_parens", "长括号"),
        ("ai_compression_packs", "的同时"),
        ("causal_breaks", "缺因果连词"),
        ("bare_en_terms", "S-core"),
        ("super_long_sentences", "字 / "),
        ("lexicon_zero_df", "产能补偿"),
        ("lexicon_zero_df", "谷部"),
        ("lexicon_zero_df", "服役"),
    ]
    detected = sum(1 for rule, needle in planted_defects if _match_in_rule(findings, rule, needle))
    missed = [f"{r}:{n}" for r, n in planted_defects if not _match_in_rule(findings, r, n)]

    exemptions = [
        ("chem_arrow_excluded", _match_in_rule(findings, "arrow_numeric", "CaO", match_only=True)),
        ("normal_gap_excluded", _match_in_rule(findings, "exclusive_claims", "尚未", match_only=True)),
        ("cited_shell_excluded", _match_in_rule(findings, "vague_citations", "另有研究表明")),
        ("pct_points_explicit_excluded", _match_in_rule(findings, "pct_point_risk", "4 个百分点", match_only=True)),
        ("relative_pct_excluded", _match_in_rule(findings, "pct_point_risk", "相对提高 5%", match_only=True)),
        ("non_rate_metric_excluded", _match_in_rule(findings, "pct_point_risk", "32%", match_only=True)),
        ("cjk_unit_slash_excluded", _match_in_rule(findings, "cjk_slashes", "元/吨", match_only=True)),
        ("en_acronym_slash_excluded", _match_in_rule(findings, "cjk_slashes", "AG/SAG", match_only=True)),
        ("abstract_colon_excluded", _match_in_rule(findings, "prose_colons", "摘要")),
        ("short_label_colon_excluded", _match_in_rule(findings, "prose_colons", "参数配比")),
        ("benign_parens_excluded", _match_in_rule(findings, "heavy_parens", "DEM", match_only=True) or _match_in_rule(findings, "heavy_parens", "见表", match_only=True)),
        ("domain_term_not_buzzword", _match_in_rule(findings, "buzzwords", "驱动", match_only=True)),
        ("valid_causal_sentence_excluded", _match_in_rule(findings, "causal_breaks", "提高冲击能量")),
        ("acronym_hyphen_en_excluded", _match_in_rule(findings, "bare_en_terms", "CFD-DEM", match_only=True)),
        ("reference_section_skipped", _match_in_rule(findings, "exclusive_claims", "首次测试文献") or telemetry["refs_skipped"] < 1),
        ("code_block_skipped", _match_in_rule(findings, "arrow_numeric", "420→280") and any(x.get("loc", "").startswith("L00") and "首次" in x.get("snippet", "") for x in findings.get("arrow_numeric", []))),
        ("corpus_df_term_exempted", _match_in_rule(findings, "lexicon_zero_df", "颗粒床", match_only=True)),
        ("gb_unit_and_thousands_spacing_exempted", bool(sp_data["telemetry"]["cjk_spacing_flag"])),
    ]
    false_positives = [name for name, is_fp in exemptions if is_fp]

    # diff_revisions benchmark: Markdown pair + DOCX XML-noise pair
    old_md = tmp_root / "diff_old.md"
    new_md = tmp_root / "diff_new.md"
    old_md.write_text(
        "# 1 引言\n\n"
        "已有文献讨论了球磨机衬板磨损规律[1]。\n\n"
        "这一机制为工程设计建立了可靠桥梁[2]。\n\n"
        "该模型同时预测了功率分布特征与矿浆滞留时间，并在多种工业转速下给出了与现场实测相近的结果[3]。\n\n"
        "工况甲与工况乙能耗相近。\n\n"
        "| 工况 | 功率 |\n"
        "|---|---|\n"
        "| A | 300 kW |\n\n"
        "## 参考文献\n"
        "[1] 甲. 旧文献条目[J]. 示例刊, 2024.\n",
        encoding="utf-8",
    )
    new_md.write_text(
        "# 1 引言\n\n"
        "已有文献讨论了球磨机衬板磨损规律[4]。\n\n"
        "这一机制为工程设计提供了定量依据[5]。\n\n"
        "该模型同时预测了功率分布特征与矿浆滞留时间。并在多种工业转速下给出了与现场实测相近的结果[6]。\n\n"
        "工况甲与工况乙能耗相近。\n\n"
        "| 工况 | 功率 |\n"
        "|---|---|\n"
        "| A | 280 kW |\n\n"
        "## 参考文献\n"
        "[4] 乙. 新文献条目[J]. 示例刊, 2025.\n",
        encoding="utf-8",
    )

    old_docx = tmp_root / "diff_old.docx"
    new_docx = tmp_root / "diff_new.docx"
    d1 = Document()
    d1.add_paragraph("1 引言")
    p1 = d1.add_paragraph()
    _add_run_text(p1._p, "现有研究表明")
    _add_proof_err(p1._p, "gramStart")
    _add_run_text(p1._p, "该参数")
    _add_proof_err(p1._p, "gramEnd")
    _add_zotero_field(p1._p, ' ADDIN ZOTERO_ITEM {"citationID":"aaa"} ', "[12]")
    _add_deleted_text(p1._p, "已删除的草稿词")
    _add_run_text(p1._p, "对结果具有一定影响。")
    d1.save(str(old_docx))

    d2 = Document()
    d2.add_paragraph("1 引言")
    p2 = d2.add_paragraph()
    _add_run_text(p2._p, "现有研究表明该参数")
    _add_zotero_field(p2._p, ' ADDIN ZOTERO_ITEM {"citationID":"zzz"} ', "[18]")
    _add_run_text(p2._p, "对结果具有一定影响。")
    d2.save(str(new_docx))

    diff_ms: list[float] = []
    last_diff_md: dict[str, Any] = {}
    for _ in range(repeats):
        dp, dt = _run_py(DIFF_SCRIPT, str(old_md), str(new_md), "--ignore-cite-nums", "--json")
        if dp.returncode != 0:
            raise RuntimeError(f"diff_revisions md failed (rc={dp.returncode}): {dp.stderr}")
        diff_ms.append(dt)
        last_diff_md = json.loads(dp.stdout)

    dx, _ = _run_py(DIFF_SCRIPT, str(old_docx), str(new_docx), "--ignore-cite-nums", "--json")
    if dx.returncode != 0:
        raise RuntimeError(f"diff_revisions docx failed (rc={dx.returncode}): {dx.stderr}")
    diff_docx_res = json.loads(dx.stdout)

    md_counts = last_diff_md["counts"]
    diff_checks = [
        ("pure_cite_renumber_ignored", last_diff_md["meta"]["total_items"] == 3),
        ("refs_section_skipped", last_diff_md["meta"]["refs_skipped_old"] == 1 and last_diff_md["meta"]["refs_skipped_new"] == 1),
        ("wording_edit_detected", md_counts.get("换词/改写", 0) == 1),
        ("sentence_split_detected", md_counts.get("拆句", 0) == 1),
        ("table_cell_edit_detected", md_counts.get("表格改动", 0) == 1),
        ("docx_noise_filtered_to_zero", diff_docx_res["meta"]["total_items"] == 0),
    ]
    diff_ok_count = sum(1 for _, ok in diff_checks if ok)

    recall = detected / len(planted_defects)
    fp_rate = len(false_positives) / len(exemptions)
    diff_acc = diff_ok_count / len(diff_checks)
    passed = (
        telemetry["lexicon_status"] == "active"
        and detected == len(planted_defects)
        and len(false_positives) == 0
        and diff_ok_count == len(diff_checks)
    )

    return {
        "passed": passed,
        "lint_draft": {
            "lexicon_status": telemetry["lexicon_status"],
            "planted_defects_total": len(planted_defects),
            "defects_detected": detected,
            "recall": round(recall, 4),
            "missed": missed,
            "exemptions_total": len(exemptions),
            "exemption_false_positives": len(false_positives),
            "false_positive_rate": round(fp_rate, 4),
            "false_positive_details": false_positives,
            "latency": _latency_stats(lint_ms),
        },
        "diff_revisions": {
            "checks_total": len(diff_checks),
            "checks_passed": diff_ok_count,
            "accuracy": round(diff_acc, 4),
            "details": [{"name": n, "passed": ok} for n, ok in diff_checks],
            "latency": _latency_stats(diff_ms),
        },
    }


def _run_negative_boundaries(tmp_root: Path) -> dict[str, Any]:
    """Run negative boundary suite; verify non-zero rc, no Traceback, unchanged SHA-256."""
    neg_dir = tmp_root / "negative"
    neg_dir.mkdir(parents=True, exist_ok=True)

    empty_docx = neg_dir / "empty.docx"
    empty_docx.write_bytes(b"")
    corrupt_docx = neg_dir / "corrupt.docx"
    corrupt_docx.write_bytes(b"PK\x03\x04not_a_valid_zip")
    valid_docx = neg_dir / "valid.docx"
    Document().save(str(valid_docx))
    valid_md = neg_dir / "valid.md"
    valid_md.write_text("示例正文\n", encoding="utf-8")
    bad_lex = neg_dir / "bad_utf8_lex.json"
    bad_lex.write_bytes(b"\xff\xfe{invalid utf8}")
    bad_ext = neg_dir / "paper.pdf"
    bad_ext.write_bytes(b"%PDF-1.4")
    bad_utf8_md = neg_dir / "bad_utf8.md"
    bad_utf8_md.write_bytes(b"\xff\xfe\x80\x81 invalid utf8\n")

    cases: list[tuple[str, Path, list[str], int | None, Path | None]] = [
        ("docx_audit_missing_file", AUDIT_SCRIPT, [str(neg_dir / "missing.docx")], 1, None),
        ("docx_audit_empty_docx", AUDIT_SCRIPT, [str(empty_docx)], 1, empty_docx),
        ("docx_audit_corrupt_docx", AUDIT_SCRIPT, [str(corrupt_docx)], 1, corrupt_docx),
        ("docx_audit_invalid_flag", AUDIT_SCRIPT, ["--no-such-flag"], 2, None),
        ("docx_fix_missing_backup_dir", FIX_SCRIPT, [str(valid_docx), "--fix-encoding"], 2, valid_docx),
        ("docx_fix_invalid_preset", FIX_SCRIPT, [str(valid_docx), "--backup-dir", str(neg_dir / "bak"), "--preset", "bad"], 2, valid_docx),
        ("docx_fix_corrupt_docx", FIX_SCRIPT, [str(corrupt_docx), "--backup-dir", str(neg_dir / "bak2"), "--fix-encoding"], 1, corrupt_docx),
        ("lint_draft_missing_file", LINT_SCRIPT, [str(neg_dir / "missing.md")], 1, None),
        ("lint_draft_unsupported_ext", LINT_SCRIPT, [str(bad_ext)], 1, bad_ext),
        ("lint_draft_invalid_utf8_lexicon", LINT_SCRIPT, [str(valid_md), "--lexicon", str(bad_lex)], 1, bad_lex),
        ("lint_draft_invalid_flag", LINT_SCRIPT, ["--no-such-flag"], 2, None),
        ("diff_revisions_missing_file", DIFF_SCRIPT, [str(valid_md), str(neg_dir / "missing.md")], 1, valid_md),
    ]

    results: list[dict[str, Any]] = []
    passed_count = 0
    for name, script, args, expected_rc, watch_file in cases:
        sha_before = _sha256(watch_file) if watch_file else None
        proc, _ = _run_py(script, *args)
        sha_after = _sha256(watch_file) if watch_file else None
        no_tb = ("Traceback (most recent call last)" not in proc.stderr) and (
            "Traceback (most recent call last)" not in proc.stdout
        )
        rc_ok = (proc.returncode != 0) if expected_rc is None else (proc.returncode == expected_rc)
        sha_ok = (sha_before == sha_after) if watch_file else True
        ok = rc_ok and no_tb and sha_ok
        if ok:
            passed_count += 1
        results.append(
            {
                "name": name,
                "returncode": proc.returncode,
                "expected_rc": expected_rc,
                "no_traceback": no_tb,
                "sha256_unchanged": sha_ok,
                "passed": ok,
            }
        )

    # Observed graceful UTF-8 fallback on text inputs (documented honestly; scripts use errors='replace')
    sha_u_before = _sha256(bad_utf8_md)
    proc_u_lint, _ = _run_py(LINT_SCRIPT, str(bad_utf8_md), "--json")
    proc_u_diff, _ = _run_py(DIFF_SCRIPT, str(bad_utf8_md), str(valid_md), "--json")
    sha_u_after = _sha256(bad_utf8_md)
    no_tb_u = (
        "Traceback (most recent call last)" not in proc_u_lint.stderr
        and "Traceback (most recent call last)" not in proc_u_diff.stderr
    )

    return {
        "passed": passed_count == len(cases) and no_tb_u and (sha_u_before == sha_u_after),
        "cases_total": len(cases),
        "cases_passed": passed_count,
        "pass_rate": round(passed_count / len(cases), 4),
        "cases": results,
        "tolerant_decode_observations": {
            "lint_draft_invalid_utf8_md_rc": proc_u_lint.returncode,
            "diff_revisions_invalid_utf8_md_rc": proc_u_diff.returncode,
            "no_traceback": no_tb_u,
            "sha256_unchanged": sha_u_before == sha_u_after,
            "note": "Text readers use encoding='utf-8', errors='replace', so invalid UTF-8 .md exits 0 with replacement chars.",
        },
    }


def _render_report(results: dict[str, Any]) -> str:
    env = results["env"]
    t1 = results["track1_paper_docx"]
    t2_lint = results["track2_paper_language"]["lint_draft"]
    t2_diff = results["track2_paper_language"]["diff_revisions"]
    neg = results["negative_boundaries"]
    obs = neg["tolerant_decode_observations"]

    lines = [
        "# draftgauge 实测基准报告",
        "",
        "本报告由 `benchmarks/run_bench.py` 从确定性合成样本运行生成，数据对应 `benchmarks/results.json`。",
        "",
        "## 运行环境（脱敏）",
        "",
        f"- 操作系统：`{env['os']}`",
        f"- 架构：`{env['arch']}`",
        f"- CPU 核心数：`{env['cpu_count']}`",
        f"- Python 版本：`{env['python_version']}`",
        f"- 重复次数：`{results['repeats']}`",
        "",
        "## 复现命令",
        "",
        "```bash",
        "python benchmarks/run_bench.py --out-dir benchmarks --repeats 5",
        "```",
        "",
        "## Track 1：`paper-docx` 体检与修复",
        "",
        "- 覆盖脚本：`scripts/docx_audit.py`、`scripts/docx_fix.py`",
        f"- 自动修复闭环率：**{t1['autofix_closed']}/{t1['autofix_targets_total']} ({t1['autofix_closure_rate']*100:.1f}%)**",
        f"- 保护项误改率：**{t1['protected_items_modified']}/{t1['protected_items_total']} ({t1['protected_false_mod_rate']*100:.1f}%)**",
        f"- 只读阻断项（`X` 级）检出率：**{t1['readonly_blockers_detected']}/{t1['readonly_blockers_total']}**（保留给作者在 Word 中人工处理）",
        "",
        "| 步骤 | 中位数 (ms) | P95 (ms) | 最小 (ms) | 最大 (ms) |",
        "|---|---:|---:|---:|---:|",
        f"| 改前 `docx_audit.py` | {t1['latency']['audit_pre']['median_ms']:.2f} | {t1['latency']['audit_pre']['p95_ms']:.2f} | {t1['latency']['audit_pre']['min_ms']:.2f} | {t1['latency']['audit_pre']['max_ms']:.2f} |",
        f"| `docx_fix.py --yes` | {t1['latency']['docx_fix']['median_ms']:.2f} | {t1['latency']['docx_fix']['p95_ms']:.2f} | {t1['latency']['docx_fix']['min_ms']:.2f} | {t1['latency']['docx_fix']['max_ms']:.2f} |",
        f"| 复检 `docx_audit.py` | {t1['latency']['audit_post']['median_ms']:.2f} | {t1['latency']['audit_post']['p95_ms']:.2f} | {t1['latency']['audit_post']['min_ms']:.2f} | {t1['latency']['audit_post']['max_ms']:.2f} |",
        f"| 完整闭环总耗时 | {t1['latency']['full_roundtrip']['median_ms']:.2f} | {t1['latency']['full_roundtrip']['p95_ms']:.2f} | {t1['latency']['full_roundtrip']['min_ms']:.2f} | {t1['latency']['full_roundtrip']['max_ms']:.2f} |",
        "",
        "自动修复核对项涵盖 Unicode 上下标、不可见字符、正文同形异码、中西文手动空格、ECMA-376 顺序、生成器自述、空作者名与模板缩略图。",
        "保护核对项涵盖备份 SHA-256、Zotero 域数量与 `instrText` 原文、`w:tab`、单位空格、千位空格、参考文献变音字母及纯文本化学式 `Al2O3`。",
        "",
        "## Track 2：`paper-language` 规则检出与手改 Diff",
        "",
        "- 覆盖脚本：`scripts/lint_draft.py`、`scripts/diff_revisions.py`",
        f"- `lint_draft.py` 规则检出率（Recall）：**{t2_lint['defects_detected']}/{t2_lint['planted_defects_total']} ({t2_lint['recall']*100:.1f}%)**",
        f"- `lint_draft.py` 豁免误报率：**{t2_lint['exemption_false_positives']}/{t2_lint['exemptions_total']} ({t2_lint['false_positive_rate']*100:.1f}%)**",
        f"- `lint_draft.py` 耗时：中位数 **{t2_lint['latency']['median_ms']:.2f} ms** / P95 **{t2_lint['latency']['p95_ms']:.2f} ms**",
        f"- `diff_revisions.py` 场景校验：**{t2_diff['checks_passed']}/{t2_diff['checks_total']} ({t2_diff['accuracy']*100:.1f}%)**",
        f"- `diff_revisions.py` 耗时：中位数 **{t2_diff['latency']['median_ms']:.2f} ms** / P95 **{t2_diff['latency']['p95_ms']:.2f} ms**",
        "",
        "## 负向边界拦截",
        "",
        f"- 拦截通过率：**{neg['cases_passed']}/{neg['cases_total']} ({neg['pass_rate']*100:.1f}%)**（满足预期非零退出码、无 `Traceback` 且原文件 SHA-256 未变）",
        "",
        "| 用例 | 退出码 | 预期 | 无 Traceback | SHA-256 未变 | 结果 |",
        "|---|---:|---:|---|---|---|",
    ]
    for c in neg["cases"]:
        lines.append(
            f"| `{c['name']}` | {c['returncode']} | {c['expected_rc']} | "
            f"{'是' if c['no_traceback'] else '否'} | {'是' if c['sha256_unchanged'] else '否'} | "
            f"{'通过' if c['passed'] else '失败'} |"
        )
    lines.extend(
        [
            "",
            "## 范围边界与已知现象",
            "",
            "- 本套件使用确定性合成 `.docx`、Markdown 和 `domain_lexicon.json`，未包含真实版权 PDF 语料。",
            "- 未覆盖 `scripts/discover_pdfs.py` 与 `scripts/corpus_stats.py` 的 PDF 批扫吞吐，也不测试 `jieba` 外部词典性能（固定 `--tokenizer builtin`）。",
            "- `docx_fix.py` 按设计不删除批注（`word/comments.xml`）、修订痕迹（`w:ins` / `w:del`）与隐藏文字（`w:vanish`），这些项由 `docx_audit.py` 标为 `X` 交由作者处理。",
            f"- 非法 UTF-8 的 `.md` 会触发容错替换（`errors='replace'`），`lint_draft.py` 返回 `{obs['lint_draft_invalid_utf8_md_rc']}`、`diff_revisions.py` 返回 `{obs['diff_revisions_invalid_utf8_md_rc']}`。均无 `Traceback` 且原文件未变。",
            "- 非法 UTF-8 的 `--lexicon` JSON 返回退出码 `1`，无 `Traceback` 且原文件未变。",
            "",
        ]
    )
    return "\n".join(lines)


def build_parser() -> argparse.ArgumentParser:
    ap = argparse.ArgumentParser(
        description="Run reproducible dual-track benchmarks for draftgauge.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "Examples:\n"
            "  python benchmarks/run_bench.py\n"
            "  python benchmarks/run_bench.py --out-dir benchmarks --repeats 5"
        ),
    )
    ap.add_argument(
        "--out-dir",
        default="benchmarks",
        help="Directory to write results.json and REPORT.md (default: benchmarks)",
    )
    ap.add_argument(
        "--repeats",
        type=int,
        default=5,
        help="Number of timed repetitions per track (default: 5, must be >= 1)",
    )
    return ap


def main(argv: list[str] | None = None) -> int:
    ap = build_parser()
    args = ap.parse_args(argv)

    if args.repeats < 1:
        print(f"[run_bench] Invalid --repeats value: {args.repeats} (must be >= 1)", file=sys.stderr)
        return 2

    out_dir = Path(args.out_dir)
    if out_dir.exists() and not out_dir.is_dir():
        print(f"[run_bench] --out-dir is not a directory: {out_dir}", file=sys.stderr)
        return 2
    try:
        out_dir.mkdir(parents=True, exist_ok=True)
        probe = out_dir / ".write_probe"
        probe.write_text("ok", encoding="utf-8")
        probe.unlink()
    except OSError as exc:
        print(f"[run_bench] Output directory is not writable: {exc}", file=sys.stderr)
        return 2

    try:
        with tempfile.TemporaryDirectory(prefix="draftgauge_bench_") as td:
            tmp_root = Path(td)
            track1 = _run_track1(tmp_root, args.repeats)
            track2 = _run_track2(tmp_root, args.repeats)
            neg = _run_negative_boundaries(tmp_root)
    except Exception as exc:
        print(f"[run_bench] Benchmark execution error: {exc}", file=sys.stderr)
        return 1

    all_passed = bool(track1["passed"] and track2["passed"] and neg["passed"])
    results: dict[str, Any] = {
        "schema_version": "1.0",
        "repo": "draftgauge",
        "repeats": args.repeats,
        "all_passed": all_passed,
        "env": {
            "os": platform.system(),
            "arch": platform.machine(),
            "cpu_count": os.cpu_count() or 0,
            "python_version": platform.python_version(),
        },
        "scripts_tested": [
            "scripts/docx_audit.py",
            "scripts/docx_fix.py",
            "scripts/lint_draft.py",
            "scripts/diff_revisions.py",
        ],
        "track1_paper_docx": track1,
        "track2_paper_language": track2,
        "negative_boundaries": neg,
    }

    report_md = _render_report(results)
    try:
        (out_dir / "results.json").write_text(
            json.dumps(results, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
        (out_dir / "REPORT.md").write_text(report_md, encoding="utf-8")
    except OSError as exc:
        print(f"[run_bench] Failed to write benchmark outputs: {exc}", file=sys.stderr)
        return 2

    print(
        f"[run_bench] all_passed={all_passed} "
        f"track1_closure={track1['autofix_closed']}/{track1['autofix_targets_total']} "
        f"track1_false_mod={track1['protected_items_modified']}/{track1['protected_items_total']} "
        f"lint_recall={track2['lint_draft']['defects_detected']}/{track2['lint_draft']['planted_defects_total']} "
        f"lint_fp={track2['lint_draft']['exemption_false_positives']}/{track2['lint_draft']['exemptions_total']} "
        f"diff={track2['diff_revisions']['checks_passed']}/{track2['diff_revisions']['checks_total']} "
        f"neg={neg['cases_passed']}/{neg['cases_total']}"
    )
    return 0 if all_passed else 1


if __name__ == "__main__":
    sys.exit(main())
