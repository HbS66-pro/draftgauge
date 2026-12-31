#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Regression tests for scripts/diff_revisions.py (DOCX + Markdown inputs)."""
import hashlib
import json
import subprocess
import sys
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

REPO_ROOT = Path(__file__).resolve().parents[1]
DIFF_SCRIPT = REPO_ROOT / "scripts" / "diff_revisions.py"


def _run(cmd):
    return subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", check=False)


def _add_proof_err(p_elem, err_type="spellStart"):
    pe = OxmlElement("w:proofErr")
    pe.set(qn("w:type"), err_type)
    p_elem.append(pe)


def _add_run_text(p_elem, text: str):
    r = OxmlElement("w:r")
    t = OxmlElement("w:t")
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = text
    r.append(t)
    p_elem.append(r)


def _add_zotero_field(p_elem, instr_json: str, display: str):
    r1 = OxmlElement("w:r")
    fc1 = OxmlElement("w:fldChar")
    fc1.set(qn("w:fldCharType"), "begin")
    r1.append(fc1)
    p_elem.append(r1)

    r2 = OxmlElement("w:r")
    it = OxmlElement("w:instrText")
    it.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    it.text = instr_json
    r2.append(it)
    p_elem.append(r2)

    r3 = OxmlElement("w:r")
    fc2 = OxmlElement("w:fldChar")
    fc2.set(qn("w:fldCharType"), "separate")
    r3.append(fc2)
    p_elem.append(r3)

    _add_run_text(p_elem, display)

    r4 = OxmlElement("w:r")
    fc3 = OxmlElement("w:fldChar")
    fc3.set(qn("w:fldCharType"), "end")
    r4.append(fc3)
    p_elem.append(r4)


def _add_deleted_text(p_elem, text: str):
    d = OxmlElement("w:del")
    r = OxmlElement("w:r")
    dt = OxmlElement("w:delText")
    dt.text = text
    r.append(dt)
    d.append(r)
    p_elem.append(d)


def test_docx_prooferr_zotero_del_and_ignore_cite_nums(tmp_path: Path):
    old_doc = tmp_path / "old.docx"
    new_doc = tmp_path / "new.docx"

    d1 = Document()
    d1.add_paragraph("1 引言")
    # Paragraph with Zotero field, proofErr split, and deleted revision text
    p1 = d1.add_paragraph()
    _add_run_text(p1._p, "现有研究表明")
    _add_proof_err(p1._p, "gramStart")
    _add_run_text(p1._p, "该参数")
    _add_proof_err(p1._p, "gramEnd")
    _add_zotero_field(p1._p, ' ADDIN ZOTERO_ITEM {"citationID":"aaa","old":"foo"} ', "[12]")
    _add_deleted_text(p1._p, "已删除的草稿词")
    _add_run_text(p1._p, "对结果具有一定影响。")
    # Paragraph with both cite renumber and real wording change
    p1b = d1.add_paragraph()
    _add_run_text(p1b._p, "这一机制为工程设计建立了可靠桥梁")
    _add_zotero_field(p1b._p, ' ADDIN ZOTERO_ITEM {"citationID":"bbb"} ', "[15]")
    _add_run_text(p1b._p, "。")
    # Table
    t1 = d1.add_table(rows=2, cols=2)
    t1.cell(0, 0).text = "工况"
    t1.cell(0, 1).text = "说明"
    t1.cell(1, 0).text = "A"
    t1.cell(1, 1).text = "旧值"
    # References (skipped by default)
    d1.add_paragraph("参考文献")
    d1.add_paragraph("[1] 张三. 测试文献A[J]. 示例刊, 2024.")
    d1.save(str(old_doc))

    d2 = Document()
    d2.add_paragraph("1 引言")
    # Identical visible meaning, only different Zotero instrText and renumber + no proofErr/del
    p2 = d2.add_paragraph()
    _add_run_text(p2._p, "现有研究表明该参数")
    _add_zotero_field(p2._p, ' ADDIN ZOTERO_ITEM {"citationID":"zzz","new":"bar"} ', "[18]")
    _add_run_text(p2._p, "对结果具有一定影响。")
    # Real edit + cite renumber
    p2b = d2.add_paragraph()
    _add_run_text(p2b._p, "这一机制为工程设计提供了定量依据")
    _add_zotero_field(p2b._p, ' ADDIN ZOTERO_ITEM {"citationID":"yyy"} ', "[20]")
    _add_run_text(p2b._p, "。")
    # Table change
    t2 = d2.add_table(rows=2, cols=2)
    t2.cell(0, 0).text = "工况"
    t2.cell(0, 1).text = "说明"
    t2.cell(1, 0).text = "A"
    t2.cell(1, 1).text = "新值"
    # Changed reference (must be skipped by default, included with --include-refs)
    d2.add_paragraph("参考文献")
    d2.add_paragraph("[1] 李四. 测试文献B[J]. 示例刊, 2025.")
    d2.save(str(new_doc))

    h_old_before = hashlib.sha256(old_doc.read_bytes()).hexdigest()
    h_new_before = hashlib.sha256(new_doc.read_bytes()).hexdigest()

    res = _run([sys.executable, str(DIFF_SCRIPT), str(old_doc), str(new_doc), "--ignore-cite-nums", "--json"])
    assert res.returncode == 0, res.stderr
    data = json.loads(res.stdout)
    assert data["meta"]["refs_skipped_old"] == 1
    assert data["meta"]["refs_skipped_new"] == 1
    # Should only detect 1 body wording edit + 1 table cell edit (no proofErr / instrText / cite-num noise)
    assert data["meta"]["total_items"] == 2, data["items"]
    body_items = [it for it in data["items"] if it["type"] != "表格改动"]
    tbl_items = [it for it in data["items"] if it["type"] == "表格改动"]
    assert len(body_items) == 1
    assert "可靠桥梁" in body_items[0]["old"]
    assert "定量依据" in body_items[0]["new"]
    assert "ZOTERO_ITEM" not in json.dumps(data, ensure_ascii=False)
    assert "已删除的草稿词" not in json.dumps(data, ensure_ascii=False)
    assert len(tbl_items) == 1
    assert tbl_items[0]["loc"] == "T01-R02-C02"

    # --include-refs picks up the reference edit
    res_ref = _run([
        sys.executable, str(DIFF_SCRIPT), str(old_doc), str(new_doc),
        "--ignore-cite-nums", "--include-refs", "--json",
    ])
    assert res_ref.returncode == 0, res_ref.stderr
    data_ref = json.loads(res_ref.stdout)
    assert data_ref["meta"]["refs_skipped_old"] == 0
    assert data_ref["meta"]["total_items"] == 3

    # Source files must remain untouched
    assert hashlib.sha256(old_doc.read_bytes()).hexdigest() == h_old_before
    assert hashlib.sha256(new_doc.read_bytes()).hexdigest() == h_new_before


def test_split_move_sentence_split_and_md_out(tmp_path: Path):
    old_md = tmp_path / "old.md"
    new_md = tmp_path / "new.md"
    out_md = tmp_path / "diff.md"

    moved = "这是将被移动到章节末尾的一段完整独立论述，用来验证跨块移段检测逻辑是否准确可靠。"
    para_to_split = (
        "第一部分讨论原料特性与给料波动对试验稳定性的影响，相关参数控制在合理范围内。"
        "第二部分进一步对比不同工况下的产品粒度分布差异，结果显示精细分级有助于降低过粉碎比例。"
    )
    long_sent = "由于传统单一介质在高细度条件下难以兼顾冲击与磨剥效率，同时受限于密度差异引起的偏析行为，因此在特定工况下需要结合级配调控手段。"

    old_md.write_text(
        f"# 1 概述\n\n{moved}\n\n{para_to_split}\n\n{long_sent}\n",
        encoding="utf-8",
    )
    new_md.write_text(
        "# 1 概述\n\n"
        "第一部分讨论原料特性与给料波动对试验稳定性的影响，相关参数控制在合理范围内。\n\n"
        "第二部分进一步对比不同工况下的产品粒度分布差异，结果显示精细分级有助于降低过粉碎比例。\n\n"
        "由于传统单一介质在高细度条件下难以兼顾冲击与磨剥效率。"
        "同时受限于密度差异引起的偏析行为，因此在特定工况下需要结合级配调控手段。\n\n"
        f"{moved}\n",
        encoding="utf-8",
    )

    res = _run([sys.executable, str(DIFF_SCRIPT), str(old_md), str(new_md), "--json"])
    assert res.returncode == 0, res.stderr
    data = json.loads(res.stdout)
    types = {it["type"] for it in data["items"]}
    assert "拆段" in types, data["items"]
    assert "拆句" in types, data["items"]
    assert "移段" in types, data["items"]

    res_out = _run([sys.executable, str(DIFF_SCRIPT), str(old_md), str(new_md), "--out", str(out_md)])
    assert res_out.returncode == 0, res_out.stderr
    md_text = out_md.read_text(encoding="utf-8")
    assert "# 手改 Diff 报告（只读）" in md_text
    assert "| # | 位置 | 类型 | 改前原句 | 作者亲改句 | 局部差异 |" in md_text


def test_adjacent_sentence_split_and_merged_cells_dedup(tmp_path: Path):
    old_doc = tmp_path / "old_adj.docx"
    new_doc = tmp_path / "new_adj.docx"

    d1 = Document()
    d1.add_paragraph("1.1 示例")
    d1.add_paragraph(
        "针对某细粒物料在常规条件下易出现过粉碎的问题，试验在指定浓度与充填率下配置了两类混合介质，"
        "与对照组相比使合格粒级产率提高3.0个百分点且单位能耗下降明显；"
        "此外，另一组对比试验验证了不同配比下的粗粒破碎速率差异，且结果保持稳定。"
    )
    t1 = d1.add_table(rows=2, cols=3)
    merged1 = t1.cell(0, 0).merge(t1.cell(0, 1))
    merged1.text = "合并表头旧"
    t1.cell(0, 2).text = "说明"
    t1.cell(1, 0).text = "A"
    t1.cell(1, 1).text = "B"
    t1.cell(1, 2).text = "C"
    d1.save(str(old_doc))

    d2 = Document()
    d2.add_paragraph("1.1 示例")
    d2.add_paragraph(
        "针对某细粒物料在常规条件下易出现过粉碎的问题，试验在指定浓度与充填率下配置了两类混合介质。"
        "与对照组相比，该方案使合格粒级产率提高3.0个百分点且单位能耗下降明显。"
        "此外，另一组对比试验验证了不同配比下的粗粒破碎速率差异，且结果保持稳定。"
    )
    t2 = d2.add_table(rows=2, cols=3)
    merged2 = t2.cell(0, 0).merge(t2.cell(0, 1))
    merged2.text = "合并表头新"
    t2.cell(0, 2).text = "说明"
    t2.cell(1, 0).text = "A"
    t2.cell(1, 1).text = "B"
    t2.cell(1, 2).text = "C"
    d2.save(str(new_doc))

    res = _run([sys.executable, str(DIFF_SCRIPT), str(old_doc), str(new_doc), "--json"])
    assert res.returncode == 0, res.stderr
    data = json.loads(res.stdout)
    body_types = [it["type"] for it in data["items"] if it["type"] != "表格改动"]
    tbl_items = [it for it in data["items"] if it["type"] == "表格改动"]
    assert "拆句" in body_types, data["items"]
    assert "删句" not in body_types and "增句" not in body_types, data["items"]
    # Merged header cell spans 2 columns, must only be reported ONCE
    assert len(tbl_items) == 1, tbl_items
    assert tbl_items[0]["old"] == "合并表头旧"
    assert tbl_items[0]["new"] == "合并表头新"


def test_multiparagraph_field_stack_with_include_refs(tmp_path: Path):
    old_doc = tmp_path / "old_mp.docx"
    new_doc = tmp_path / "new_mp.docx"

    def build_doc(path: Path, instr_payload: str, visible_ref: str):
        d = Document()
        d.add_paragraph("1 正文")
        d.add_paragraph("正文内容不变。")
        d.add_paragraph("参考文献")
        p_ref1 = d.add_paragraph()
        r1 = OxmlElement("w:r")
        fc1 = OxmlElement("w:fldChar")
        fc1.set(qn("w:fldCharType"), "begin")
        r1.append(fc1)
        p_ref1._p.append(r1)
        r2 = OxmlElement("w:r")
        it = OxmlElement("w:instrText")
        it.text = instr_payload
        r2.append(it)
        p_ref1._p.append(r2)
        p_ref2 = d.add_paragraph()
        r_mid = OxmlElement("w:r")
        fc_mid = OxmlElement("w:fldChar")
        fc_mid.set(qn("w:fldCharType"), "separate")
        r_mid.append(fc_mid)
        p_ref2._p.append(r_mid)
        _add_run_text(p_ref2._p, visible_ref)
        r_end = OxmlElement("w:r")
        fc_end = OxmlElement("w:fldChar")
        fc_end.set(qn("w:fldCharType"), "end")
        r_end.append(fc_end)
        p_ref2._p.append(r_end)
        d.save(str(path))

    build_doc(old_doc, " ADDIN ZOTERO_BIBL old_meta ", "[1] 参考文献甲。")
    build_doc(new_doc, " ADDIN ZOTERO_BIBL new_meta ", "[1] 参考文献甲。")

    res = _run([sys.executable, str(DIFF_SCRIPT), str(old_doc), str(new_doc), "--include-refs", "--json"])
    assert res.returncode == 0, res.stderr
    data = json.loads(res.stdout)
    assert data["meta"]["total_items"] == 0, data["items"]
