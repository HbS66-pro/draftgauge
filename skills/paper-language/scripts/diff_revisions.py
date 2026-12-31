#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""draftgauge: Read-only paragraph/sentence revision differ for academic drafts.

Companion to skills/paper-language Entry 4 (dual-layer revision learning loop).
Compares a baseline draft against an author-revised draft (.docx / .md / .txt)
and outputs a compact Markdown table (or JSON) of substantive edits.

Design guarantees:
  - Strictly read-only: never modifies source files or profile files.
  - Handles Word XML safely: skips <w:del>/<w:delText>, skips <w:instrText> and
    field-code instructions between fldChar begin/separate, and ignores
    <w:proofErr/> run splits automatically.
  - Skips references by default (--include-refs to compare them).
  - Supports --ignore-cite-nums to filter pure [n] renumbering noise.
  - Never outputs an "AI score" or auto-writes preference rules.

Usage:
    python diff_revisions.py baseline.docx revised.docx [--ignore-cite-nums] [--out diff_report.md]
    python diff_revisions.py baseline.md revised.md --json
"""
from __future__ import annotations

import argparse
import difflib
import json
import re
import sys
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except (AttributeError, OSError, ValueError):
    pass

W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

REF_SECTION_RE = re.compile(r"^\s*(?:#{1,3}\s*)?(?:参\s*考\s*文\s*献|references)\s*[:：]?\s*$", re.I)
MD_HEADING_RE = re.compile(r"^\s*(#{1,6})\s+(.+?)\s*$")
NUM_HEADING_RE = re.compile(r"^\s*(\d+(?:\.\d+)*)\s+([^\d\s].{0,48})$")
NAMED_HEADING_RE = re.compile(
    r"^\s*(?:摘\s*要|Abstract|关\s*键\s*词|Keywords|引\s*言|Introduction|"
    r"结\s*论|Conclusions?|致\s*谢|Acknowledgments?|附\s*录|Appendix)\s*[:：]?\s*$",
    re.I,
)
CITE_NUM_RE = re.compile(r"\[\s*\d+(?:\s*[,，\-–—~～]\s*\d+)*\s*\]")
CJK_RE = re.compile(r"[\u4e00-\u9fff]")

# Protect common English abbreviations from sentence splitting
EN_ABBR_RE = re.compile(
    r"\b(Fig|Figs|Tab|Eq|Ref|Refs|No|Vol|pp|vs|al|i\.e|e\.g|Dr|Prof|Mr|Ms|St)\.",
    re.I,
)
SENT_CJK_SPLIT_RE = re.compile(r"(?<=[。！？；\n])")
SENT_EN_SPLIT_RE = re.compile(r"(?<=[.!?])\s+(?=[A-Z0-9\"'(])")


def _extract_docx_para_text(p_elem, fld_stack: list[str] | None = None) -> str:
    """Extract visible text from a w:p element.

    Skips <w:del>, <w:delText>, <w:instrText>, and any text inside field
    instructions (between fldChar begin and fldChar separate). Automatically
    ignores <w:proofErr/> and merges fragmented runs. Pass a shared fld_stack
    across paragraphs to preserve multi-paragraph field state.
    """
    parts: list[str] = []
    # Stack of field states: 'instr' while between begin and separate, 'result' after separate
    if fld_stack is None:
        fld_stack = []

    def walk(node) -> None:
        tag = node.tag
        # Skip deleted revision content and raw field instruction nodes
        if tag in (f"{W_NS}del", f"{W_NS}delText", f"{W_NS}instrText", f"{W_NS}proofErr"):
            return
        if tag == f"{W_NS}fldChar":
            fld_type = node.get(f"{W_NS}fldCharType")
            if fld_type == "begin":
                fld_stack.append("instr")
            elif fld_type == "separate":
                if fld_stack:
                    fld_stack[-1] = "result"
            elif fld_type == "end":
                if fld_stack:
                    fld_stack.pop()
            return
        in_instr = bool(fld_stack) and ("instr" in fld_stack)
        if tag == f"{W_NS}t":
            if not in_instr and node.text:
                parts.append(node.text)
            return
        if tag == f"{W_NS}tab":
            if not in_instr:
                parts.append("\t")
            return
        if tag in (f"{W_NS}br", f"{W_NS}cr"):
            if not in_instr:
                parts.append("\n")
            return
        for child in node:
            walk(child)

    walk(p_elem)
    return "".join(parts)


def _detect_heading(text: str, style_name: str = "") -> str | None:
    """Return a concise section label if the paragraph looks like a heading."""
    s = text.strip()
    if not s or len(s) > 80:
        return None
    m_md = MD_HEADING_RE.match(s)
    if m_md:
        title = m_md.group(2).strip()
        m_num = NUM_HEADING_RE.match(title)
        if m_num:
            return m_num.group(1)
        return title[:20]
    is_heading_style = "heading" in (style_name or "").lower() or "标题" in (style_name or "")
    if NAMED_HEADING_RE.match(s):
        return re.sub(r"[\s:：]+", "", s)[:16]
    m_num = NUM_HEADING_RE.match(s)
    if m_num and (is_heading_style or not re.search(r"[。！？；,，]", s)):
        # Avoid mistaking captions like "1 mm ..." for headings
        num_part, rest = m_num.group(1), m_num.group(2)
        if is_heading_style or not re.match(r"^(?:mm|cm|m|km|kg|g|min|h|s|kW|MPa|%|℃)\b", rest):
            if len(rest) <= 32:
                return num_part
    if is_heading_style:
        return s[:20]
    return None


def extract_docx(path: Path, include_refs: bool = False, include_tables: bool = True):
    """Read-only extraction of paragraphs and tables from a .docx file."""
    try:
        from docx import Document
    except ImportError as exc:
        raise RuntimeError("python-docx is required to diff .docx files (pip install python-docx)") from exc

    doc = Document(str(path))
    paras = []
    current_sec = "开头"
    in_refs = False
    refs_skipped = 0
    fld_stack: list[str] = []

    for idx, para in enumerate(doc.paragraphs, 1):
        txt = _extract_docx_para_text(para._p, fld_stack=fld_stack).replace("\r\n", "\n").strip()
        if not txt:
            continue
        if not include_refs and REF_SECTION_RE.match(txt):
            in_refs = True
            current_sec = "参考文献"
            continue
        if in_refs:
            refs_skipped += 1
            continue
        style_name = para.style.name if para.style is not None else ""
        heading = _detect_heading(txt, style_name)
        if heading:
            current_sec = heading
        paras.append({"loc": f"{current_sec}/P{idx:03d}", "idx": idx, "sec": current_sec, "text": txt})

    tables = []
    if include_tables:
        for t_idx, tbl in enumerate(doc.tables, 1):
            seen_tcs: set = set()
            rows = []
            for row in tbl.rows:
                cells = []
                for cell in row.cells:
                    tc = cell._tc
                    if tc in seen_tcs:
                        cells.append("")
                        continue
                    seen_tcs.add(tc)
                    c_stack: list[str] = []
                    c_parts: list[str] = []
                    for p in cell.paragraphs:
                        ptxt = _extract_docx_para_text(p._p, fld_stack=c_stack).replace("\r\n", "\n").strip()
                        if ptxt:
                            c_parts.append(ptxt)
                    cells.append("\n".join(c_parts))
                rows.append(cells)
            tables.append({"table_idx": t_idx, "rows": rows})

    return paras, tables, refs_skipped


def _parse_md_table_row(line: str) -> list[str]:
    inner = line.strip()
    if inner.startswith("|"):
        inner = inner[1:]
    if inner.endswith("|"):
        inner = inner[:-1]
    return [c.strip() for c in inner.split("|")]


def extract_text(path: Path, include_refs: bool = False, include_tables: bool = True):
    """Read-only extraction of paragraphs and Markdown tables from .md/.txt."""
    raw = path.read_text(encoding="utf-8", errors="replace").replace("\r\n", "\n")
    paras = []
    tables = []
    current_sec = "开头"
    in_refs = False
    in_code = False
    refs_skipped = 0
    current_table_rows: list[list[str]] = []

    def flush_table():
        if current_table_rows:
            tables.append({"table_idx": len(tables) + 1, "rows": list(current_table_rows)})
            current_table_rows.clear()

    for idx, line in enumerate(raw.split("\n"), 1):
        stripped = line.strip()
        if stripped.startswith("```"):
            flush_table()
            in_code = not in_code
            continue
        if in_code:
            continue
        if not stripped:
            flush_table()
            continue
        if not include_refs and REF_SECTION_RE.match(stripped):
            flush_table()
            in_refs = True
            current_sec = "参考文献"
            continue
        if in_refs:
            refs_skipped += 1
            continue
        if stripped.startswith("|") and stripped.endswith("|"):
            if re.match(r"^\|[:\-\|\s]+\|$", stripped):
                continue
            if include_tables:
                current_table_rows.append(_parse_md_table_row(stripped))
            continue
        flush_table()
        heading = _detect_heading(stripped)
        if heading:
            current_sec = heading
        paras.append({"loc": f"{current_sec}/L{idx:04d}", "idx": idx, "sec": current_sec, "text": stripped})

    flush_table()
    return paras, tables, refs_skipped


def load_document(path: Path, include_refs: bool = False, include_tables: bool = True):
    suffix = path.suffix.lower()
    if suffix == ".docx":
        return extract_docx(path, include_refs=include_refs, include_tables=include_tables)
    return extract_text(path, include_refs=include_refs, include_tables=include_tables)


def normalize_for_diff(text: str, ignore_cite_nums: bool = False) -> str:
    """Normalize text lightly for alignment and filtering while preserving punctuation."""
    t = text.replace("\r\n", "\n")
    t = re.sub(r"[ \t]+", " ", t).strip()
    if ignore_cite_nums:
        t = CITE_NUM_RE.sub("[#]", t)
    return t


def similarity(a: str, b: str) -> float:
    if not a and not b:
        return 1.0
    if not a or not b:
        return 0.0
    return difflib.SequenceMatcher(None, a, b, autojunk=False).ratio()


def split_sentences(text: str) -> list[str]:
    """Split Chinese or English paragraph text into clean sentences."""
    if not text.strip():
        return []
    # First split on Chinese sentence endings and hard line breaks
    chunks = [c.strip() for c in SENT_CJK_SPLIT_RE.split(text) if c.strip()]
    out: list[str] = []
    for chunk in chunks:
        cjk_count = len(CJK_RE.findall(chunk))
        # Apply English sentence splitting for non-CJK or mostly-English segments
        if cjk_count <= 4 and re.search(r"[.!?]\s+[A-Z]", chunk):
            masked = EN_ABBR_RE.sub(lambda m: m.group(0).replace(".", "\x00"), chunk)
            parts = [p.replace("\x00", ".").strip() for p in SENT_EN_SPLIT_RE.split(masked) if p.strip()]
            out.extend(parts)
        else:
            out.append(chunk)
    return out


def format_inline_diff(old: str, new: str, max_spans: int = 5, ctx: int = 6) -> str:
    """Build a compact local diff snippet like [-old-]→{+new+}."""
    sm = difflib.SequenceMatcher(None, old, new, autojunk=False)
    spans = []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            continue
        o_seg = old[i1:i2].replace("\n", "↵")
        n_seg = new[j1:j2].replace("\n", "↵")
        if len(o_seg) > 40:
            o_seg = o_seg[:37] + "…"
        if len(n_seg) > 40:
            n_seg = n_seg[:37] + "…"
        if tag == "delete":
            spans.append(f"[-{o_seg}-]")
        elif tag == "insert":
            spans.append(f"{{+{n_seg}+}}")
        else:
            # Add tiny context if edit is a single punctuation or 1-char swap
            if len(o_seg) <= 2 and len(n_seg) <= 2:
                lc = old[max(0, i1 - ctx):i1].replace("\n", "↵")
                rc = old[i2:min(len(old), i2 + ctx)].replace("\n", "↵")
                spans.append(f"{lc}[-{o_seg}-]→{{+{n_seg}+}}{rc}")
            else:
                spans.append(f"[-{o_seg}-]→{{+{n_seg}+}}")
        if len(spans) >= max_spans:
            break
    total_ops = sum(1 for tag, *_ in sm.get_opcodes() if tag != "equal")
    suffix = f" …(共{total_ops}处)" if total_ops > max_spans else ""
    return ("；".join(spans) + suffix) if spans else "（仅引用号或空白差异）"


def classify_sentence_change(old_n: str, new_n: str) -> str:
    if not old_n:
        return "增句"
    if not new_n:
        return "删句"
    lo, ln = len(old_n), len(new_n)
    if lo >= 12 and ln < lo * 0.82:
        return "精简"
    if lo >= 8 and ln > lo * 1.22:
        return "扩写"
    return "换词/改写"


def _diff_sentences(old_p: dict, new_p: dict, ignore_cite_nums: bool, min_sim: float) -> list[dict]:
    """Compare two paired paragraphs sentence-by-sentence."""
    old_sents = split_sentences(old_p["text"])
    new_sents = split_sentences(new_p["text"])
    old_norms = [normalize_for_diff(s, ignore_cite_nums) for s in old_sents]
    new_norms = [normalize_for_diff(s, ignore_cite_nums) for s in new_sents]

    if old_norms == new_norms:
        return []

    sm = difflib.SequenceMatcher(None, old_norms, new_norms, autojunk=False)
    items: list[dict] = []
    loc = new_p["loc"]

    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            continue
        o_slice = old_sents[i1:i2]
        n_slice = new_sents[j1:j2]
        on_slice = old_norms[i1:i2]
        nn_slice = new_norms[j1:j2]

        if tag == "delete":
            for o, on in zip(o_slice, on_slice):
                items.append({
                    "loc": loc,
                    "type": "删句",
                    "old": o,
                    "new": "",
                    "diff": format_inline_diff(on, ""),
                })
        elif tag == "insert":
            for n, nn in zip(n_slice, nn_slice):
                items.append({
                    "loc": loc,
                    "type": "增句",
                    "old": "",
                    "new": n,
                    "diff": format_inline_diff("", nn),
                })
        else:
            # Local contiguous 1->2..3 (拆句) and 2..3->1 (合句) pairing inside replace block,
            # so a split sentence next to another edited sentence is still detected accurately.
            used_o: set[int] = set()
            used_n: set[int] = set()

            # 1) 拆句 (1 old -> 2..3 contiguous new)
            for oi, on in enumerate(on_slice):
                if oi in used_o or len(on) < 16:
                    continue
                best = None
                for sn in range(len(nn_slice)):
                    if sn in used_n:
                        continue
                    for span in (2, 3):
                        if sn + span > len(nn_slice):
                            break
                        nidxs = list(range(sn, sn + span))
                        if any(k in used_n for k in nidxs):
                            break
                        joined = "".join(nn_slice[k] for k in nidxs)
                        sc = similarity(on, joined)
                        best_single = max(similarity(on, nn_slice[k]) for k in nidxs)
                        # Require joining to clearly beat matching any single sentence alone
                        if sc >= 0.65 and sc > best_single + 0.05 and (best is None or sc > best[0]):
                            best = (sc, nidxs)
                if best is not None:
                    _, nidxs = best
                    used_o.add(oi)
                    used_n.update(nidxs)
                    n_joined_raw = " ".join(n_slice[k] for k in nidxs)
                    n_joined_norm = " ".join(nn_slice[k] for k in nidxs)
                    items.append({
                        "loc": loc,
                        "type": "拆句",
                        "old": o_slice[oi],
                        "new": n_joined_raw,
                        "diff": format_inline_diff(on, n_joined_norm),
                    })

            # 2) 合句 (2..3 contiguous old -> 1 new)
            for ni, nn in enumerate(nn_slice):
                if ni in used_n or len(nn) < 16:
                    continue
                best = None
                for so in range(len(on_slice)):
                    if so in used_o:
                        continue
                    for span in (2, 3):
                        if so + span > len(on_slice):
                            break
                        oidxs = list(range(so, so + span))
                        if any(k in used_o for k in oidxs):
                            break
                        joined = "".join(on_slice[k] for k in oidxs)
                        sc = similarity(joined, nn)
                        best_single = max(similarity(on_slice[k], nn) for k in oidxs)
                        if sc >= 0.65 and sc > best_single + 0.05 and (best is None or sc > best[0]):
                            best = (sc, oidxs)
                if best is not None:
                    _, oidxs = best
                    used_n.add(ni)
                    used_o.update(oidxs)
                    o_joined_raw = " ".join(o_slice[k] for k in oidxs)
                    o_joined_norm = " ".join(on_slice[k] for k in oidxs)
                    items.append({
                        "loc": loc,
                        "type": "合句",
                        "old": o_joined_raw,
                        "new": n_slice[ni],
                        "diff": format_inline_diff(o_joined_norm, nn),
                    })

            # 3) Greedy best 1-to-1 pairing for remaining sentences inside the replace block
            pairs = []
            for oi, on in enumerate(on_slice):
                if oi in used_o:
                    continue
                for ni, nn in enumerate(nn_slice):
                    if ni in used_n:
                        continue
                    sc = similarity(on, nn)
                    if sc >= min_sim:
                        pairs.append((sc, oi, ni))
            pairs.sort(key=lambda x: x[0], reverse=True)
            matched = []
            for sc, oi, ni in pairs:
                if oi in used_o or ni in used_n:
                    continue
                used_o.add(oi)
                used_n.add(ni)
                matched.append((oi, ni))
            matched.sort()

            for oi, ni in matched:
                if on_slice[oi] == nn_slice[ni]:
                    continue
                items.append({
                    "loc": loc,
                    "type": classify_sentence_change(on_slice[oi], nn_slice[ni]),
                    "old": o_slice[oi],
                    "new": n_slice[ni],
                    "diff": format_inline_diff(on_slice[oi], nn_slice[ni]),
                })
            for oi in range(len(o_slice)):
                if oi not in used_o:
                    items.append({
                        "loc": loc,
                        "type": "删句",
                        "old": o_slice[oi],
                        "new": "",
                        "diff": format_inline_diff(on_slice[oi], ""),
                    })
            for ni in range(len(n_slice)):
                if ni not in used_n:
                    items.append({
                        "loc": loc,
                        "type": "增句",
                        "old": "",
                        "new": n_slice[ni],
                        "diff": format_inline_diff("", nn_slice[ni]),
                    })

    return items


def diff_paragraphs(old_paras: list[dict], new_paras: list[dict], ignore_cite_nums: bool, min_sim: float) -> list[dict]:
    old_norms = [normalize_for_diff(p["text"], ignore_cite_nums) for p in old_paras]
    new_norms = [normalize_for_diff(p["text"], ignore_cite_nums) for p in new_paras]

    sm = difflib.SequenceMatcher(None, old_norms, new_norms, autojunk=False)
    items: list[dict] = []
    unpaired_del: list[tuple[dict, str]] = []
    unpaired_ins: list[tuple[dict, str]] = []
    # Track matched paragraph anchors (old_ord, new_ord, old_p, new_p) to spot moved equal blocks
    anchors: list[tuple[int, int, dict, dict]] = []

    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            for k in range(i2 - i1):
                anchors.append((i1 + k, j1 + k, old_paras[i1 + k], new_paras[j1 + k]))
            continue
        o_slice = old_paras[i1:i2]
        n_slice = new_paras[j1:j2]
        on_slice = old_norms[i1:i2]
        nn_slice = new_norms[j1:j2]

        if tag == "delete":
            for op, on in zip(o_slice, on_slice):
                unpaired_del.append((op, on))
            continue
        if tag == "insert":
            for np_, nn in zip(n_slice, nn_slice):
                unpaired_ins.append((np_, nn))
            continue

        # Check paragraph split (1 -> many)
        if len(o_slice) == 1 and len(n_slice) > 1:
            joined_new = "".join(nn_slice)
            if similarity(on_slice[0], joined_new) >= 0.55:
                anchors.append((i1, j1, o_slice[0], n_slice[0]))
                locs = f"{n_slice[0]['loc']}→{n_slice[-1]['loc'].split('/')[-1]}"
                items.append({
                    "loc": locs,
                    "type": "拆段",
                    "old": o_slice[0]["text"],
                    "new": "\n¶ ".join(np_["text"] for np_ in n_slice),
                    "diff": f"1段拆为{len(n_slice)}段；" + format_inline_diff(on_slice[0], "".join(nn_slice)),
                })
                continue

        # Check paragraph merge (many -> 1)
        if len(o_slice) > 1 and len(n_slice) == 1:
            joined_old = "".join(on_slice)
            if similarity(joined_old, nn_slice[0]) >= 0.55:
                anchors.append((i1, j1, o_slice[0], n_slice[0]))
                locs = f"{o_slice[0]['loc']}→{n_slice[0]['loc']}"
                items.append({
                    "loc": locs,
                    "type": "并段",
                    "old": "\n¶ ".join(op["text"] for op in o_slice),
                    "new": n_slice[0]["text"],
                    "diff": f"{len(o_slice)}段并为1段；" + format_inline_diff(joined_old, nn_slice[0]),
                })
                continue

        # Greedy best pairing inside replace block
        pairs = []
        for oi, on in enumerate(on_slice):
            for ni, nn in enumerate(nn_slice):
                sc = similarity(on, nn)
                if sc >= min_sim:
                    pairs.append((sc, oi, ni))
        pairs.sort(key=lambda x: x[0], reverse=True)
        used_o, used_n = set(), set()
        matched = []
        for sc, oi, ni in pairs:
            if oi in used_o or ni in used_n:
                continue
            used_o.add(oi)
            used_n.add(ni)
            matched.append((oi, ni))
        matched.sort()

        for oi, ni in matched:
            anchors.append((i1 + oi, j1 + ni, o_slice[oi], n_slice[ni]))
            items.extend(_diff_sentences(o_slice[oi], n_slice[ni], ignore_cite_nums, min_sim))
        for oi in range(len(o_slice)):
            if oi not in used_o:
                unpaired_del.append((o_slice[oi], on_slice[oi]))
        for ni in range(len(n_slice)):
            if ni not in used_n:
                unpaired_ins.append((n_slice[ni], nn_slice[ni]))

    # Cross-block split detection (1 unpaired_del -> 2+ consecutive unpaired_ins)
    def _is_consecutive_new(items_list: list[tuple[dict, str]], start_i: int, count: int) -> bool:
        for k in range(count - 1):
            if items_list[start_i + k + 1][0]["idx"] - items_list[start_i + k][0]["idx"] > 3:
                return False
        return True

    used_d: set[int] = set()
    used_i: set[int] = set()

    # Track paragraph ordinal positions to distinguish true moves from anchor shifts
    old_pos_map = {p["idx"]: pos for pos, p in enumerate(old_paras)}
    new_pos_map = {p["idx"]: pos for pos, p in enumerate(new_paras)}

    # 1) Cross-block 拆段 (1 old -> 2..4 contiguous new)
    for di, (dp, dn) in enumerate(unpaired_del):
        if di in used_d or len(dn) < 20:
            continue
        best = None
        for si in range(len(unpaired_ins)):
            if si in used_i:
                continue
            for span in (2, 3, 4):
                if si + span > len(unpaired_ins):
                    break
                idxs = list(range(si, si + span))
                if any(k in used_i for k in idxs):
                    break
                if not _is_consecutive_new(unpaired_ins, si, span):
                    break
                joined = "".join(unpaired_ins[k][1] for k in idxs)
                sc = similarity(dn, joined)
                if sc >= 0.65 and (best is None or sc > best[0]):
                    best = (sc, idxs)
        if best is not None:
            sc, idxs = best
            used_d.add(di)
            used_i.update(idxs)
            n_slice = [unpaired_ins[k][0] for k in idxs]
            nn_joined = "".join(unpaired_ins[k][1] for k in idxs)
            anchors.append((old_pos_map.get(dp["idx"], 0), new_pos_map.get(n_slice[0]["idx"], 0), dp, n_slice[0]))
            locs = f"{n_slice[0]['loc']}→{n_slice[-1]['loc'].split('/')[-1]}"
            items.append({
                "loc": locs,
                "type": "拆段",
                "old": dp["text"],
                "new": "\n¶ ".join(np_["text"] for np_ in n_slice),
                "diff": f"1段拆为{len(n_slice)}段；" + format_inline_diff(dn, nn_joined),
            })

    # 2) Cross-block 并段 (2..4 contiguous old -> 1 new)
    for ii, (ip, inn) in enumerate(unpaired_ins):
        if ii in used_i or len(inn) < 20:
            continue
        best = None
        for sd in range(len(unpaired_del)):
            if sd in used_d:
                continue
            for span in (2, 3, 4):
                if sd + span > len(unpaired_del):
                    break
                idxs = list(range(sd, sd + span))
                if any(k in used_d for k in idxs):
                    break
                if not _is_consecutive_new(unpaired_del, sd, span):
                    break
                joined = "".join(unpaired_del[k][1] for k in idxs)
                sc = similarity(joined, inn)
                if sc >= 0.65 and (best is None or sc > best[0]):
                    best = (sc, idxs)
        if best is not None:
            sc, idxs = best
            used_i.add(ii)
            used_d.update(idxs)
            o_slice = [unpaired_del[k][0] for k in idxs]
            on_joined = "".join(unpaired_del[k][1] for k in idxs)
            anchors.append((old_pos_map.get(o_slice[0]["idx"], 0), new_pos_map.get(ip["idx"], 0), o_slice[0], ip))
            locs = f"{o_slice[0]['loc']}→{ip['loc']}"
            items.append({
                "loc": locs,
                "type": "并段",
                "old": "\n¶ ".join(op["text"] for op in o_slice),
                "new": ip["text"],
                "diff": f"{len(o_slice)}段并为1段；" + format_inline_diff(on_joined, inn),
            })

    # 3) Cross-block move / high-sim pairing (similarity >= 0.70)
    move_pairs = []
    for di, (dp, dn) in enumerate(unpaired_del):
        if di in used_d:
            continue
        for ii, (ip, inn) in enumerate(unpaired_ins):
            if ii in used_i:
                continue
            sc = similarity(dn, inn)
            if sc >= 0.70:
                move_pairs.append((sc, di, ii))
    move_pairs.sort(key=lambda x: x[0], reverse=True)
    for sc, di, ii in move_pairs:
        if di in used_d or ii in used_i:
            continue
        used_d.add(di)
        used_i.add(ii)
        dp, dn = unpaired_del[di]
        ip, inn = unpaired_ins[ii]
        if dn == inn:
            items.append({
                "loc": f"{dp['loc']}→{ip['loc']}",
                "type": "移段",
                "old": dp["text"],
                "new": ip["text"],
                "diff": "原样移段",
            })
        else:
            # Prefer fine-grained sentence diff (e.g. 拆句 / 换词) when paragraph didn't jump far
            o_pos = old_pos_map.get(dp["idx"], 0)
            n_pos = new_pos_map.get(ip["idx"], 0)
            anchors.append((o_pos, n_pos, dp, ip))
            s_diffs = _diff_sentences(dp, ip, ignore_cite_nums, min_sim)
            if s_diffs and (abs(o_pos - n_pos) <= 2 or sc < 0.85):
                items.extend(s_diffs)
            else:
                items.append({
                    "loc": f"{dp['loc']}→{ip['loc']}",
                    "type": "移段",
                    "old": dp["text"],
                    "new": ip["text"],
                    "diff": f"移段并微调（相似度 {sc:.2f}）：{format_inline_diff(dn, inn)}",
                })

    # Detect verbatim `equal` paragraphs that actually moved across other matched anchors (via LIS)
    if len(anchors) >= 3:
        sorted_a = sorted(anchors, key=lambda x: x[0])
        m = len(sorted_a)
        dp_len = [1] * m
        prev = [-1] * m
        for i in range(m):
            for j in range(i):
                if sorted_a[j][1] < sorted_a[i][1] and dp_len[j] + 1 > dp_len[i]:
                    dp_len[i] = dp_len[j] + 1
                    prev[i] = j
        best_end = max(range(m), key=lambda i: dp_len[i])
        in_lis: set[int] = set()
        cur = best_end
        while cur != -1:
            in_lis.add(cur)
            cur = prev[cur]
        for idx_a, (oo, no, op_a, np_a) in enumerate(sorted_a):
            if idx_a in in_lis:
                continue
            if normalize_for_diff(op_a["text"], ignore_cite_nums) == normalize_for_diff(np_a["text"], ignore_cite_nums):
                items.append({
                    "loc": f"{op_a['loc']}→{np_a['loc']}",
                    "type": "移段",
                    "old": op_a["text"],
                    "new": np_a["text"],
                    "diff": "原样移段",
                })
    for di, (dp, dn) in enumerate(unpaired_del):
        if di in used_d:
            continue
        items.append({
            "loc": dp["loc"],
            "type": "删句" if len(split_sentences(dp["text"])) <= 1 else "删段",
            "old": dp["text"],
            "new": "",
            "diff": f"整{'句' if len(split_sentences(dp['text'])) <= 1 else '段'}删除（{len(dn)}字）",
        })

    for ii, (ip, inn) in enumerate(unpaired_ins):
        if ii in used_i:
            continue
        items.append({
            "loc": ip["loc"],
            "type": "增句" if len(split_sentences(ip["text"])) <= 1 else "增段",
            "old": "",
            "new": ip["text"],
            "diff": f"整{'句' if len(split_sentences(ip['text'])) <= 1 else '段'}新增（{len(inn)}字）",
        })

    return items


def diff_tables(old_tables: list[dict], new_tables: list[dict], ignore_cite_nums: bool) -> list[dict]:
    items: list[dict] = []
    max_t = max(len(old_tables), len(new_tables))
    for ti in range(max_t):
        tnum = ti + 1
        if ti >= len(old_tables):
            items.append({
                "loc": f"T{tnum:02d}",
                "type": "表格改动",
                "old": "",
                "new": f"新增表格（{len(new_tables[ti]['rows'])}行）",
                "diff": "新增整表",
            })
            continue
        if ti >= len(new_tables):
            items.append({
                "loc": f"T{tnum:02d}",
                "type": "表格改动",
                "old": f"原表格（{len(old_tables[ti]['rows'])}行）",
                "new": "",
                "diff": "删除整表",
            })
            continue

        o_rows = old_tables[ti]["rows"]
        n_rows = new_tables[ti]["rows"]

        def row_key(r: list[str]) -> str:
            return normalize_for_diff(" | ".join(r), ignore_cite_nums)

        if len(o_rows) == len(n_rows):
            row_pairs = [(i, i) for i in range(len(o_rows))]
        else:
            o_keys = [row_key(r) for r in o_rows]
            n_keys = [row_key(r) for r in n_rows]
            sm = difflib.SequenceMatcher(None, o_keys, n_keys, autojunk=False)
            row_pairs = []
            for tag, i1, i2, j1, j2 in sm.get_opcodes():
                if tag == "equal":
                    continue
                if tag == "delete":
                    for ri in range(i1, i2):
                        items.append({
                            "loc": f"T{tnum:02d}-R{ri + 1:02d}",
                            "type": "表格改动",
                            "old": " | ".join(o_rows[ri]),
                            "new": "",
                            "diff": "删除整行",
                        })
                elif tag == "insert":
                    for rj in range(j1, j2):
                        items.append({
                            "loc": f"T{tnum:02d}-R{rj + 1:02d}",
                            "type": "表格改动",
                            "old": "",
                            "new": " | ".join(n_rows[rj]),
                            "diff": "新增整行",
                        })
                else:
                    common = min(i2 - i1, j2 - j1)
                    for k in range(common):
                        row_pairs.append((i1 + k, j1 + k))
                    for ri in range(i1 + common, i2):
                        items.append({
                            "loc": f"T{tnum:02d}-R{ri + 1:02d}",
                            "type": "表格改动",
                            "old": " | ".join(o_rows[ri]),
                            "new": "",
                            "diff": "删除整行",
                        })
                    for rj in range(j1 + common, j2):
                        items.append({
                            "loc": f"T{tnum:02d}-R{rj + 1:02d}",
                            "type": "表格改动",
                            "old": "",
                            "new": " | ".join(n_rows[rj]),
                            "diff": "新增整行",
                        })

        for oi, ni in row_pairs:
            orow, nrow = o_rows[oi], n_rows[ni]
            max_c = max(len(orow), len(nrow))
            for ci in range(max_c):
                oc = orow[ci] if ci < len(orow) else ""
                nc = nrow[ci] if ci < len(nrow) else ""
                on = normalize_for_diff(oc, ignore_cite_nums)
                nn = normalize_for_diff(nc, ignore_cite_nums)
                if on != nn:
                    items.append({
                        "loc": f"T{tnum:02d}-R{ni + 1:02d}-C{ci + 1:02d}",
                        "type": "表格改动",
                        "old": oc,
                        "new": nc,
                        "diff": format_inline_diff(on, nn),
                    })
    return items


def _md_cell(text: str, max_len: int = 240) -> str:
    s = text.replace("|", "\\|").replace("\r\n", "\n").replace("\n", "<br>")
    if len(s) > max_len:
        s = s[: max_len - 1] + "…"
    return s if s else "—"


def render_markdown(report: dict, max_items: int = 200) -> str:
    meta = report["meta"]
    counts = report["counts"]
    items = report["items"]

    lines = [
        "# 手改 Diff 报告（只读）",
        "",
        f"- **改前基线**：`{meta['old_file']}`",
        f"- **手改版本**：`{meta['new_file']}`",
        f"- **选项**：跳过参考文献=`{not meta['include_refs']}` · 忽略纯 `[n]` 改号=`{meta['ignore_cite_nums']}` · 比对表格=`{meta['include_tables']}`",
        f"- **统计**：共检出 **{meta['total_items']}** 处实质改动（已跳过参考文献：改前 {meta['refs_skipped_old']} 段 / 改后 {meta['refs_skipped_new']} 段）",
    ]
    if counts:
        summary = " · ".join(f"{k} {v}" for k, v in sorted(counts.items(), key=lambda kv: (-kv[1], kv[0])))
        lines.append(f"- **改动分布**：{summary}")
    lines.append("")

    if not items:
        lines.append("未检测到实质文本差异。")
        return "\n".join(lines) + "\n"

    shown = items[:max_items]
    lines.extend([
        "| # | 位置 | 类型 | 改前原句 | 作者亲改句 | 局部差异 |",
        "|---:|---|---|---|---|---|",
    ])
    for idx, it in enumerate(shown, 1):
        lines.append(
            f"| {idx} | `{_md_cell(it['loc'], 40)}` | {it['type']} | "
            f"{_md_cell(it['old'])} | {_md_cell(it['new'])} | {_md_cell(it['diff'], 120)} |"
        )
    if len(items) > max_items:
        lines.append("")
        lines.append(f"> 仅展示前 {max_items} 条（共 {len(items)} 条）；可用 `--max-items` 或 `--json` 查看全量。")
    return "\n".join(lines) + "\n"


def compare_files(
    old_path: Path,
    new_path: Path,
    include_refs: bool = False,
    ignore_cite_nums: bool = False,
    include_tables: bool = True,
    min_sim: float = 0.35,
) -> dict:
    old_paras, old_tables, old_refs = load_document(old_path, include_refs=include_refs, include_tables=include_tables)
    new_paras, new_tables, new_refs = load_document(new_path, include_refs=include_refs, include_tables=include_tables)

    items = diff_paragraphs(old_paras, new_paras, ignore_cite_nums=ignore_cite_nums, min_sim=min_sim)
    if include_tables:
        items.extend(diff_tables(old_tables, new_tables, ignore_cite_nums=ignore_cite_nums))

    counts: dict[str, int] = {}
    for it in items:
        counts[it["type"]] = counts.get(it["type"], 0) + 1

    return {
        "meta": {
            "old_file": str(old_path),
            "new_file": str(new_path),
            "include_refs": include_refs,
            "ignore_cite_nums": ignore_cite_nums,
            "include_tables": include_tables,
            "min_sim": min_sim,
            "old_paragraphs": len(old_paras),
            "new_paragraphs": len(new_paras),
            "refs_skipped_old": old_refs,
            "refs_skipped_new": new_refs,
            "total_items": len(items),
        },
        "counts": counts,
        "items": items,
    }


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(
        description="Read-only paragraph/sentence revision differ for academic drafts.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "Examples:\n"
            "  python scripts/diff_revisions.py baseline.docx revised.docx --ignore-cite-nums --out diff_report.md\n"
            "  python scripts/diff_revisions.py baseline.md revised.md --json"
        ),
    )
    ap.add_argument("old_path", type=Path, help="Baseline draft (.docx / .md / .txt)")
    ap.add_argument("new_path", type=Path, help="Revised draft (.docx / .md / .txt)")
    ap.add_argument("--include-refs", action="store_true", help="Include reference section (skipped by default)")
    ap.add_argument("--ignore-cite-nums", action="store_true", help="Normalize [n] citations to ignore pure renumbering")
    ap.add_argument("--no-tables", action="store_true", help="Skip table cell comparison")
    ap.add_argument("--min-sim", type=float, default=0.35, help="Similarity threshold for pairing replaced units")
    ap.add_argument("--max-items", type=int, default=200, help="Maximum rows shown in Markdown output")
    ap.add_argument("--json", action="store_true", help="Emit structured JSON instead of Markdown")
    ap.add_argument("--out", type=Path, default=None, help="Write report to file instead of stdout")
    args = ap.parse_args(argv)

    if not args.old_path.is_file():
        print(f"[diff_revisions] Baseline file not found: {args.old_path}", file=sys.stderr)
        return 1
    if not args.new_path.is_file():
        print(f"[diff_revisions] Revised file not found: {args.new_path}", file=sys.stderr)
        return 1

    try:
        report = compare_files(
            args.old_path,
            args.new_path,
            include_refs=args.include_refs,
            ignore_cite_nums=args.ignore_cite_nums,
            include_tables=not args.no_tables,
            min_sim=args.min_sim,
        )
    except Exception as exc:
        print(f"[diff_revisions] Failed to compare files: {exc}", file=sys.stderr)
        return 1

    output = (
        json.dumps(report, ensure_ascii=False, indent=2) + "\n"
        if args.json
        else render_markdown(report, max_items=args.max_items)
    )
    if args.out is not None:
        try:
            args.out.parent.mkdir(parents=True, exist_ok=True)
            args.out.write_text(output, encoding="utf-8")
        except OSError as exc:
            print(f"[diff_revisions] Failed to write output file {args.out}: {exc}", file=sys.stderr)
            return 1
    else:
        sys.stdout.write(output)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
