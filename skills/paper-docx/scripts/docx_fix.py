#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""draftgauge: Safe DOCX encoding, typography & factual provenance fixer.

Safety guarantees:
  - Dry-run by default; pass --yes to write changes.
  - Mandatory --backup-dir before modifying anything.
  - Preserves all citation fields (Zotero, EndNote, NoteExpress, generic Word fields)
    and never drops runs containing tabs, breaks, drawings, symbols, or field markers.
  - Automatically reorders w:pPr / w:rPr children to match ECMA-376 sequence after save.
  - Provenance cleanup (--fix-provenance) ONLY performs truthful actions:
      * Remove generator self-description in dc:description
      * Fill real author name in dc:creator (when --author is provided)
      * Remove template thumbnail (docProps/thumbnail.jpeg) & its rels / content-type entry
    NEVER fabricates rsid, TotalTime, timestamps, or Application/AppVersion.
  - Runs 4-point post-write verification (fields, structural elements, text diff,
    full zip XML/rels parse) and writes fix_log.txt to --backup-dir.

Usage:
    python docx_fix.py manuscript.docx --backup-dir ./bak --fix-encoding [--yes]
    python docx_fix.py manuscript.docx --backup-dir ./bak --preset p1 --body --headings --yes
    python docx_fix.py manuscript.docx --backup-dir ./bak --fix-provenance --author "Name" --yes
"""
import argparse
import copy
import os
import re
import sys
import zipfile
from collections import Counter
from pathlib import Path
from xml.sax.saxutils import escape as xml_escape

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from lxml import etree

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except (AttributeError, OSError, ValueError):
    pass

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

SUP_MAP = {
    "⁰": "0", "¹": "1", "²": "2", "³": "3", "⁴": "4", "⁵": "5", "⁶": "6",
    "⁷": "7", "⁸": "8", "⁹": "9", "⁺": "+", "⁻": "-", "⁼": "=", "⁽": "(",
    "⁾": ")", "ⁿ": "n",
}
SUB_MAP = {
    "₀": "0", "₁": "1", "₂": "2", "₃": "3", "₄": "4", "₅": "5", "₆": "6",
    "₇": "7", "₈": "8", "₉": "9", "₊": "+", "₋": "-", "₌": "=", "₍": "(",
    "₎": ")",
}
VAR_MAP = {
    "\u2236": ":", "\u2212": "-", "\u2013": "-", "\u2012": "-", "\u2010": "-",
    "\u2011": "-", "\u2015": "-", "\uff0d": "-", "\u22c5": "\u00b7", "\u2215": "/",
    "\u2044": "/", "\u2217": "*", "\u00b5": "\u03bc", "\u2300": "\u03a6",
    "\u00d8": "\u03a6", "\u03d5": "\u03c6", "\u0278": "\u03c6", "\u03f5": "\u03b5",
    "\u03d1": "\u03b8", "\u03c2": "\u03c3", "\u2032": "'", "\u2033": '"',
}
INVIS = "\u200b\u200c\u200d\ufeff\u00ad\u00a0\u2009\u202f\u2007\u2002\u2003"

GENERATOR_LIB = [
    "python-docx", "python docx", "docx4j", "aspose", "spire.doc",
    "openxml", "open xml sdk", "pandoc", "phpword", "phpdocx",
    "telerik", "reportlab", "mammoth", "docxgen", "xlsxwriter",
]

REF_RE = re.compile(r"^\[\d+\]")
REF_HEAD_RE = re.compile(r"^\s*(?:参\s*考\s*文\s*献|references)\s*[:：]?\s*$", re.I)
HEAD_RE = re.compile(r"^(\d+(?:\.\d+)*)\s*[、.．]?\s*\S")
CAP_RE = re.compile(r"^(图|表|Fig\.?|Table)\s*\d", re.I)
FRONT_RE = re.compile(
    r"^(摘\s*要|关键词|关键字|Abstract|Key\s*words?|中图分类号|"
    r"文献标[识志]码|DOI|收稿日期|基金项目|作者简介|通信作者|"
    r"参考文献|References|致\s*谢)",
    re.I,
)
_CJK_CH = r"[\u4e00-\u9fff]"
_CJK_RIGHT = r"[0-9A-Za-zΦφμµρλΓΩ]"
_CJK_LEFT = r"[0-9A-Za-z%°℃ΦφμµρλΓΩ]"
_CJK_PROT_PREFIX_RE = re.compile(r"^(?:摘\s+要：|(?:图|表)\s*\d+\s+|\d+(?:\.\d+)*\s+)")
_SKIP_CJK_SPACE_RE = re.compile(r"^(?:DOI|Fig\.?|Figure|Table|Abstract|Key\s*words?)\b", re.I)

PPR_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl",
    "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens",
    "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE",
    "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind",
    "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc", "textDirection",
    "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr",
    "sectPr", "pPrChange",
]
RPR_ORDER = [
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike",
    "dstrike", "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid",
    "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz",
    "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl",
    "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath",
]

PRESETS = {
    "p1": {  # Journal submission manuscript (Chinese default)
        "cn": "宋体", "latin": "Times New Roman", "size": 12.0,
        "indent_chars": 200, "line": 360, "line_rule": "auto", "align": "both",
        "body_before": 0, "body_after": 0,
        "h1_cn": "宋体", "h1_size": 12.0, "h1_before": 240, "h1_after": 120,
        "h2_cn": "宋体", "h2_size": 12.0, "h2_before": 160, "h2_after": 80,
        "cap_cn": "黑体", "cap_size": 10.5, "cap_before": 60, "cap_after": 120, "cap_line": 240,
        "tbl_cn": "宋体", "tbl_size": 9.0,
        "ref_size": 10.5, "ref_hanging_chars": 150, "pn_size": 9.0,
    },
    "p2": {  # Thesis common baseline (always verify against university template)
        "cn": "宋体", "latin": "Times New Roman", "size": 12.0,
        "indent_chars": 200, "line": 312, "line_rule": "auto", "align": "both",
        "body_before": 0, "body_after": 0,
        "h1_cn": "黑体", "h1_size": 16.0, "h1_before": 240, "h1_after": 120,
        "h2_cn": "黑体", "h2_size": 14.0, "h2_before": 160, "h2_after": 80,
        "cap_cn": "楷体", "cap_size": 10.5, "cap_before": 60, "cap_after": 120, "cap_line": 240,
        "tbl_cn": "宋体", "tbl_size": 10.5,
        "ref_size": 12.0, "ref_hanging_chars": 150, "pn_size": 10.5,
    },
}


def reorder_children(el, order):
    kids = list(el)
    if len(kids) < 2:
        return 0
    idx = {n: i for i, n in enumerate(order)}
    big = len(order)
    keys = [
        idx.get(etree.QName(k).localname, big) if isinstance(k.tag, str) else big
        for k in kids
    ]
    seq = sorted(range(len(kids)), key=lambda i: keys[i])
    if seq == list(range(len(kids))):
        return 0
    for k in kids:
        el.remove(k)
    for i in seq:
        el.append(kids[i])
    return 1


def normalize_order(path: Path):
    """Reorder w:pPr and w:rPr children in all XML parts to satisfy ECMA-376."""
    with zipfile.ZipFile(path) as zin:
        items = [(i, zin.read(i.filename)) for i in zin.infolist()]
    n_part = n_el = 0
    out = []
    for info, data in items:
        if info.filename.endswith(".xml"):
            try:
                root = etree.fromstring(data)
            except Exception:
                out.append((info, data))
                continue
            cnt = 0
            for tag, order in ((W + "pPr", PPR_ORDER), (W + "rPr", RPR_ORDER)):
                for el in root.iter(tag):
                    cnt += reorder_children(el, order)
            if cnt:
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                n_part += 1
                n_el += cnt
        out.append((info, data))
    tmp = path.with_suffix(path.suffix + ".tmp")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zo:
        for info, data in out:
            zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
            zi.compress_type = info.compress_type
            zi.external_attr = info.external_attr
            zo.writestr(zi, data)
    os.replace(tmp, path)
    return n_part, n_el


def iter_runs(el):
    depth = 0
    for r in el.iter(qn("w:r")):
        f = r.find(qn("w:fldChar"))
        if f is not None:
            k = f.get(qn("w:fldCharType"))
            depth += 1 if k == "begin" else (-1 if k == "end" else 0)
            if depth < 0:
                depth = 0
            yield r, "", depth
            continue
        yield r, "".join(x.text or "" for x in r.findall(qn("w:t"))), depth


def set_vert(run, val):
    rPr = run.find(qn("w:rPr"))
    if rPr is None:
        rPr = run.makeelement(qn("w:rPr"), {})
        run.insert(0, rPr)
    va = rPr.find(qn("w:vertAlign"))
    if va is None:
        va = rPr.makeelement(qn("w:vertAlign"), {})
        rPr.append(va)
    va.set(qn("w:val"), val)


def split_run(run, segs):
    """Split a run into text segments while preserving rPr and dropping structural tags from clones."""
    new = []
    for text, fmt in segs:
        if text == "":
            continue
        r = copy.deepcopy(run)
        for t in r.findall(qn("w:t")):
            r.remove(t)
        for tag in ("tab", "br", "cr", "sym", "drawing", "pict", "object"):
            for x in r.findall(qn("w:" + tag)):
                r.remove(x)
        t = r.makeelement(qn("w:t"), {})
        t.text = text
        t.set(qn("xml:space"), "preserve")
        r.append(t)
        if fmt:
            set_vert(r, fmt)
        else:
            rPr = r.find(qn("w:rPr"))
            if rPr is not None:
                va = rPr.find(qn("w:vertAlign"))
                if va is not None:
                    rPr.remove(va)
        new.append(r)
    return new


def fix_encoding(doc, dry: bool, log: list):
    changed = Counter()

    def do_el(el, in_ref: bool, tag: str):
        depth = 0
        for r in list(el.iter(qn("w:r"))):
            f = r.find(qn("w:fldChar"))
            if f is not None:
                k = f.get(qn("w:fldCharType"))
                depth += 1 if k == "begin" else (-1 if k == "end" else 0)
                if depth < 0:
                    depth = 0
                continue
            if depth > 0 or r.find(qn("w:instrText")) is not None:
                continue
            ts = r.findall(qn("w:t"))
            if not ts:
                continue
            # Preserve any non-text structural children on the original run (e.g. tab/br/drawing)
            structural = [
                c for c in r
                if etree.QName(c).localname in ("tab", "br", "cr", "sym", "drawing", "pict", "object")
            ]
            text = "".join(t.text or "" for t in ts)
            segs, i, hit = [], 0, Counter()
            while i < len(text):
                ch = text[i]
                if ch in SUP_MAP or ch in SUB_MAP:
                    j = i
                    is_sup = ch in SUP_MAP
                    cur_map = SUP_MAP if is_sup else SUB_MAP
                    fmt = "superscript" if is_sup else "subscript"
                    buf = ""
                    while j < len(text) and text[j] in cur_map:
                        buf += cur_map[text[j]]
                        j += 1
                    segs.append((buf, fmt))
                    hit["Unicode上下标->格式"] += 1
                    i = j
                    continue
                if ch in INVIS:
                    hit["清除不可见字符"] += 1
                    i += 1
                    continue
                if ch in VAR_MAP and not in_ref:
                    segs.append((VAR_MAP[ch], None))
                    hit[f"{ch}->{VAR_MAP[ch]}"] += 1
                    i += 1
                    continue
                j = i
                while (
                    j < len(text)
                    and text[j] not in SUP_MAP
                    and text[j] not in SUB_MAP
                    and text[j] not in INVIS
                    and not (text[j] in VAR_MAP and not in_ref)
                ):
                    j += 1
                segs.append((text[i:j], None))
                i = j
            if not hit:
                continue
            if not dry:
                new_runs = split_run(r, segs)
                if structural:
                    # Keep structural elements in a dedicated sibling run so none are ever lost
                    keeper = copy.deepcopy(r)
                    for t in keeper.findall(qn("w:t")):
                        keeper.remove(t)
                    new_runs.insert(0, keeper)
                parent = r.getparent()
                k0 = list(parent).index(r)
                parent.remove(r)
                for off, nr in enumerate(new_runs):
                    parent.insert(k0 + off, nr)
            changed.update(hit)
            log.append(f"    [{tag}] {text[:28]!r} -> {''.join(s[0] for s in segs)[:28]!r} {dict(hit)}")

    for i, p in enumerate(doc.paragraphs):
        do_el(p._element, bool(REF_RE.match(p.text.strip())), f"段{i}")
    for ti, tb in enumerate(doc.tables, 1):
        for row in tb.rows:
            for c in row.cells:
                for p in c.paragraphs:
                    do_el(p._element, False, f"表{ti}")
    return changed


def _is_cjk_ascii_boundary(prev_ch: str, next_str: str) -> bool:
    if not prev_ch or not next_str:
        return False
    n0 = next_str[0]
    n1 = next_str[1] if len(next_str) > 1 else ""
    if re.match(_CJK_CH, prev_ch):
        if re.match(_CJK_RIGHT, n0) or (n0 in "+-" and n1.isdigit()):
            return True
    if re.match(_CJK_LEFT, prev_ch) and re.match(_CJK_CH, n0):
        return True
    return False


def _clean_cjk_spaces_in_para(p_el, dry: bool) -> int:
    """Remove single ASCII spaces at CJK <-> digit/ASCII/Greek boundaries outside Word fields.

    Preserves GB unit spaces (e.g. '530 kW'), thousands spaces ('6 357'), heading/caption numbering,
    proofErr-split runs, all rPr formatting, and non-text structural runs.
    """
    segments = []
    cur_seg = []
    depth = 0
    for child in p_el:
        if child.tag == W + "r":
            fc = child.find(W + "fldChar")
            if fc is not None:
                ftype = fc.get(W + "fldCharType")
                if ftype == "begin":
                    depth += 1
                    if cur_seg:
                        segments.append(cur_seg)
                        cur_seg = []
                elif ftype == "end":
                    depth = max(0, depth - 1)
                continue
            if depth > 0 or child.find(W + "instrText") is not None:
                if cur_seg:
                    segments.append(cur_seg)
                    cur_seg = []
                continue
            ts = child.findall(W + "t")
            if ts:
                has_break = any(child.find(W + tg) is not None for tg in ("tab", "br", "cr", "drawing"))
                if has_break and cur_seg:
                    segments.append(cur_seg)
                    cur_seg = []
                cur_seg.extend(ts)
        elif child.tag in (W + "proofErr", W + "bookmarkStart", W + "bookmarkEnd", W + "pPr"):
            continue
        else:
            if cur_seg:
                segments.append(cur_seg)
                cur_seg = []
    if cur_seg:
        segments.append(cur_seg)

    all_ts = [t for seg in segments for t in seg]
    if not all_ts:
        return 0
    full_txt = "".join(t.text or "" for t in all_ts)
    m_prot = _CJK_PROT_PREFIX_RE.match(full_txt)
    prot_len = m_prot.end() if m_prot else 0

    removed = 0
    pos_global = 0
    for seg in segments:
        chars_info = []
        for el in seg:
            txt = el.text or ""
            for li, ch in enumerate(txt):
                chars_info.append((el, li, ch, pos_global < prot_len))
                pos_global += 1
        drop_by_el = {}
        n = len(chars_info)
        for i, (el, li, ch, prot) in enumerate(chars_info):
            if prot or ch != " ":
                continue
            if (i > 0 and chars_info[i - 1][2] == " ") or (i + 1 < n and chars_info[i + 1][2] == " "):
                continue
            prev_ch = chars_info[i - 1][2] if i > 0 else ""
            next_str = "".join(chars_info[j][2] for j in range(i + 1, min(n, i + 3)))
            if _is_cjk_ascii_boundary(prev_ch, next_str):
                drop_by_el.setdefault(el, set()).add(li)
                removed += 1
        if not dry and drop_by_el:
            for el, idxs in drop_by_el.items():
                txt = el.text or ""
                new_txt = "".join(c for i, c in enumerate(txt) if i not in idxs)
                el.text = new_txt
                if new_txt and (new_txt[0] == " " or new_txt[-1] == " "):
                    el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    return removed


def fix_cjk_spacing(doc, dry: bool, log: list) -> int:
    """Clean manual Pangu spaces in Chinese prose & tables while skipping refs, EN captions, and metadata."""
    total_para = total_tbl = 0
    in_refs = False
    first_seen = False
    for i, p in enumerate(doc.paragraphs):
        pt = p.text.strip()
        if not pt:
            continue
        if REF_HEAD_RE.match(pt):
            in_refs = True
            continue
        if in_refs:
            continue
        if not first_seen:
            first_seen = True
            continue  # skip document title
        if _SKIP_CJK_SPACE_RE.match(pt) or re.search(r"\b\d{6}\b", pt):
            continue
        if not re.search(_CJK_CH, pt):
            continue
        total_para += _clean_cjk_spaces_in_para(p._element, dry)
    for tb in doc.tables:
        for row in tb.rows:
            for c in row.cells:
                for p in c.paragraphs:
                    if re.search(_CJK_CH, p.text):
                        total_tbl += _clean_cjk_spaces_in_para(p._element, dry)
    log.append(f"  正文删除 {total_para} 处，表格删除 {total_tbl} 处（已保留单位空格、千位空格、域内文字、标题/题注编号、参考文献与英文段落）")
    return total_para + total_tbl


def set_run_font(run, cn, latin, size_pt=None, bold=None):
    rPr = run.find(qn("w:rPr"))
    if rPr is None:
        rPr = run.makeelement(qn("w:rPr"), {})
        run.insert(0, rPr)
    rf = rPr.find(qn("w:rFonts"))
    if rf is None:
        rf = rPr.makeelement(qn("w:rFonts"), {})
        rPr.insert(0, rf)
    if latin:
        rf.set(qn("w:ascii"), latin)
        rf.set(qn("w:hAnsi"), latin)
        rf.set(qn("w:cs"), latin)
    if cn:
        rf.set(qn("w:eastAsia"), cn)
    if size_pt:
        for tag in ("w:sz", "w:szCs"):
            e = rPr.find(qn(tag))
            if e is None:
                e = rPr.makeelement(qn(tag), {})
                rPr.append(e)
            e.set(qn("w:val"), str(int(round(size_pt * 2))))
    if bold is not None:
        b = rPr.find(qn("w:b"))
        if bold and b is None:
            b = rPr.makeelement(qn("w:b"), {})
            rPr.append(b)
        elif not bold and b is not None:
            rPr.remove(b)


def set_para_format(
    p, indent_chars=None, line=None, rule=None, align=None,
    before=None, after=None, hanging_chars=None,
):
    pPr = p._element.find(qn("w:pPr"))
    if pPr is None:
        pPr = p._element.makeelement(qn("w:pPr"), {})
        p._element.insert(0, pPr)
    if indent_chars is not None or hanging_chars is not None:
        ind = pPr.find(qn("w:ind"))
        if ind is None:
            ind = pPr.makeelement(qn("w:ind"), {})
            pPr.append(ind)
        if indent_chars is not None:
            for a in ("firstLine", "firstLineChars", "hanging", "hangingChars"):
                if ind.get(qn("w:" + a)) is not None:
                    del ind.attrib[qn("w:" + a)]
            if indent_chars > 0:
                ind.set(qn("w:firstLineChars"), str(int(indent_chars)))
        if hanging_chars is not None:
            ind.set(qn("w:leftChars"), str(int(hanging_chars)))
            ind.set(qn("w:hangingChars"), str(int(hanging_chars)))
    if line is not None or before is not None or after is not None:
        sp = pPr.find(qn("w:spacing"))
        if sp is None:
            sp = pPr.makeelement(qn("w:spacing"), {})
            pPr.append(sp)
        if line is not None:
            sp.set(qn("w:line"), str(line))
            sp.set(qn("w:lineRule"), rule or "auto")
        if before is not None:
            sp.set(qn("w:before"), str(before))
        if after is not None:
            sp.set(qn("w:after"), str(after))
    if align is not None:
        jc = pPr.find(qn("w:jc"))
        if jc is None:
            jc = pPr.makeelement(qn("w:jc"), {})
            pPr.append(jc)
        jc.set(qn("w:val"), align)


def classify(p, first_body=False):
    t = p.text.strip()
    if not t:
        return "空段"
    if first_body:
        return "title"
    if REF_RE.match(t):
        return "ref"
    if CAP_RE.match(t):
        return "cap"
    if FRONT_RE.match(t):
        return "front"
    m = HEAD_RE.match(t)
    if m and len(t) < 35 and "。" not in t:
        return "h2" if "." in m.group(1) else "h1"
    sizes = [
        int(e.get(qn("w:val"))) / 2
        for e in p._element.iter(qn("w:sz"))
        if e.get(qn("w:val"))
    ]
    if (p.alignment is not None and "CENTER" in str(p.alignment)) and sizes and max(sizes) > 14:
        return "title"
    return "body"


def first_body_index(doc):
    for i, p in enumerate(doc.paragraphs):
        if p.text.strip():
            return i
    return -1


def fix_provenance_zip(path: Path, author: str, dry: bool):
    """Truthful provenance cleanup only: generator description, real author, template thumbnail."""
    with zipfile.ZipFile(path) as z:
        items = z.infolist()
        data = {i.filename: z.read(i.filename) for i in items}
    done = []

    if "docProps/core.xml" in data:
        core = data["docProps/core.xml"].decode("utf-8", "ignore")
        new = core
        if author:
            safe_author = xml_escape(author)
            if re.search(r"<dc:creator\s*/>", new):
                new = re.sub(r"<dc:creator\s*/>", f"<dc:creator>{safe_author}</dc:creator>", new)
                done.append(f"dc:creator -> {author}")
            elif re.search(r"<dc:creator[^>]*>.*?</dc:creator>", new, flags=re.S):
                new = re.sub(
                    r"<dc:creator[^>]*>.*?</dc:creator>",
                    f"<dc:creator>{safe_author}</dc:creator>",
                    new,
                    flags=re.S,
                )
                done.append(f"dc:creator -> {author}")
            else:
                new = new.replace("</cp:coreProperties>", f"<dc:creator>{safe_author}</dc:creator></cp:coreProperties>")
                done.append(f"dc:creator (新增) -> {author}")

        m = re.search(r"<dc:description[^>]*>(.*?)</dc:description>", new, re.S)
        if m and any(g in m.group(1).lower() for g in GENERATOR_LIB):
            new = new[: m.start()] + "<dc:description/>" + new[m.end() :]
            done.append("已清空 dc:description 中的生成器自述")

        if new != core:
            data["docProps/core.xml"] = new.encode("utf-8")

    drop = set()
    if "docProps/thumbnail.jpeg" in data:
        drop.add("docProps/thumbnail.jpeg")
        if "_rels/.rels" in data:
            rels = data["_rels/.rels"].decode("utf-8", "ignore")
            rels2 = re.sub(r"<Relationship[^>]*thumbnail[^>]*/>", "", rels, flags=re.I)
            if rels2 != rels:
                data["_rels/.rels"] = rels2.encode("utf-8")
        if "[Content_Types].xml" in data:
            ct = data["[Content_Types].xml"].decode("utf-8", "ignore")
            ct2 = re.sub(r"<Override[^>]*thumbnail\.jpeg[^>]*/>", "", ct, flags=re.I)
            if ct2 != ct:
                data["[Content_Types].xml"] = ct2.encode("utf-8")
        done.append("已删除模板缩略图 docProps/thumbnail.jpeg 及关联声明")

    if done and not dry:
        tmp = path.with_suffix(path.suffix + ".tmp")
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as out:
            for i in items:
                if i.filename in drop:
                    continue
                zi = zipfile.ZipInfo(i.filename, date_time=i.date_time)
                zi.compress_type = i.compress_type
                zi.external_attr = i.external_attr
                out.writestr(zi, data[i.filename])
        os.replace(tmp, path)
    return done


def count_fields(xml_str: str):
    return {
        "zotero": xml_str.count("ADDIN ZOTERO_ITEM"),
        "endnote": xml_str.count("ADDIN EN.CITE"),
        "noteexpress": xml_str.count("ADDIN NE.Ref"),
        "begin": xml_str.count('w:fldCharType="begin"'),
        "end": xml_str.count('w:fldCharType="end"'),
    }


def refs_of(doc):
    ps = [p.text for p in doc.paragraphs]
    nums = [int(re.match(r"^\[(\d+)\]", t).group(1)) for t in ps if re.match(r"^\[\d+\]", t)]
    txt = "\n".join(t for t in ps if not re.match(r"^\[\d+\]", t))
    order = []
    for m in re.finditer(r"\[([\d,\s\-]+)\]", txt):
        for part in m.group(1).split(","):
            s = part.strip()
            if s.isdigit() and int(s) not in order:
                order.append(int(s))
    return len(nums), len(order)


def build_parser():
    ap = argparse.ArgumentParser(
        description="Safe DOCX encoding, typography & factual provenance fixer.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "Examples:\n"
            "  python scripts/docx_fix.py manuscript.docx --backup-dir ./bak_enc --fix-encoding\n"
            "  python scripts/docx_fix.py manuscript.docx --backup-dir ./bak_fmt --preset p1 --fix-encoding --body --headings --yes\n"
            "  python scripts/docx_fix.py manuscript.docx --backup-dir ./bak_prov --fix-provenance --author \"Author Name\" --yes"
        ),
    )
    ap.add_argument("docx", help="Target .docx path")
    ap.add_argument("--backup-dir", required=True, help="Mandatory directory to store pre-edit backup & log")
    ap.add_argument("--preset", choices=("p1", "p2"), default="p1", help="Typography preset (p1=journal, p2=thesis)")
    ap.add_argument("--fix-encoding", action="store_true", help="Convert Unicode super/subscripts to vertAlign and normalize homoglyphs")
    ap.add_argument("--fix-cjk-spacing", action="store_true", help="Remove manual spaces between CJK and digits/ASCII (preserves GB unit & thousands spaces)")
    ap.add_argument("--body", action="store_true", help="Normalize body paragraph fonts, size, indent, spacing, and alignment")
    ap.add_argument("--headings", action="store_true", help="Normalize level-1 and level-2 heading typography")
    ap.add_argument("--captions", action="store_true", help="Normalize figure/table caption typography")
    ap.add_argument("--table-text", action="store_true", help="Normalize text fonts and size inside tables")
    ap.add_argument("--refs", action="store_true", help="Normalize reference entry fonts and hanging indent")
    ap.add_argument("--ref-font-only", action="store_true", help="Only set font on references; keep size/line/indent")
    ap.add_argument("--page-number", action="store_true", help="Insert centered PAGE field in footer of section 0")
    ap.add_argument("--fix-provenance", action="store_true", help="Truthful metadata/thumbnail cleanup")
    ap.add_argument("--author", default=None, help="Real author name for dc:creator (used with --fix-provenance)")
    ap.add_argument("--cn", default=None)
    ap.add_argument("--latin", default=None)
    ap.add_argument("--size", type=float, default=None)
    ap.add_argument("--indent-chars", type=int, default=None)
    ap.add_argument("--line", type=int, default=None)
    ap.add_argument("--line-rule", default=None)
    ap.add_argument("--align", default=None)
    ap.add_argument("--body-before", type=int, default=None)
    ap.add_argument("--body-after", type=int, default=None)
    ap.add_argument("--h1-cn", default=None)
    ap.add_argument("--h1-size", type=float, default=None)
    ap.add_argument("--h1-before", type=int, default=None)
    ap.add_argument("--h1-after", type=int, default=None)
    ap.add_argument("--h2-cn", default=None)
    ap.add_argument("--h2-size", type=float, default=None)
    ap.add_argument("--h2-before", type=int, default=None)
    ap.add_argument("--h2-after", type=int, default=None)
    ap.add_argument("--cap-cn", default=None)
    ap.add_argument("--cap-size", type=float, default=None)
    ap.add_argument("--cap-before", type=int, default=None)
    ap.add_argument("--cap-after", type=int, default=None)
    ap.add_argument("--cap-line", type=int, default=None, help="Caption line spacing; -1 leaves unchanged")
    ap.add_argument("--tbl-cn", default=None)
    ap.add_argument("--tbl-size", type=float, default=None)
    ap.add_argument("--ref-size", type=float, default=None)
    ap.add_argument("--ref-hanging-chars", type=int, default=None)
    ap.add_argument("--pn-size", type=float, default=None)
    ap.add_argument("--yes", action="store_true", help="Actually write changes to disk (default is dry-run)")
    return ap


def resolve_cfg(args):
    cfg = dict(PRESETS[args.preset])
    for k in list(cfg.keys()):
        val = getattr(args, k, None)
        if val is not None:
            cfg[k] = val
    return cfg


def main():
    ap = build_parser()
    a = ap.parse_args()
    cfg = resolve_cfg(a)
    dry = not a.yes
    src = Path(a.docx)
    if not src.is_file():
        print(f"[docx_fix] File not found: {src}", file=sys.stderr)
        return 1

    try:
        doc = Document(str(src))
    except Exception as exc:
        print(f"[docx_fix] Failed to open {src} as a valid .docx file: {exc}", file=sys.stderr)
        return 1

    bak = Path(a.backup_dir)
    backup_file = bak / src.name
    try:
        bak.mkdir(parents=True, exist_ok=True)
        backup_file.write_bytes(src.read_bytes())
    except OSError as exc:
        print(f"[docx_fix] Failed to prepare backup in {bak}: {exc}", file=sys.stderr)
        return 1

    log = [f"目标：{src}", f"预设：{a.preset}", f"模式：{'dry-run（未写盘，加 --yes 生效）' if dry else '写入模式'}"]
    before_text = [p.text for p in doc.paragraphs] + [
        c.text for t in doc.tables for row in t.rows for c in row.cells
    ]
    counts0 = {t: len(list(doc.element.body.iter(W + t))) for t in ("tab", "br", "drawing", "r")}
    fld0 = count_fields(doc.element.body.xml)

    did_doc_edit = any([a.fix_encoding, a.fix_cjk_spacing, a.body, a.headings, a.captions, a.table_text, a.refs, a.page_number])

    if a.fix_encoding:
        log.append("【编码规范化】" + ("（dry-run）" if dry else ""))
        ch = fix_encoding(doc, dry, log)
        log.append(f"  合计命中：{dict(ch)}")

    if a.fix_cjk_spacing:
        log.append("【中西文/数字空格清理】" + ("（dry-run）" if dry else ""))
        rm_n = fix_cjk_spacing(doc, dry, log)
        log.append(f"  合计清理：{rm_n} 处")

    if a.body:
        n = 0
        sk = Counter()
        fi = first_body_index(doc)
        for i, p in enumerate(doc.paragraphs):
            k = classify(p, first_body=(i == fi))
            if k != "body":
                if k != "空段":
                    sk[k] += 1
                continue
            set_para_format(
                p, indent_chars=cfg["indent_chars"], line=cfg["line"], rule=cfg["line_rule"],
                align=cfg["align"], before=cfg["body_before"], after=cfg["body_after"],
            )
            for r, t, d in iter_runs(p._element):
                if d == 0 and t:
                    set_run_font(r, cfg["cn"], cfg["latin"], cfg["size"])
            n += 1
        log.append(
            f"【正文格式】{n} 段：{cfg['cn']}/{cfg['latin']} {cfg['size']}pt，首行缩进 "
            f"{cfg['indent_chars'] / 100:g} 字符，行距 {cfg['line']}/{cfg['line_rule']}，对齐 {cfg['align']}"
        )
        log.append(f"  跳过：{dict(sk)}")

    if a.headings:
        n1 = n2 = 0
        fi = first_body_index(doc)
        for i, p in enumerate(doc.paragraphs):
            k = classify(p, first_body=(i == fi))
            if k == "h1":
                set_para_format(p, before=cfg["h1_before"], after=cfg["h1_after"])
                for r, t, d in iter_runs(p._element):
                    if d == 0 and t:
                        set_run_font(r, cfg["h1_cn"], cfg["latin"], cfg["h1_size"], bold=True)
                n1 += 1
            elif k == "h2":
                set_para_format(p, before=cfg["h2_before"], after=cfg["h2_after"])
                for r, t, d in iter_runs(p._element):
                    if d == 0 and t:
                        set_run_font(r, cfg["h2_cn"], cfg["latin"], cfg["h2_size"], bold=True)
                n2 += 1
        log.append(f"【标题格式】一级 {n1} 个（{cfg['h1_cn']} {cfg['h1_size']}pt 加粗）；二级 {n2} 个（{cfg['h2_cn']} {cfg['h2_size']}pt 加粗）")

    if a.captions:
        n = 0
        fi = first_body_index(doc)
        for i, p in enumerate(doc.paragraphs):
            if classify(p, first_body=(i == fi)) != "cap":
                continue
            kw = dict(indent_chars=0, align="center", before=cfg["cap_before"], after=cfg["cap_after"])
            if cfg["cap_line"] >= 0:
                kw.update(line=cfg["cap_line"], rule="auto")
            set_para_format(p, **kw)
            for r, t, d in iter_runs(p._element):
                if d == 0 and t:
                    set_run_font(r, cfg["cap_cn"], cfg["latin"], cfg["cap_size"], bold=True)
            n += 1
        log.append(f"【图题表题】{n} 条：{cfg['cap_cn']} {cfg['cap_size']}pt 加粗居中")

    if a.table_text:
        n = 0
        for tb in doc.tables:
            for row in tb.rows:
                for c in row.cells:
                    for p in c.paragraphs:
                        for r, t, d in iter_runs(p._element):
                            if d == 0 and t:
                                set_run_font(r, cfg["tbl_cn"], cfg["latin"], cfg["tbl_size"])
                        n += 1
        log.append(f"【表内文字】{n} 段：{cfg['tbl_cn']}/{cfg['latin']} {cfg['tbl_size']}pt")

    if a.refs:
        n = nf = 0
        fi = first_body_index(doc)
        for i, p in enumerate(doc.paragraphs):
            if classify(p, first_body=(i == fi)) != "ref":
                continue
            if not a.ref_font_only:
                set_para_format(p, hanging_chars=cfg["ref_hanging_chars"], line=int(cfg["line"] * 0.8), rule="auto")
            for r, t, d in iter_runs(p._element):
                if t and r.find(qn("w:instrText")) is None:
                    set_run_font(r, cfg["cn"], cfg["latin"], None if a.ref_font_only else cfg["ref_size"])
                    if d > 0:
                        nf += 1
            n += 1
        log.append(f"【参考文献】{n} 条（含域内可见文字 run {nf} 个）")

    if a.page_number:
        sec = doc.sections[0]
        ftr = sec.footer
        p = ftr.paragraphs[0] if ftr.paragraphs else ftr.add_paragraph()
        for r in list(p._element.findall(qn("w:r"))):
            p._element.remove(r)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER

        def field_run(kind, text=None):
            r = p._element.makeelement(qn("w:r"), {})
            if kind != "text":
                fc = r.makeelement(qn("w:fldChar"), {})
                fc.set(qn("w:fldCharType"), kind)
                r.append(fc)
            else:
                t = r.makeelement(qn("w:t"), {})
                t.text = text
                r.append(t)
            return r

        r1 = p._element.makeelement(qn("w:r"), {})
        it = r1.makeelement(qn("w:instrText"), {})
        it.set(qn("xml:space"), "preserve")
        it.text = " PAGE "
        r1.append(it)
        for el in (field_run("begin"), r1, field_run("separate"), field_run("text", "1"), field_run("end")):
            p._element.append(el)
        for r, _t, d in iter_runs(p._element):
            if d == 0:
                set_run_font(r, cfg["cn"], cfg["latin"], cfg["pn_size"])
        log.append(f"【页码】页脚居中 PAGE 域，{cfg['pn_size']}pt")

    after_text = [p.text for p in doc.paragraphs] + [
        c.text for t in doc.tables for row in t.rows for c in row.cells
    ]
    counts1 = {t: len(list(doc.element.body.iter(W + t))) for t in ("tab", "br", "drawing", "r")}
    fld1 = count_fields(doc.element.body.xml)
    diff = [(i, x, y) for i, (x, y) in enumerate(zip(before_text, after_text)) if x != y]

    if did_doc_edit and not dry:
        try:
            doc.save(str(src))
            n_part, n_el = normalize_order(src)
        except (OSError, zipfile.BadZipFile, etree.XMLSyntaxError) as exc:
            print(f"[docx_fix] Failed to save {src}: {exc}", file=sys.stderr)
            return 1
        log.append(f"【元素顺序】ECMA-376 sequence 重排 {n_el} 处（{n_part} 个部件）")

    if a.fix_provenance:
        try:
            prov_done = fix_provenance_zip(src, a.author, dry)
        except (OSError, zipfile.BadZipFile) as exc:
            print(f"[docx_fix] Failed to clean provenance in {src}: {exc}", file=sys.stderr)
            return 1
        log.append("【容器安全清理】" + ("（dry-run）" if dry else ""))
        if prov_done:
            for item in prov_done:
                log.append(f"  - {item}")
        else:
            log.append("  - 无需清理的可安全修正项（绝不伪造 rsid / 时长 / 时间戳 / Application）")

    # Four-point verification
    log.append("\n【四项校验】（改前 -> 改后）")
    fld_ok = fld0 == fld1
    log.append(f"  1. 引文域：{fld0} -> {fld1}{'  [OK]' if fld_ok else '  [WARN 有变化，逐条确认]'}")
    struct_ok = all(counts0[k] <= counts1[k] for k in ("tab", "br", "drawing"))
    log.append(f"  2. 结构元素：{counts0} -> {counts1}{'  [OK]' if struct_ok else '  [FAIL tab/br/drawing 减少，必须回滚]'}")
    log.append(f"  3. 逐字 diff：{len(diff)} 处")
    for i, x, y in diff[:30]:
        j = next((k for k, (cx, cy) in enumerate(zip(x, y)) if cx != cy), min(len(x), len(y)))
        log.append(f"     #{i} ...{y[max(0, j - 18):j + 22]}...")
    ref_n, cite_n = refs_of(doc)
    log.append(f"  4. 参考文献自洽：条目 {ref_n}，正文引用去重 {cite_n}")

    xml_bad = []
    if not dry:
        with zipfile.ZipFile(src) as z:
            xmls = [n for n in z.namelist() if n.endswith((".xml", ".rels"))]
            for n in xmls:
                try:
                    etree.fromstring(z.read(n))
                except Exception as e:
                    xml_bad.append((n, str(e)))
        log.append(f"  5. 包结构：{len(xmls)} 个 XML/rels，解析失败 {xml_bad if xml_bad else '无 [OK]'}")

    log.append(f"\n备份位置：{backup_file}")
    txt = "\n".join(log)
    try:
        (bak / "fix_log.txt").write_text(txt, encoding="utf-8")
    except OSError as exc:
        print(f"[docx_fix] Failed to write log in {bak}: {exc}", file=sys.stderr)
        return 1
    print(txt)
    if (not struct_ok) or xml_bad:
        return 2
    return 0


if __name__ == "__main__":
    sys.exit(main())
