#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""draftgauge: Read-only DOCX presentation & provenance auditor.

Combines two deterministic layers without modifying the input file:
  1. Presentation & encoding layer (A-E):
     - A: Package integrity, XML/rels parse check, reference-field counts
          (Zotero / EndNote / NoteExpress / generic fldChar), structural
          elements, and ECMA-376 w:pPr / w:rPr element sequence validation.
     - B: Encoding (true vertAlign vs Unicode super/subscripts, invisible
          characters, combining marks, non-text runs).
     - C: Symbols outside fields classified by keyboard inputability.
     - D: Paragraph-level typography uniformity grouped by role.
     - E: Academic layout conventions (captions, table-note placement,
          heading gaps, table blanks, arrow-for-text shorthand, page numbers,
          tblGrid width vs text-area width).
  2. Container & provenance layer (F1-F4 + X):
     - F1: Explicit generator library fingerprints in core.xml / app.xml.
     - F2: Self-contradictory metadata fields (zero stats claiming Word,
           frozen template dates, revision=1).
     - X:  Submission blockers (comments, people.xml, tracked changes,
           document protection, vanished text, template thumbnail).
     - F3: Weak signals (rsid count & session clustering, lastRenderedPageBreak,
           XML serialization style, custom.xml keys) — informational only.
     - F4: Falsified signals explicitly noted (absence of rsid != AI).

Usage:
    python docx_audit.py manuscript.docx [--only all|format|provenance] [--json] [--out report.txt]
    python docx_audit.py manuscripts_dir/ --glob "*.docx"
"""
import argparse
import fnmatch
import json
import os
import re
import sys
import unicodedata as ud
import zipfile
from collections import Counter, defaultdict
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from lxml import etree

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except (AttributeError, OSError, ValueError):
    pass

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

SUP_CHARS = "⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼⁽⁾ⁿ"
SUB_CHARS = "₀₁₂₃₄₅₆₇₈₉₊₋₌₍₎"
# Read-only hints for plain-text chemical formulas / unit exponents that may need Word vertAlign.
# Never auto-modified because domain conventions vary (e.g., model codes or intentional plain text).
PLAIN_SCRIPT_RE = re.compile(
    r"(?<![A-Za-z0-9])(?:"
    r"H2O|CO2|SO2|NO2|NO3|O2|N2|H2|Cl2|SiO2|Al2O3|Fe2O3|Fe3O4|TiO2|ZrO2|"
    r"CaCO3|Ca\(OH\)2|Mg\(OH\)2|H2SO4|HNO3|H3PO4|Na2CO3|NaHCO3|Na2SO4|Na2S|"
    r"K2O|Na2O|P2O5|FeS2|CuFeS2|Cu2S|NH3|CH4|"
    r"SO42-|CO32-|PO43-|Fe2\+|Fe3\+|Cu2\+|Ca2\+|Mg2\+|Zn2\+|Pb2\+|NH4\+|"
    r"(?:km|m|dm|cm|mm|μm|nm)[23]|"
    r"(?:min|s|h|L|mL|mol|g|kg|t|m|cm|mm|km)-[123]|"
    r"10\^-?\d+"
    r")(?![A-Za-z0-9])"
)
REF_HEAD_RE = re.compile(r"^\s*(?:参\s*考\s*文\s*献|references)\s*[:：]?\s*$", re.I)
INVIS = {
    "\u200b": "零宽空格",
    "\u200c": "零宽不连字",
    "\u200d": "零宽连字",
    "\ufeff": "BOM",
    "\u00ad": "软连字符",
    "\u00a0": "不换行空格",
    "\u2009": "窄空格",
    "\u202f": "窄不换行空格",
    "\u2007": "数字空格",
    "\u2002": "en 空格",
    "\u2003": "em 空格",
}
# U+3000 full-width ideographic space is standard in GB/T 7713.2 for heading number gap.
KB_OK = set(
    "\u3000，。、；：？！“”‘’（）《》〈〉【】——…·～〔〕×÷±°℃→←↑↓①②③④⑤⑥⑦⑧⑨⑩"
    "αβγδεζηθικλμνξοπρστυφχψωΑΒΓΔΕΖΗΘΙΚΛΜΝΞΟΠΡΣΤΥΦΧΨΩ"
)
VAR = {
    "\u2236": ("比号 ∶", ":"),
    "\u2212": ("数学减号 −", "-"),
    "\u2013": ("en dash –", "- 或 ～"),
    "\u2012": ("figure dash", "-"),
    "\u2010": ("连字符 ‐", "-"),
    "\u2011": ("不换行连字符", "-"),
    "\u2015": ("水平线 ―", "-"),
    "\uff0d": ("全角连字符 －", "-"),
    "\u22c5": ("点乘 ⋅", "·"),
    "\u2215": ("除号 ∕", "/"),
    "\u2044": ("分数斜线 ⁄", "/"),
    "\u2217": ("星号 ∗", "*"),
    "\u00b5": ("微符号 µ", "μ (U+03BC)"),
    "\u2300": ("直径符号 ⌀", "Φ (U+03A6)"),
    "\u00d8": ("Ø", "Φ"),
    "\u2205": ("空集 ∅", "—"),
    "\u03d5": ("phi 符号 ϕ", "φ/Φ"),
    "\u0278": ("ɸ", "φ/Φ"),
    "\u03f5": ("ϵ", "ε"),
    "\u03d1": ("ϑ", "θ"),
    "\u03c2": ("ς", "σ"),
    "\u2032": ("撇 ′", "'"),
    "\u2033": ("双撇 ″", '"'),
    "\u2126": ("欧姆符号 Ω", "ω/Ω"),
    "\u2206": ("增量符 ∆", "Δ"),
    "\u2211": ("求和号 ∑", "Σ"),
}
MATH_ONLY = set("≤≥≠≈∞√∏∫∂∇∈∉⊂⊆∪∩∀∃⇒⇔∠⊥∥△▽≪≫∝")

HEAD_RE = re.compile(r"^\d+(?:\.\d+)*\s*[、.．]?\s*\S")
CAP_RE = re.compile(r"^(图|表|Fig\.?|Table)\s*\d", re.I)
REF_RE = re.compile(r"^\[\d+\]")
NOTE_RE = re.compile(r"^注[:：]")
FRONT_RE = re.compile(
    r"^(摘\s*要|关键词|关键字|Abstract|Key\s*words?|中图分类号|"
    r"文献标[识志]码|DOI|收稿日期|基金项目|作者简介|通信作者|"
    r"参考文献|References|致\s*谢)",
    re.I,
)
UNIFORM_KEYS = {"中/西字体", "字号", "首行缩进(字符)", "行距(line/rule)", "段前/段后", "对齐"}

# ECMA-376 Part 1 §17.3.1.26 / §17.3.2.28 sequence orders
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

GENERATOR_LIB = [
    "python-docx", "python docx", "docx4j", "aspose", "spire.doc",
    "openxml", "open xml sdk", "pandoc", "phpword", "phpdocx",
    "telerik", "reportlab", "mammoth", "docxgen", "xlsxwriter",
]
OTHER_WP = [
    "libreoffice", "openoffice", "wps", "google", "pages", "onlyoffice",
    "neoffice", "yozo",
]
FROZEN_DATES = [
    "2013-12-23T23:15:00Z",
    "1601-01-01T00:00:00Z",
    "1980-01-01T00:00:00Z",
]


def get_xml_tag(xml_text: str, tag: str):
    m = re.search(r"<%s\s*/>" % re.escape(tag), xml_text)
    if m:
        return ""
    m = re.search(
        r"<%s[^>]*>(.*?)</%s>" % (re.escape(tag), re.escape(tag)),
        xml_text,
        re.S,
    )
    return m.group(1).strip() if m else None


def para_kind(text: str, style: str) -> str:
    t = text.strip()
    if not t:
        return "空段"
    if REF_RE.match(t):
        return "参考文献条"
    if CAP_RE.match(t):
        return "图题/表题"
    if NOTE_RE.match(t):
        return "表注/图注"
    if FRONT_RE.match(t):
        return "前置引题"
    if HEAD_RE.match(t) and len(t) < 35 and "。" not in t:
        return "标题（一级）" if "." not in t.split()[0] else "标题（二级）"
    return f"正文[{style}]"


def iter_runs(el):
    """Yield (run_element, text, field_depth). depth > 0 means inside a Word field."""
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
        t = "".join(x.text or "" for x in r.findall(qn("w:t")))
        yield r, t, depth


def half_pt(val):
    try:
        return int(val) / 2
    except (TypeError, ValueError):
        return None


def p_info(p):
    el = p._element
    pPr = el.find(qn("w:pPr"))
    ind = pPr.find(qn("w:ind")) if pPr is not None else None
    sp = pPr.find(qn("w:spacing")) if pPr is not None else None
    jc = pPr.find(qn("w:jc")) if pPr is not None else None
    fonts, sizes, bolds, verts, italics = (
        Counter(), Counter(), Counter(), Counter(), Counter()
    )
    for r, t, depth in iter_runs(el):
        if depth > 0 or not t.strip():
            continue
        rPr = r.find(qn("w:rPr"))
        if rPr is None:
            fonts["继承"] += 1
            sizes["继承"] += 1
            continue
        rf = rPr.find(qn("w:rFonts"))
        if rf is None:
            fonts["继承"] += 1
        else:
            fonts[f"{rf.get(qn('w:ascii')) or '?'}/{rf.get(qn('w:eastAsia')) or '?'}"] += 1
        sz = rPr.find(qn("w:sz"))
        sizes[f"{half_pt(sz.get(qn('w:val')))}pt" if sz is not None else "继承"] += 1
        b = rPr.find(qn("w:b"))
        bolds["粗" if b is not None and b.get(qn("w:val")) not in ("0", "false") else "常规"] += 1
        v = rPr.find(qn("w:vertAlign"))
        if v is not None:
            verts[v.get(qn("w:val"))] += 1
        it = rPr.find(qn("w:i"))
        if it is not None and it.get(qn("w:val")) not in ("0", "false"):
            italics["斜体"] += 1
    return dict(
        first_line_chars=ind.get(qn("w:firstLineChars")) if ind is not None else None,
        first_line=ind.get(qn("w:firstLine")) if ind is not None else None,
        left_chars=ind.get(qn("w:leftChars")) if ind is not None else None,
        hanging_chars=ind.get(qn("w:hangingChars")) if ind is not None else None,
        line=sp.get(qn("w:line")) if sp is not None else None,
        line_rule=sp.get(qn("w:lineRule")) if sp is not None else None,
        before=sp.get(qn("w:before")) if sp is not None else None,
        after=sp.get(qn("w:after")) if sp is not None else None,
        jc=jc.get(qn("w:val")) if jc is not None else None,
        fonts=dict(fonts),
        sizes=dict(sizes),
        bolds=dict(bolds),
        verts=dict(verts),
        italics=dict(italics),
    )


def audit_format(path: Path):
    doc = Document(str(path))
    data = {}
    lines = []
    add = lines.append

    # ---------- A: Package & counts ----------
    with zipfile.ZipFile(path) as z:
        xmls = [n for n in z.namelist() if n.endswith((".xml", ".rels"))]
        bad = []
        for n in xmls:
            try:
                etree.fromstring(z.read(n))
            except Exception as e:
                bad.append((n, str(e)))
        disorder = Counter()
        for n in ("word/document.xml", "word/styles.xml"):
            try:
                r = etree.fromstring(z.read(n))
            except KeyError:
                continue
            for tag, order in (("pPr", PPR_ORDER), ("rPr", RPR_ORDER)):
                for el in r.iter(W + tag):
                    ks = [etree.QName(k).localname for k in el if isinstance(k.tag, str)]
                    ix = [order.index(k) for k in ks if k in order]
                    if len(ix) != len(ks) or ix != sorted(ix):
                        disorder[f"{n.split('/')[-1]}:{tag}"] += 1

    xb = doc.element.body.xml
    non_empty_paras = sum(1 for p in doc.paragraphs if p.text.strip())
    ref_fields = {
        "zotero_item": xb.count("ADDIN ZOTERO_ITEM"),
        "zotero_bibl": xb.count("ADDIN ZOTERO_BIBL"),
        "endnote_cite": xb.count("ADDIN EN.CITE"),
        "noteexpress_ref": xb.count("ADDIN NE.Ref"),
        "fld_begin": xb.count('w:fldCharType="begin"'),
        "fld_end": xb.count('w:fldCharType="end"'),
    }
    struct_counts = {
        tag: len(list(doc.element.body.iter(W + tag)))
        for tag in ["tab", "br", "cr", "sym", "drawing", "noBreakHyphen", "softHyphen"]
    }
    data["package"] = {
        "file": path.name,
        "size_bytes": path.stat().st_size,
        "xml_count": len(xmls),
        "xml_errors": bad,
        "paragraphs": non_empty_paras,
        "tables": len(doc.tables),
        "inline_shapes": len(doc.inline_shapes),
        "reference_fields": ref_fields,
        "structural_elements": struct_counts,
        "schema_disorder": dict(disorder),
    }

    add("== A 包结构与计数 ==")
    add(f"  文件：{path.name}  ({path.stat().st_size / 1024:.1f} KB)")
    add(f"  XML/rels {len(xmls)} 个，解析失败 {bad if bad else '无'}")
    add(f"  段落（非空）{non_empty_paras}；表格 {len(doc.tables)}；图片 {len(doc.inline_shapes)}")
    add(
        f"  引文与域：Zotero(ITEM={ref_fields['zotero_item']}, BIBL={ref_fields['zotero_bibl']})，"
        f"EndNote={ref_fields['endnote_cite']}，NoteExpress={ref_fields['noteexpress_ref']}；"
        f"fldChar begin={ref_fields['fld_begin']} / end={ref_fields['fld_end']}"
    )
    add(f"  结构元素：{struct_counts}")
    add(
        "  元素顺序（ECMA-376 sequence）："
        + (
            "全部合规"
            if not disorder
            else f"{dict(disorder)} 处乱序 [WARN] —— Word 可打开但严格校验器会报 Schema 错误，"
            f"运行 docx_fix.py 写盘时会自动重排"
        )
    )

    # ---------- B/C: Encoding & symbols outside fields ----------
    body_chars, field_chars, ref_chars = Counter(), Counter(), Counter()
    fmt = Counter()
    pseudo_empty = Counter()

    def scan_el(el, in_ref=False):
        for r, t, depth in iter_runs(el):
            if r.find(qn("w:instrText")) is not None:
                field_chars.update(r.find(qn("w:instrText")).text or "")
                continue
            if depth > 0:
                field_chars.update(t)
                continue
            body_chars.update(t)
            if in_ref:
                ref_chars.update(t)
            rPr = r.find(qn("w:rPr"))
            if rPr is not None and rPr.find(qn("w:vertAlign")) is not None:
                fmt[rPr.find(qn("w:vertAlign")).get(qn("w:val"))] += 1
            if not t:
                kids = {etree.QName(c).localname for c in r}
                pseudo_empty["含 " + ",".join(sorted(kids)) if kids else "真空白 run"] += 1

    for p in doc.paragraphs:
        scan_el(p._element, in_ref=bool(REF_RE.match(p.text.strip())))
    for tb in doc.tables:
        for row in tb.rows:
            for c in row.cells:
                for p in c.paragraphs:
                    scan_el(p._element)

    bad_sup = [(c, body_chars[c]) for c in body_chars if c in SUP_CHARS]
    bad_sub = [(c, body_chars[c]) for c in body_chars if c in SUB_CHARS]
    inv = [(INVIS[c], body_chars[c]) for c in body_chars if c in INVIS]
    comb = [(f"U+{ord(c):04X}", body_chars[c]) for c in body_chars if ud.category(c) == "Mn"]
    data["encoding"] = {
        "true_vert_align": dict(fmt),
        "unicode_superscripts": bad_sup,
        "unicode_subscripts": bad_sub,
        "invisible_chars": inv,
        "combining_marks": comb,
        "non_text_runs": dict(pseudo_empty),
    }

    add("\n== B 编码层 ==")
    add(f"  真上下标格式（域外）：{dict(fmt)}")
    add(f"  Unicode 上标字符：{bad_sup if bad_sup else '无'}")
    add(f"  Unicode 下标字符：{bad_sub if bad_sub else '无'}")
    add(f"  不可见字符：{inv if inv else '无'}")
    add(f"  组合字符（Mn）：{comb if comb else '无'}")
    add(f"  非文字 run（供校验参考）：{dict(pseudo_empty)}")

    ord_cat = {"FORMAT": 0, "INVIS": 1, "FW": 2, "VAR": 3, "NAME": 3.5, "UNKNOWN": 4, "MATH": 5, "OK": 6}
    rows = []
    for ch, n in body_chars.items():
        if ord(ch) < 128 or "\u4e00" <= ch <= "\u9fff":
            continue
        if ch in SUP_CHARS or ch in SUB_CHARS:
            cat, note = "FORMAT", "应为 Word 上下标格式"
        elif ch in INVIS:
            cat, note = "INVIS", INVIS[ch]
        elif ch in VAR:
            cat, note = "VAR", f"{VAR[ch][0]} -> 建议 {VAR[ch][1]}"
        elif "\uff01" <= ch <= "\uff5e" and ch not in KB_OK:
            cat, note = "FW", "全角拉丁/数字/符号 -> 改半角"
        elif ch in MATH_ONLY:
            cat, note = "MATH", "需插入符号（非键盘），按学科惯例定"
        elif ch in KB_OK:
            cat, note = "OK", "键盘/输入法可出"
        elif ud.name(ch, "").startswith("LATIN") and "WITH" in ud.name(ch, ""):
            cat, note = "NAME", "拉丁变音字母（外国人名/题名）——保留，勿改"
        else:
            cat, note = "UNKNOWN", "未收录，人工判定"
        ref_only = ref_chars.get(ch, 0) == n
        if cat in ("VAR", "FW", "UNKNOWN") and ref_only:
            note += "｜仅出现在参考文献里"
        rows.append((ord_cat[cat], cat, ch, n, note, ref_only))
    rows.sort(key=lambda x: (x[0], -x[3]))

    need_fix = sum(n for _, cat, _, n, _, _ in rows if cat in ("FORMAT", "INVIS", "FW"))
    var_total = sum(n for _, cat, _, n, _, _ in rows if cat == "VAR")
    var_ref = sum(n for _, cat, _, n, _, ro in rows if cat == "VAR" and ro)
    unk_total = sum(n for _, cat, _, n, _, _ in rows if cat == "UNKNOWN")
    fc = Counter(c for c in field_chars if ord(c) > 127)
    data["symbols"] = {
        "need_fix_count": need_fix,
        "variant_count": var_total,
        "variant_ref_only_count": var_ref,
        "unknown_count": unk_total,
        "field_non_ascii_count": sum(fc.values()),
        "items": [
            {"category": cat, "char": ch, "codepoint": f"U+{ord(ch):04X}", "count": n, "note": note, "ref_only": ro}
            for _, cat, ch, n, note, ro in rows
        ],
    }

    add("\n== C 符号层（域外非 ASCII 非汉字）==")
    for _, cat, ch, n, note, _ in rows:
        add(f"  [{cat:<7}] {ch!r} U+{ord(ch):04X} x{n:<4} {ud.name(ch, '?')[:36]:<36} {note}")
    add(
        f"  —— 需改（FORMAT/INVIS/FW）：{need_fix} 处；同形异码(VAR)：{var_total} 处"
        f"（仅在参考文献中 {var_ref} 处，勿改）；未收录：{unk_total} 处"
    )
    add(f"  域指令内另有 {sum(fc.values())} 个非 ASCII 字符（文献管理器元数据，不处理）")

    # ---------- D: Typography uniformity ----------
    add("\n== D 排版层（按段落类型归并）==")
    groups = defaultdict(list)
    first_seen = False
    for p in doc.paragraphs:
        t = p.text.strip()
        if not t:
            continue
        if not first_seen:
            first_seen = True
            groups["题目"].append(p)
            continue
        groups[para_kind(t, p.style.name)].append(p)

    typo_summary = {}
    for k in sorted(groups):
        items = groups[k]
        agg = defaultdict(Counter)
        for p in items:
            i = p_info(p)
            agg["中/西字体"][f"{list(i['fonts'])[0] if i['fonts'] else '域内文字'}"] += 1
            agg["字号"][f"{list(i['sizes'])[0] if i['sizes'] else '域内文字'}"] += 1
            agg["首行缩进(字符)"][f"{(int(i['first_line_chars']) / 100) if i['first_line_chars'] else '无'}"] += 1
            agg["行距(line/rule)"][f"{i['line']}/{i['line_rule']}"] += 1
            agg["段前/段后"][f"{i['before']}/{i['after']}"] += 1
            agg["对齐"][str(i["jc"])] += 1
            agg["上下标"][str(i["verts"]) if i["verts"] else "-"] += 1
            agg["斜体"][str(i["italics"]) if i["italics"] else "-"] += 1
        inconsistent = []
        add(f"\n  -- {k}（{len(items)} 段）例：{items[0].text.strip()[:32]!r}")
        for key, c in agg.items():
            top = "；".join(f"{v}x{n}" for v, n in c.most_common(4))
            real = {x for x in c if x != "域内文字"}
            is_bad = len(real) > 1 and key in UNIFORM_KEYS
            if is_bad:
                inconsistent.append(key)
            flag = "  [WARN 不统一]" if is_bad else ""
            add(f"     {key}：{top}{flag}")
        typo_summary[k] = {
            "count": len(items),
            "inconsistent_keys": inconsistent,
        }
    data["typography"] = typo_summary

    # ---------- E: Academic layout conventions ----------
    add("\n== E 体例层（只报告，改不改由作者定）==")
    cn_cap_re = re.compile(r"^(图|表)\s*\d")
    en_cap_re = re.compile(r"^(Fig\.?|Figure|Table)\s*\d", re.I)
    cap_paras = [(idx, p.text.strip()) for idx, p in enumerate(doc.paragraphs) if CAP_RE.match(p.text.strip())]
    cn_caps = [(idx, t) for idx, t in cap_paras if cn_cap_re.match(t)]
    en_only_caps = {idx for idx, t in cap_paras if en_cap_re.match(t)}
    if cn_caps:
        paired_en = 0
        for idx, t in cn_caps:
            if re.search(r"[A-Za-z]{4,}", t) or (idx + 1 in en_only_caps) or (idx - 1 in en_only_caps):
                paired_en += 1
        caps_total, caps_with_en = len(cn_caps), paired_en
    else:
        caps_total = len(cap_paras)
        caps_with_en = sum(1 for _, t in cap_paras if re.search(r"[A-Za-z]{4,}", t))
    add(
        f"  图题/表题 {caps_total} 条，其中含英文对照 {caps_with_en} 条"
        f"{'  [INFO 缺英文对照]' if caps_with_en < caps_total else ''}"
    )

    body_seq = []
    for ch in doc.element.body.iterchildren():
        tag = etree.QName(ch).localname
        if tag == "p":
            t = "".join(n.text or "" for n in ch.iter(qn("w:t"))).strip()
            if t:
                body_seq.append(("p", t))
        elif tag == "tbl":
            body_seq.append(("tbl", f"{len(ch.findall(qn('w:tr')))}行"))

    table_note_issues = []
    for i, (kind, _t) in enumerate(body_seq):
        if kind == "tbl":
            prev = body_seq[i - 1] if i else ("", "")
            nxt = body_seq[i + 1] if i + 1 < len(body_seq) else ("", "")
            if NOTE_RE.match(nxt[1] or ""):
                add(f"  块 {i}：表注在表下方（合规）；表题：{prev[1][:24]!r}")
            if NOTE_RE.match(prev[1] or "") and CAP_RE.match(body_seq[i - 2][1] if i >= 2 else ""):
                msg = f"块 {i}：表注排在表上方（应移至表下）：{prev[1][:30]!r}"
                table_note_issues.append(msg)
                add(f"  [WARN] {msg}")

    gaps = Counter()
    for p in doc.paragraphs:
        t = p.text.strip()
        m = re.match(r"^(\d+(?:\.\d+)*)(\s*)(\S)", t)
        if not (m and len(t) < 35 and "。" not in t):
            continue
        s = m.group(2)
        if s == "\u3000":
            gaps["全角空格x1(合规)"] += 1
        elif s == "":
            gaps["无间隔[WARN]"] += 1
        elif set(s) <= {" "}:
            gaps[
                f"半角空格x{len(s)}"
                + ("(约1汉字)" if len(s) == 2 else "(不足1汉字)[WARN]" if len(s) == 1 else "(过宽)[WARN]")
            ] += 1
        else:
            gaps["其他空白字符[WARN]"] += 1
    if gaps:
        add(f"  章节编号后间隔：{dict(gaps)}（GB/T 7713.2 要求空 1 个汉字间隙）")

    ital = sum(
        1
        for p in doc.paragraphs
        for r, t, d in iter_runs(p._element)
        if d == 0
        and t.strip()
        and r.find(qn("w:rPr")) is not None
        and r.find(qn("w:rPr")).find(qn("w:i")) is not None
    )
    add(f"  斜体 run（域外）：{ital}（GB/T 7713.2 5.3.3 量符号斜体，按期刊要求核对）")

    dash = Counter()
    for ti, tb in enumerate(doc.tables, 1):
        for row in tb.rows:
            for c in row.cells:
                if c.text.strip() in ("—", "－"):
                    dash[f"表{ti}"] += 1
    add(
        f"  表格空缺符 '—'：{dict(dash) if dash else '无'}"
        "（GB/T 7713.2：空白=无此项，—=测过未发现，0=实测为零）"
    )

    arrow = "\u2192"
    arr_cells, arr_body = [], 0
    for ti, tb in enumerate(doc.tables, 1):
        for ri, row in enumerate(tb.rows):
            for ci, c in enumerate(row.cells):
                n = c.text.count(arrow)
                if n:
                    arr_cells.append((ti, ri, ci, n, c.text.strip()[:40]))
    for p in doc.paragraphs:
        arr_body += p.text.count(arrow)
    n_arr = sum(a[3] for a in arr_cells)
    if n_arr or arr_body:
        rows_affected = len({(a[0], a[1]) for a in arr_cells})
        add(
            f"  表格内符号 '{arrow}'：{n_arr} 处（{rows_affected} 行）；正文 {arr_body} 处"
            " [INFO] —— 非化学方程式的数值变化建议对照本学科文献惯例核对（如写「由 X 降至 Y」）"
        )
        for ti, ri, ci, n, s in arr_cells[:8]:
            add(f"     表{ti} 第{ri}行 第{ci + 1}列（{n} 处）：{s}")
    else:
        add(f"  表格内符号 '{arrow}'：无")

    # Plain-text suspected sub/superscripts (read-only hint only; never auto-fixed)
    # Also report CJK <-> digit/ASCII manual spacing ("Pangu" whitespace) vs GB unit spacing.
    cjk_sp_stats = {
        "zh_num_spaced": 0,
        "zh_num_tight": 0,
        "zh_en_spaced": 0,
        "zh_en_tight": 0,
        "unit_spaced": 0,
        "unit_tight": 0,
        "thousands_spaced": 0,
    }
    head_strip_e = re.compile(r"^(?:摘\s+要：|(?:图|表)\s*\d+\s+|\d+(?:\.\d+)*\s+)")
    unit_pat_e = r"(?:mm|cm|km|μm|µm|nm|kW|MW|kg|r/min|min|t/h|g/cm|g/t|kg/t|kW·h|m/s|h|d|t|A|J|N|V|W|s|m)(?=[^A-Za-z]|$)"
    sp_texts = []
    in_refs_sp = False
    for p in doc.paragraphs:
        pt = p.text.strip()
        if REF_HEAD_RE.match(pt):
            in_refs_sp = True
            continue
        if in_refs_sp or not pt:
            continue
        if re.match(r"^(?:DOI|Fig\.?|Figure|Table|Abstract|Key\s*words?)\b", pt, re.I):
            continue
        if re.search(r"[\u4e00-\u9fff]", pt) and not re.search(r"\b\d{6}\b", pt):
            sp_texts.append(head_strip_e.sub("", pt))
    for tb in doc.tables:
        for row in tb.rows:
            for c in row.cells:
                for p in c.paragraphs:
                    pt = p.text.strip()
                    if pt and re.search(r"[\u4e00-\u9fff]", pt):
                        sp_texts.append(pt)
    if sp_texts:
        joined_sp = "\n".join(sp_texts)
        cjk_sp_stats["zh_num_spaced"] = len(re.findall(r"[\u4e00-\u9fff] [0-9]|[0-9] [\u4e00-\u9fff]", joined_sp))
        cjk_sp_stats["zh_num_tight"] = len(re.findall(r"[\u4e00-\u9fff][0-9]|[0-9][\u4e00-\u9fff]", joined_sp))
        cjk_sp_stats["zh_en_spaced"] = len(re.findall(r"[\u4e00-\u9fff] [A-Za-z]|[A-Za-z] [\u4e00-\u9fff]", joined_sp))
        cjk_sp_stats["zh_en_tight"] = len(re.findall(r"[\u4e00-\u9fff][A-Za-z]|[A-Za-z][\u4e00-\u9fff]", joined_sp))
        cjk_sp_stats["unit_spaced"] = len(re.findall(rf"\d {unit_pat_e}", joined_sp))
        cjk_sp_stats["unit_tight"] = len(re.findall(rf"\d{unit_pat_e}", joined_sp))
        cjk_sp_stats["thousands_spaced"] = len(re.findall(r"\d \d{3}\b", joined_sp))
    add(
        f"  中西文/数字手动空格：汉字↔数字 {cjk_sp_stats['zh_num_spaced']} 空/{cjk_sp_stats['zh_num_tight']} 紧贴；"
        f"汉字↔西文 {cjk_sp_stats['zh_en_spaced']} 空/{cjk_sp_stats['zh_en_tight']} 紧贴；"
        f"数值+单位 {cjk_sp_stats['unit_spaced']} 空/{cjk_sp_stats['unit_tight']} 紧贴（国标留空，勿删）；"
        f"千位空格 {cjk_sp_stats['thousands_spaced']} 处（国标保留）"
    )

    # Plain-text suspected unformatted sub/superscripts (read-only hint only; never auto-fixed)
    def plain_text_chunks(p_el):
        """Merge adjacent normal (non-field, non-vertAlign) runs so already-formatted H<sub>2</sub>O is never flagged."""
        chunks, buf = [], []
        for r, t, d in iter_runs(p_el):
            if d > 0:
                if buf:
                    chunks.append("".join(buf))
                    buf = []
                continue
            rPr = r.find(qn("w:rPr"))
            va = rPr.find(qn("w:vertAlign")) if rPr is not None else None
            if va is not None and va.get(qn("w:val")) in ("superscript", "subscript"):
                if buf:
                    chunks.append("".join(buf))
                    buf = []
                continue
            if t:
                buf.append(t)
        if buf:
            chunks.append("".join(buf))
        return chunks

    plain_script_hits = []
    in_refs_e = False
    for pi, p in enumerate(doc.paragraphs):
        ptxt = p.text.strip()
        if REF_HEAD_RE.match(ptxt):
            in_refs_e = True
            continue
        if in_refs_e:
            continue
        for ch_txt in plain_text_chunks(p._element):
            for m in PLAIN_SCRIPT_RE.finditer(ch_txt):
                plain_script_hits.append({
                    "loc": f"段{pi}",
                    "match": m.group(0),
                    "snippet": ch_txt[max(0, m.start() - 12) : min(len(ch_txt), m.end() + 12)].strip(),
                })
    for ti, tb in enumerate(doc.tables, 1):
        for ri, row in enumerate(tb.rows, 1):
            for ci, c in enumerate(row.cells, 1):
                for p in c.paragraphs:
                    for ch_txt in plain_text_chunks(p._element):
                        for m in PLAIN_SCRIPT_RE.finditer(ch_txt):
                            plain_script_hits.append({
                                "loc": f"表{ti}-R{ri}-C{ci}",
                                "match": m.group(0),
                                "snippet": ch_txt[max(0, m.start() - 12) : min(len(ch_txt), m.end() + 12)].strip(),
                            })

    if plain_script_hits:
        cnt_ps = Counter(h["match"] for h in plain_script_hits)
        add(
            f"  疑似纯文本未转上下标：{len(plain_script_hits)} 处 {dict(cnt_ps.most_common(10))}"
            " [INFO] —— 仅提示不自动改，请结合本专业规范由作者确认"
        )
        for h in plain_script_hits[:10]:
            add(f"     {h['loc']}  {h['match']!r}  — {h['snippet']!r}")
    else:
        add("  疑似纯文本未转上下标：无")

    # Section page numbers & text area + tblGrid overflow check
    sections_info = []
    min_text_twips = None
    for i, s in enumerate(doc.sections):
        ftxt = "".join(p._element.xml for p in s.footer.paragraphs)
        text_w_cm = (s.page_width - s.left_margin - s.right_margin) / 360000.0
        text_w_twips = int((s.page_width - s.left_margin - s.right_margin) / 635)
        if min_text_twips is None or text_w_twips < min_text_twips:
            min_text_twips = text_w_twips
        has_pg = "PAGE" in ftxt
        sections_info.append({"section": i, "has_page_number": has_pg, "text_width_cm": round(text_w_cm, 2)})
        add(f"  节{i}：页码域 {'有' if has_pg else '无 [WARN]'}；版心 {text_w_cm:.2f} cm")

    grid_warns = []
    for ti, tb in enumerate(doc.tables, 1):
        tbl_grid = tb._element.find(qn("w:tblGrid"))
        if tbl_grid is None:
            continue
        cols = [int(gc.get(qn("w:w"))) for gc in tbl_grid.findall(qn("w:gridCol")) if gc.get(qn("w:w"))]
        grid_sum = sum(cols)
        if min_text_twips and grid_sum > min_text_twips * 1.05:
            msg = f"表{ti} tblGrid 总宽 {grid_sum} twips ({grid_sum/567:.2f} cm) 超出版心 ({min_text_twips/567:.2f} cm)"
            grid_warns.append(msg)
            add(f"  [WARN] {msg}")

    data["conventions"] = {
        "captions_total": caps_total,
        "captions_with_en": caps_with_en,
        "table_note_issues": table_note_issues,
        "heading_gaps": dict(gaps),
        "italic_runs": ital,
        "table_dashes": dict(dash),
        "table_arrows": n_arr,
        "body_arrows": arr_body,
        "plain_text_script_candidates": plain_script_hits,
        "sections": sections_info,
        "table_grid_warnings": grid_warns,
        "cjk_spacing": cjk_sp_stats,
    }
    return data, lines


def audit_provenance(path: Path):
    rows = []

    def add_row(level, item, detail, action=""):
        rows.append({"level": level, "item": item, "detail": detail, "action": action})

    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        core = z.read("docProps/core.xml").decode("utf-8", "ignore") if "docProps/core.xml" in names else ""
        app = z.read("docProps/app.xml").decode("utf-8", "ignore") if "docProps/app.xml" in names else ""
        cust = z.read("docProps/custom.xml").decode("utf-8", "ignore") if "docProps/custom.xml" in names else ""
        doc = z.read("word/document.xml").decode("utf-8", "ignore") if "word/document.xml" in names else ""
        setx = z.read("word/settings.xml").decode("utf-8", "ignore") if "word/settings.xml" in names else ""

    creator = get_xml_tag(core, "dc:creator")
    desc = get_xml_tag(core, "dc:description")
    lastmod = get_xml_tag(core, "cp:lastModifiedBy")
    rev = get_xml_tag(core, "cp:revision")
    created = get_xml_tag(core, "dcterms:created")
    modified = get_xml_tag(core, "dcterms:modified")

    # F1
    for label, val in (("dc:creator", creator), ("dc:description", desc), ("cp:lastModifiedBy", lastmod)):
        if not val:
            continue
        low = val.lower()
        if any(g in low for g in GENERATOR_LIB):
            add_row("F1", f"core.xml {label}", f"值为 {val!r}（程序库）", "清空或改为真实作者名")
        elif any(g in low for g in OTHER_WP):
            add_row("F3", f"core.xml {label}", f"值为 {val!r}（其他文字处理器，非问题）")
    if creator == "":
        add_row("F1", "core.xml dc:creator", "为空——正常投稿建议填真实作者名", '用 docx_fix.py --fix-provenance --author "姓名" 填入')

    a_app = get_xml_tag(app, "Application")
    a_ver = get_xml_tag(app, "AppVersion")
    if a_app:
        low = a_app.lower()
        if any(g in low for g in GENERATOR_LIB) or "macintosh" in low:
            add_row("F1", "app.xml Application", f"值为 {a_app!r}", "不要手改冒充 Word；在 Word 中打开另存一次即可变成真值")

    words = get_xml_tag(app, "Words")
    chars = get_xml_tag(app, "Characters")
    paras = get_xml_tag(app, "Paragraphs")

    # F2
    if a_app and "word" in a_app.lower() and (words in ("0", None)) and (chars in ("0", None)):
        add_row(
            "F2",
            "app.xml 统计字段",
            f"Words={words} Characters={chars} Paragraphs={paras} 而 Application={a_app!r}",
            "真实 Word 保存会填写统计；说明文件由脚本生成",
        )
    if created and modified and created == modified and created in FROZEN_DATES:
        add_row("F2", "core.xml 时间戳", f"created == modified == {created}（模板固定值）", "在 Word 中另存一次会自然刷新")
    if rev == "1":
        add_row("F2", "core.xml cp:revision", "= 1（从未二次保存）")

    # X: submission blockers
    if "word/comments.xml" in names:
        add_row("X", "word/comments.xml", f"存在 {doc.count('commentReference')} 处批注引用", "投稿前应删除全部批注")
    if "word/people.xml" in names:
        add_row("X", "word/people.xml", "存在（记录批注/合著者姓名）", "匿名评审前需清理")
    for tag, label in (
        ("w:ins", "插入修订"),
        ("w:del", "删除修订"),
        ("w:moveFrom", "移动修订"),
        ("w:moveTo", "移动修订"),
    ):
        n = len(re.findall(r"<%s[\s>]" % tag, doc))
        if n:
            add_row("X", f"修订痕迹 {tag}", f"{n} 处{label}", "接受或拒绝全部修订")
    if "w:trackChanges" in setx:
        add_row("X", "settings.xml", "修订模式处于开启状态", "关闭修订")
    if "documentProtection" in setx:
        add_row("X", "settings.xml", "设置了文档保护", "解除保护")
    n_vanish = doc.count("<w:vanish")
    if n_vanish:
        add_row("X", "隐藏文字 w:vanish", f"{n_vanish} 处", "取消隐藏并检查删除")
    if "docProps/thumbnail.jpeg" in names:
        add_row("X", "docProps/thumbnail.jpeg", "模板缩略图（可能泄露模板原作者文档预览）", "可用 docx_fix.py --fix-provenance 删除")

    # F3
    n_rsid_attr = len(re.findall(r'w:rsid\w*="', doc))
    n_rsid_decl = len(re.findall(r"<w:rsid ", setx))
    n_break = doc.count("lastRenderedPageBreak")
    add_row(
        "F3",
        "rsid 属性 / 声明",
        f"{n_rsid_attr} 个属性、{n_rsid_decl} 条会话声明",
        "" if n_rsid_attr else "为 0 -> 未被桌面版 Word 保存过（不等于 AI）",
    )
    add_row(
        "F3",
        "lastRenderedPageBreak",
        f"{n_break} 处",
        "" if n_break else "为 0 -> 从未被 Word 分页渲染",
    )
    ids = re.findall(r'w:rsidR="([0-9A-Fa-f]{8})"', doc)
    if ids:
        c = Counter(ids)
        top, topn = c.most_common(1)[0]
        sing = sum(1 for v in c.values() if v == 1)
        add_row(
            "F3",
            "rsid 会话聚类",
            f"段落 {len(ids)} / 不同 rsid {len(c)} / 最大簇 {top} 占 {100.0 * topn / len(ids):.0f}% / 单例 {sing} 段",
            "只提示：最大簇过高=单次会话成型；单例段=独立会话插入",
        )
    if core.startswith("<?xml version='1.0'"):
        add_row("F3", "core.xml 序列化", "XML 声明用单引号（lxml/脚本重写形态，Word 用双引号）")
    if cust:
        props = re.findall(r'name="([^"]+)"', cust)
        if props:
            add_row("F3", "custom.xml 自定义属性", ", ".join(props[:8]))
    if a_app and not (any(g in a_app.lower() for g in GENERATOR_LIB) or "macintosh" in a_app.lower()):
        add_row("OK", "app.xml Application", f"{a_app} / AppVersion {a_ver}")

    add_row(
        "F4",
        "「没有 rsid」",
        "不能作为 AI 证据：LibreOffice / WPS / Google Docs / pandoc 导出的 docx 同样无 Word rsid",
    )

    order = {"F1": 0, "F2": 1, "X": 2, "F3": 3, "OK": 4, "F4": 5}
    rows.sort(key=lambda r: order.get(r["level"], 9))
    lines = ["\n== F 容器与元数据层面（工具痕迹，非作者判定）=="]
    for r in rows:
        lines.append(f"  [{r['level']:<2}] {r['item']:<28} {r['detail']}")
        if r["action"]:
            lines.append(f"       {' ' * 28}-> {r['action']}")
    lines.append("  定位说明：文件层面反映的是「哪个软件最后保存」与「编辑分成几段」，不是「字是谁写的」。")
    return {"items": rows}, lines


def collect_targets(target: str, glob_pat: str):
    p = Path(target)
    if p.is_dir():
        return [
            p / f
            for f in sorted(os.listdir(p))
            if f.endswith(".docx") and not f.startswith("~$") and fnmatch.fnmatch(f, glob_pat)
        ]
    return [p]


def main():
    ap = argparse.ArgumentParser(
        description="Read-only DOCX presentation & provenance auditor.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "Examples:\n"
            "  python scripts/docx_audit.py manuscript.docx --out audit_report.txt\n"
            "  python scripts/docx_audit.py manuscript.docx --only provenance --json\n"
            "  python scripts/docx_audit.py ./manuscripts --glob \"*.docx\""
        ),
    )
    ap.add_argument("target", help="Path to a .docx file or a directory containing .docx files")
    ap.add_argument("--glob", default="*.docx", help="Glob filter when target is a directory")
    ap.add_argument("--only", choices=("all", "format", "provenance"), default="all", help="Audit scope (default: all)")
    ap.add_argument("--json", action="store_true", help="Output structured JSON report")
    ap.add_argument("--out", default=None, help="Optional output file path")
    args = ap.parse_args()

    files = collect_targets(args.target, args.glob)
    if not files:
        print(f"[docx_audit] No matching .docx files found under: {args.target}", file=sys.stderr)
        return 1

    all_json = []
    all_lines = []
    for path in files:
        if not path.is_file():
            print(f"[docx_audit] File not found: {path}", file=sys.stderr)
            return 1
        rec = {"file": str(path)}
        all_lines.append("=" * 78)
        all_lines.append(f"DOCX AUDIT: {path}")
        try:
            if args.only in ("all", "format"):
                fmt_data, fmt_lines = audit_format(path)
                rec["format"] = fmt_data
                all_lines.extend(fmt_lines)
            if args.only in ("all", "provenance"):
                prov_data, prov_lines = audit_provenance(path)
                rec["provenance"] = prov_data
                all_lines.extend(prov_lines)
        except Exception as exc:
            print(f"[docx_audit] Failed to audit {path}: {exc}", file=sys.stderr)
            return 1
        all_json.append(rec)

    output = json.dumps(all_json if len(all_json) > 1 else all_json[0], ensure_ascii=False, indent=2) if args.json else "\n".join(all_lines)
    if args.out:
        try:
            out_path = Path(args.out)
            out_path.parent.mkdir(parents=True, exist_ok=True)
            out_path.write_text(output, encoding="utf-8")
        except OSError as exc:
            print(f"[docx_audit] Failed to write output file {args.out}: {exc}", file=sys.stderr)
            return 1
    try:
        print(output)
        if args.out:
            print(f"\n[docx_audit] Report written to: {args.out}", file=sys.stderr)
    except BrokenPipeError:
        pass
    return 0


if __name__ == "__main__":
    sys.exit(main())
