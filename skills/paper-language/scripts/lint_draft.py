#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""draftgauge: Read-only deterministic text linter for Chinese academic drafts.

Companion to skills/paper-language Entry 3 (review & conservative polishing).
Supports .md, .txt, and .docx inputs (read-only; never modifies source files).

What it checks (mechanical, deterministic, locatable):
  1. Numeric-change arrow shorthand ("420→280" / "420->280"), excluding chemical arrows.
  2. Unicode pseudo-super/subscripts, invisible chars, and non-keyboard homoglyphs.
  3. Exclusive / priority claims ("首次/唯一/仅见/填补空白/均未涉及") needing scope or softening.
  4. Non-academic buzzwords, meta-writing leaks (prompt/dialogue phrases leaking into prose),
     & vague citation shells (missing "[n]"), with explicit separation for domain-exempt terms.
  5. Percentage-point vs. relative-percentage ambiguity near rate/ratio metrics.
  6. Unsupported degree adverbs ("显著/明显/大幅/极大") in sentences with no digits/citations.
  7. Guardrail D-level phrasing hints (contrastive rhetoric, empty colons, topic shells).
  8. Prose punctuation & dense-parentheses checks (v0.3.0/v0.3.2): narrative colons, CJK-to-CJK
     slashes ("混合/偏析"), heavy/multi-parentheses & short explanatory parens ("（如/例如/即…）"),
     review signposting ("基于此/下文…/首先…进而…随后…最后/句首例如"), and high-frequency "亦" density.
  9. Empirical convention & citation-style telemetry aligned with corpus_stats.py
     (narrative vs. parenthetical citations, diameter symbols, unit/pct/temp spacing, ranges).

What it deliberately NEVER does (per references/guardrails.md):
  - Never outputs an "AI probability" or pass/fail score.
  - Never checks sentence-length variance, paragraph uniformity, or deletes hedges.
  - Never auto-rewrites text.

Usage:
    python lint_draft.py draft.md [--profile domain-profile.md] [--json] [--out lint_report.md]
    python lint_draft.py manuscript.docx [--profile domain-profile.md]
"""
import argparse
import json
import re
import sys
from collections import Counter
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

# --- Shared convention regexes (aligned with corpus_stats.py) ---
CJK_RE = re.compile(r"[\u4e00-\u9fff]")
ARROW_NUM_RE = re.compile(r"\d+(?:\.\d+)?\s*[→⟶➔⇒]\s*\d+(?:\.\d+)?")
ARROW_ASCII_RE = re.compile(r"\d+(?:\.\d+)?\s*->\s*\d+(?:\.\d+)?")
CHEM_ARROW_CTX_RE = re.compile(r"(?:[A-Z][a-z]?\d*\s*\+\s*[A-Z]|[A-Z][a-z]?\d*[+-]\s*[→⟶➔⇒])")

NARRATIVE_CITE_RE = re.compile(
    r"[\u4e00-\u9fffA-Za-z·]{2,14}(?:等|等人)?\s*\[\s*\d+(?:[\s,\-–—]+\d+)*\s*\]\s*"
    r"(?:指出|研究|发现|提出|表明|报道|采用|利用|建立|分析|认为|通过|对|将|在)"
)
ANY_CITE_RE = re.compile(r"\[\s*\d+(?:[\s,\-–—]+\d+)*\s*\]")

UNIT_SPACED_RE = re.compile(r"\d\s+(?:mm|cm|m|km|μm|nm|kg|g|mg|t/h|kW|MPa|kPa|Pa|Hz|r/min|min|h|d|s|mL|L)(?![A-Za-z])")
UNIT_TIGHT_RE = re.compile(r"\d(?:mm|cm|μm|nm|kg|mg|t/h|kW|MPa|kPa|Hz|r/min|mL)(?![A-Za-z])")
PCT_SPACED_RE = re.compile(r"\d\s+%")
PCT_TIGHT_RE = re.compile(r"\d%")
TEMP_SPACED_RE = re.compile(r"\d\s+℃")
TEMP_TIGHT_RE = re.compile(r"\d℃")
RANGE_TILDE_RE = re.compile(r"\d+(?:\.\d+)?\s*[～~]\s*\d+(?:\.\d+)?")
RANGE_DASH_RE = re.compile(r"\d+(?:\.\d+)?\s*[—–\-]\s*\d+(?:\.\d+)?")
# CJK <-> ASCII/digit manual spacing ("Pangu" whitespace) telemetry; excludes leading numbering, unit spaces & thousands spaces.
HEAD_PREFIX_STRIP_RE = re.compile(r"^(?:摘\s+要：|(?:图|表|Fig\.?|Table)\s*\d+\s+|(?:#+\s*)?\d+(?:\.\d+)*\s+)", re.I)
EN_CAPTION_LINE_RE = re.compile(r"^\s*(?:Fig\.?|Figure|Table)\s*\d", re.I)
CJK_NUM_SPACED_RE = re.compile(r"[\u4e00-\u9fff] [0-9]|[0-9] [\u4e00-\u9fff]")
CJK_NUM_TIGHT_RE = re.compile(r"[\u4e00-\u9fff][0-9]|[0-9][\u4e00-\u9fff]")
CJK_EN_SPACED_RE = re.compile(r"[\u4e00-\u9fff] [A-Za-z]|[A-Za-z] [\u4e00-\u9fff]")
CJK_EN_TIGHT_RE = re.compile(r"[\u4e00-\u9fff][A-Za-z]|[A-Za-z][\u4e00-\u9fff]")

# --- Encoding & homoglyph sets (aligned with paper-docx/scripts/docx_audit.py) ---
PSEUDO_SCRIPT_CHARS = set("⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼⁽⁾ⁿ₀₁₂₃₄₅₆₇₈₉₊₋₌₍₎")
INVIS_CHARS = {
    "\u200b": "零宽空格",
    "\u200c": "零宽不连字",
    "\u200d": "零宽连字",
    "\ufeff": "BOM",
    "\u00ad": "软连字符",
}
HOMOGLYPH_CHARS = {
    "\u2236": "比号 ∶ (建议 :)",
    "\u2212": "数学减号 − (建议 -)",
    "\u00b5": "微符号 µ (建议 μ U+03BC)",
    "\u2300": "直径符号 ⌀ (建议 Φ U+03A6)",
    "\u00d8": "带斜线 Ø (建议 Φ)",
    "\u03d5": "异体 phi ϕ (建议 φ/Φ)",
    "\u22c5": "点乘 ⋅ (建议 ·)",
    "\u2215": "分数斜线 ∕ (建议 /)",
    "\u2044": "分数斜线 ⁄ (建议 /)",
}

# --- Reviewer checklist & guardrail regexes ---
EXCLUSIVE_RE = re.compile(
    r"国内外首次|国内外均未|填补了?[\u4e00-\u9fff]{0,8}空白|尚无同类研究|前所未有|"
    r"首次|首个|最早|首创|唯一|仅见|仅有|均未涉及|均未见"
)
# Whitelisted normal gap statements (not flagged unless EXCLUSIVE_RE matched)
BUZZWORD_RE = re.compile(
    r"赋能|抓手|赛道|底层逻辑|深耕|打通|齐心协力|攻坚克难|砥砺前行|蓬勃发展|"
    r"不可或缺|具有里程碑式的意义|发挥着不可替代的作用|为[\u4e00-\u9fff]{0,12}奠定了(?:坚实)?基础|"
    r"让我们拭目以待"
)
TERM_EXEMPT_WATCH_RE = re.compile(r"驱动|维度|重构|张力|闭环|沉淀|打造|博弈|口径")

VAGUE_CITE_SHELL_RE = re.compile(
    r"专家指出|业内人士认为|有研究指出|相关研究表明|大量研究表明|(?<![\u4e00-\u9fff])研究表明|数据显示"
)

# Percentage-point vs. relative-percentage risk
RATE_METRIC_RE = re.compile(
    r"(?:回收率|产率|品位|准确率|精确率|召回率|通过率|转化率|去除率|脱除率|"
    r"利用率|覆盖率|合格率|占有率|占比|比例|浓度|含量|孔隙率|充填率|效率|收率|命中率|F1值)"
)
NON_RATE_METRIC_RE = re.compile(
    r"(?:电耗|能耗|功率|成本|费用|单耗|球耗|钢耗|瓷耗|磨耗|药剂|处理量|产量|耗时|时间|磨损|电压|电流|负荷)"
)
PCT_DELTA_RE = re.compile(
    r"(?<!相对)(?:提高|提升|增加|增长|上升|降低|下降|减少|高出|低于|增幅|降幅)了?"
    r"\s*(?:约|近|达|为)?\s*\d+(?:\.\d+)?(?:\s*[～~\-–—]\s*\d+(?:\.\d+)?)?\s*%(?!\s*(?:左右)?(?:的)?百分点)"
)

DEGREE_ADVERB_RE = re.compile(r"显著地?|明显地?|大幅度?|极大地?|深远地")

GUARDRAIL_D_PATTERNS = [
    ("翻案腔", re.compile(r"不是[^。；！？\n]{1,22}而是|并非[^。；！？\n]{1,22}而在于|与其说[^。；！？\n]{1,22}不如说|看似[^。；！？\n]{1,16}实则")),
    ("空转冒号", re.compile(r"(?:核心原因|主要原因|原因|优势|特点|不足)如下[：:]|具体体现在以下几个方面[：:]")),
    ("话题壳/零主语评论", re.compile(r"对于[^，。；\n]{1,16}来说|值得注意的是|不可否认的是")),
]

# --- v0.3.0 / v0.3.2 checks (aligned with corpus_stats.py) ---
META_WRITING_RE = re.compile(
    r"务实方向|可落地|落地路径|实用决策支撑|决策支撑|"
    r"不与[\u4e00-\u9fff]{0,10}重复|非重复案例|新增案例|"
    r"基于此[，,]?\s*本文|"
    r"下文(?:将|按|从|围绕|分别|拟)|"
    r"首先[^。！？\n]{2,35}进而[^。！？\n]{2,35}随后[^。！？\n]{2,35}最后|"
    r"(?:^|[。！？；])\s*例如[，,]"
)
META_COLON_LINE_RE = re.compile(
    r"^\s*(?:#{1,6}\s*|[>\-\*]\s*)?(?:摘要|摘\s*要|关键词|关\s*键\s*词|中图分类号|文献标志码|文章编号|"
    r"收稿日期|修回日期|基金项目|作者简介|第一作者|通讯作者|通信作者|引文格式|引用格式|注|说明|"
    r"图\s*\d|表\s*\d|Abstract|Keywords|DOI|E-mail|Tel)(?:\s*[：:]|[\s\u3000]+)",
    re.I,
)
INLINE_FIELD_COLON_RE = re.compile(r"(?:编号|E-mail|Email|Tel|DOI|邮箱|电话)\s*$", re.I)
LIST_COLON_FOLLOW_RE = re.compile(r"^[：:]\s*(?:$|[（(]?[1１一①]|[\-•])")
CJK_SLASH_RE = re.compile(r"(?<![A-Za-z0-9:/\\])([\u4e00-\u9fff]{1,2})/([\u4e00-\u9fff]{1,2})(?![A-Za-z0-9/\\])")
CJK_UNIT_NUMERATORS = ("元", "次", "吨", "件", "人", "个", "只", "台", "克", "毫克", "公斤", "千瓦", "度", "转", "米", "毫米", "升")
CJK_UNIT_DENOMINATORS = ("吨", "天", "日", "年", "月", "时", "小时", "分", "分钟", "秒", "升", "克", "米", "台", "人", "次")

PAREN_PAIR_RE = re.compile(r"[（(]([^（）()]{1,200})[）)]")
BENIGN_PAREN_RE = re.compile(
    r"^\s*(?:"
    r"[A-Za-z0-9_\-\s/·±%≤≥<>.,:+~～=]{1,20}"
    r"|(?:见|详见|如)?\s*(?:表|图|式|第)\s*[\dA-Za-z\-\.a-z]+(?:[、,，和与及]\s*(?:表|图|式)?\s*[\dA-Za-z\-\.]+)?"
    r"|\d{1,2}|[一二三四五六七八九十]{1,2}|[a-zA-Z]"
    r")\s*$"
)
EXPLANATORY_PAREN_RE = re.compile(r"^(?:如|例如|比如|即|包括|含|其中|简称|又称|俗称)")
SENT_PERIOD_SPLIT_RE = re.compile(r"(?<=[。！？\n])")

REF_SECTION_RE = re.compile(r"^\s*(?:#{1,3}\s*)?(?:参\s*考\s*文\s*献|references)\s*[:：]?\s*$", re.I)
SENT_SPLIT_RE = re.compile(r"(?<=[。！？；\n])")
CLAUSE_SPLIT_RE = re.compile(r"[，,；;：:。！？\n|]+")


def find_prose_colons(text: str):
    """Find narrative full-width colons in body prose, excluding captions, notes, headings, and list headers."""
    s = text.strip()
    if not s or "：" not in s or s.startswith("#") or META_COLON_LINE_RE.match(s):
        return []
    hits = []
    for m in re.finditer(r"：", s):
        before_clean = re.sub(r"[*_`>\-\s]", "", s[: m.start()])
        # Skip short label-prefix colons at paragraph/bullet start (e.g. "（1）配比优化：")
        if len(before_clean) <= 10 and not re.search(r"[，。；]", before_clean):
            continue
        # Skip inline metadata field labels (e.g. "E-mail：", "编号：")
        if INLINE_FIELD_COLON_RE.search(s[: m.start()]):
            continue
        # Skip list-introducer colons immediately preceding "(1)" or end-of-line list header
        if LIST_COLON_FOLLOW_RE.match(s[m.start() :]):
            continue
        hits.append((m.start(), m.end()))
    return hits


def find_cjk_slashes(text: str):
    """Find CJK/CJK coordination slashes (e.g. '混合/偏析'), excluding Chinese compound units."""
    hits = []
    for m in CJK_SLASH_RE.finditer(text):
        left, right = m.group(1), m.group(2)
        if left.endswith(CJK_UNIT_NUMERATORS) and right.startswith(CJK_UNIT_DENOMINATORS):
            continue
        hits.append((m.group(0), m.start(), m.end()))
    return hits


def find_heavy_parens(text: str, long_threshold: int = 15):
    """Flag 'compression-pack' sentences: a single substantive parenthesis >15 chars or >=2 substantive parens per sentence."""
    stripped = text.strip()
    if not stripped or META_COLON_LINE_RE.match(stripped):
        return []
    # Skip standalone parenthesized affiliation lines such as "（1. 某重点实验室，...；2. 某学院，...）"
    if (stripped.startswith("（") and stripped.endswith("）") and "（" not in stripped[1:-1]) or (
        stripped.startswith("(") and stripped.endswith(")") and "(" not in stripped[1:-1]
    ):
        return []
    hits = []
    for sent in SENT_PERIOD_SPLIT_RE.split(text):
        s = sent.strip()
        if not s or ("（" not in s and "(" not in s):
            continue
        substantive = []
        for m in PAREN_PAIR_RE.finditer(s):
            inner = m.group(1).strip()
            if not inner or BENIGN_PAREN_RE.match(inner):
                continue
            substantive.append((inner, m.start(), m.end()))
        if not substantive:
            continue
        long_ones = [x for x in substantive if len(x[0]) > long_threshold]
        expl_ones = [x for x in substantive if EXPLANATORY_PAREN_RE.match(x[0])]
        short_expl = [x for x in expl_ones if len(x[0]) <= long_threshold]
        reasons = []
        if long_ones:
            reasons.extend(f"长括号({len(x[0])}字)" for x in long_ones[:2])
        if len(substantive) >= 2:
            reasons.append(f"单句{len(substantive)}对内容括号")
        if short_expl:
            reasons.extend(f"举例/补充括号({len(x[0])}字)" for x in short_expl[:2])
        if reasons:
            hits.append((" + ".join(reasons), s[:90] + ("…" if len(s) > 90 else "")))
    return hits


def find_pct_point_risks(text: str):
    """Flag 'increase/decrease X%' only when the immediate metric in the same clause is a %-based rate/ratio."""
    hits = []
    for clause in CLAUSE_SPLIT_RE.split(text):
        c = clause.strip()
        if not c or "%" not in c:
            continue
        for m in PCT_DELTA_RE.finditer(c):
            prefix = c[: m.start()]
            last_rate = None
            for rm in RATE_METRIC_RE.finditer(prefix):
                last_rate = rm
            if last_rate is None:
                continue
            # If a non-percentage metric (power/cost/energy/wear) appears closer to the delta than the rate metric, skip.
            between = prefix[last_rate.end() :]
            if NON_RATE_METRIC_RE.search(between):
                continue
            hits.append((m.group(0), c))
    return hits


def make_snippet(text: str, start: int, end: int, radius: int = 22) -> str:
    s = max(0, start - radius)
    e = min(len(text), end + radius)
    return text[s:e].replace("\n", " ").strip()


def extract_docx_units(path: Path):
    """Read-only extraction of paragraphs and table cells from .docx, skipping w:instrText."""
    try:
        from docx import Document
    except ImportError:
        raise RuntimeError("python-docx is required to lint .docx files (pip install python-docx)")

    def clean_p_text(p_elem) -> str:
        parts = []
        for elem in p_elem.iter():
            if elem.tag == f"{W_NS}t" and elem.text:
                parts.append(elem.text)
            elif elem.tag == f"{W_NS}tab":
                parts.append("\t")
            elif elem.tag in (f"{W_NS}br", f"{W_NS}cr"):
                parts.append("\n")
        return "".join(parts)

    doc = Document(str(path))
    units = []
    in_refs = False
    refs_skipped = 0
    for idx, para in enumerate(doc.paragraphs, 1):
        txt = clean_p_text(para._p).strip()
        if not txt:
            continue
        if REF_SECTION_RE.match(txt):
            in_refs = True
            continue
        if in_refs:
            refs_skipped += 1
            continue
        units.append({"loc": f"P{idx:03d}", "kind": "body", "text": txt})

    for t_idx, tbl in enumerate(doc.tables, 1):
        for r_idx, row in enumerate(tbl.rows, 1):
            for c_idx, cell in enumerate(row.cells, 1):
                cell_txt = " ".join(clean_p_text(p._p).strip() for p in cell.paragraphs if clean_p_text(p._p).strip())
                if cell_txt:
                    units.append({"loc": f"T{t_idx:02d}-R{r_idx:02d}-C{c_idx:02d}", "kind": "table", "text": cell_txt})

    return units, refs_skipped


def extract_text_units(path: Path):
    """Read-only extraction of lines from .md / .txt, skipping fenced code blocks and reference list."""
    raw = path.read_text(encoding="utf-8", errors="replace")
    units = []
    in_code = False
    in_refs = False
    refs_skipped = 0
    for idx, line in enumerate(raw.splitlines(), 1):
        stripped = line.strip()
        if stripped.startswith("```"):
            in_code = not in_code
            continue
        if in_code or not stripped:
            continue
        if REF_SECTION_RE.match(stripped):
            in_refs = True
            continue
        if in_refs:
            refs_skipped += 1
            continue
        # Skip Markdown table separator lines like |---|---|
        if re.match(r"^\|[:\-\|\s]+\|$", stripped):
            continue
        kind = "table" if (stripped.startswith("|") and stripped.endswith("|")) else "body"
        units.append({"loc": f"L{idx:04d}", "kind": kind, "text": stripped})
    return units, refs_skipped


def extract_profile_hints(profile_path: Path) -> list:
    """Extract concise reference cues from domain-profile.md (read-only)."""
    if not profile_path or not profile_path.is_file():
        return []
    text = profile_path.read_text(encoding="utf-8", errors="replace")
    hints = []
    keywords = ("样本构成", "叙事引用", "句末", "数值变化", "直径", "单位", "百分号", "范围号", "冒号", "斜杠", "亦", "研究论文", "综述")
    for ln in text.splitlines():
        s = ln.strip()
        if not s or s.startswith("#") or s.startswith("---"):
            continue
        if any(k in s for k in keywords) and len(s) <= 180:
            hints.append(s)
            if len(hints) >= 8:
                break
    return hints


def lint_units(units: list, refs_skipped: int, source_name: str, profile_hints: list):
    findings = {
        "arrow_numeric": [],
        "encoding_symbols": [],
        "exclusive_claims": [],
        "buzzwords": [],
        "meta_writing": [],
        "term_exempt_watch": [],
        "vague_citations": [],
        "pct_point_risk": [],
        "unsupported_degree": [],
        "guardrail_d_hints": [],
        "prose_colons": [],
        "cjk_slashes": [],
        "heavy_parens": [],
        "yi_occurrences": [],
        "cjk_spacing_hints": [],
        "narrative_citations": [],
    }
    telemetry = {
        "source": source_name,
        "units_scanned": len(units),
        "refs_skipped": refs_skipped,
        "cjk_chars": 0,
        "cite_total": 0,
        "cite_narrative": 0,
        "diam_symbols": Counter(),
        "unit_spaced": 0,
        "unit_tight": 0,
        "pct_spaced": 0,
        "pct_tight": 0,
        "temp_spaced": 0,
        "temp_tight": 0,
        "range_tilde": 0,
        "range_dash": 0,
        "cjk_num_spaced": 0,
        "cjk_num_tight": 0,
        "cjk_en_spaced": 0,
        "cjk_en_tight": 0,
        "yi_count": 0,
        "yi_per_10k": 0.0,
        "profile_hints": profile_hints,
    }

    for u in units:
        loc = u["loc"]
        kind = u["kind"]
        text = u["text"]
        telemetry["cjk_chars"] += len(CJK_RE.findall(text))

        # 1. Numeric arrows (both body and tables)
        for rx in (ARROW_NUM_RE, ARROW_ASCII_RE):
            for m in rx.finditer(text):
                ctx = make_snippet(text, m.start(), m.end(), 24)
                if CHEM_ARROW_CTX_RE.search(ctx):
                    continue
                findings["arrow_numeric"].append({
                    "loc": loc, "kind": kind, "match": m.group(0), "snippet": ctx,
                })

        # 2. Pseudo super/subscripts, invisible chars, homoglyphs
        bad_chars = []
        for ch in text:
            if ch in PSEUDO_SCRIPT_CHARS:
                bad_chars.append(f"伪上下标 '{ch}' (U+{ord(ch):04X})")
            elif ch in INVIS_CHARS:
                bad_chars.append(f"{INVIS_CHARS[ch]} (U+{ord(ch):04X})")
            elif ch in HOMOGLYPH_CHARS:
                bad_chars.append(f"{HOMOGLYPH_CHARS[ch]} (U+{ord(ch):04X})")
        if bad_chars:
            uniq = list(dict.fromkeys(bad_chars))
            findings["encoding_symbols"].append({
                "loc": loc,
                "kind": kind,
                "match": "、".join(uniq[:5]),
                "snippet": text[:80] + ("…" if len(text) > 80 else ""),
            })

        # Convention telemetry (aligned with corpus_stats.py)
        for sym in ("Φ", "φ", "⌀", "Ø"):
            cnt = text.count(sym)
            if cnt:
                telemetry["diam_symbols"][sym] += cnt
        telemetry["unit_spaced"] += len(UNIT_SPACED_RE.findall(text))
        telemetry["unit_tight"] += len(UNIT_TIGHT_RE.findall(text))
        telemetry["pct_spaced"] += len(PCT_SPACED_RE.findall(text))
        telemetry["pct_tight"] += len(PCT_TIGHT_RE.findall(text))
        telemetry["temp_spaced"] += len(TEMP_SPACED_RE.findall(text))
        telemetry["temp_tight"] += len(TEMP_TIGHT_RE.findall(text))
        telemetry["range_tilde"] += len(RANGE_TILDE_RE.findall(text))
        telemetry["range_dash"] += len(RANGE_DASH_RE.findall(text))
        # CJK <-> digit / ASCII manual spacing (only on Chinese units, skip English captions & metadata headers)
        if not EN_CAPTION_LINE_RE.match(text) and not META_COLON_LINE_RE.match(text) and CJK_RE.search(text):
            sp_body = HEAD_PREFIX_STRIP_RE.sub("", text)
            cns = len(CJK_NUM_SPACED_RE.findall(sp_body))
            cnt = len(CJK_NUM_TIGHT_RE.findall(sp_body))
            ces = len(CJK_EN_SPACED_RE.findall(sp_body))
            cet = len(CJK_EN_TIGHT_RE.findall(sp_body))
            telemetry["cjk_num_spaced"] += cns
            telemetry["cjk_num_tight"] += cnt
            telemetry["cjk_en_spaced"] += ces
            telemetry["cjk_en_tight"] += cet
            if cns + ces > 0 and len(findings["cjk_spacing_hints"]) < 50:
                m_sp = CJK_NUM_SPACED_RE.search(sp_body) or CJK_EN_SPACED_RE.search(sp_body)
                if m_sp:
                    findings["cjk_spacing_hints"].append({
                        "loc": loc,
                        "kind": kind,
                        "match": f"汉字-数字空 {cns} / 汉字-西文空 {ces}",
                        "snippet": make_snippet(sp_body, m_sp.start(), m_sp.end(), 18),
                    })

        # Citation telemetry
        cites_in_u = ANY_CITE_RE.findall(text)
        telemetry["cite_total"] += len(cites_in_u)
        for m in NARRATIVE_CITE_RE.finditer(text):
            telemetry["cite_narrative"] += 1
            findings["narrative_citations"].append({
                "loc": loc, "kind": kind, "match": m.group(0), "snippet": make_snippet(text, m.start(), m.end(), 20),
            })

        # Skip prose-only rhetorical/wording checks inside compact table cells
        if kind == "table":
            # Still check exclusive claims and pct-point risk inside tables
            for m in EXCLUSIVE_RE.finditer(text):
                findings["exclusive_claims"].append({
                    "loc": loc, "kind": kind, "match": m.group(0), "snippet": make_snippet(text, m.start(), m.end()),
                })
            for match_txt, clause_txt in find_pct_point_risks(text):
                findings["pct_point_risk"].append({
                    "loc": loc, "kind": kind, "match": match_txt, "snippet": clause_txt[:70],
                })
            continue

        # 3. Exclusive / priority claims
        for m in EXCLUSIVE_RE.finditer(text):
            findings["exclusive_claims"].append({
                "loc": loc, "kind": kind, "match": m.group(0), "snippet": make_snippet(text, m.start(), m.end()),
            })

        # 4. Buzzwords, meta-writing leaks & domain-exempt term watch
        for m in BUZZWORD_RE.finditer(text):
            findings["buzzwords"].append({
                "loc": loc, "kind": kind, "match": m.group(0), "snippet": make_snippet(text, m.start(), m.end()),
            })
        for m in META_WRITING_RE.finditer(text):
            findings["meta_writing"].append({
                "loc": loc, "kind": kind, "match": m.group(0), "snippet": make_snippet(text, m.start(), m.end()),
            })
        for m in TERM_EXEMPT_WATCH_RE.finditer(text):
            findings["term_exempt_watch"].append({
                "loc": loc, "kind": kind, "match": m.group(0), "snippet": make_snippet(text, m.start(), m.end()),
            })

        # 8. v0.3.0 prose punctuation, dense parentheses, and "亦" frequency
        for s_idx, e_idx in find_prose_colons(text):
            findings["prose_colons"].append({
                "loc": loc, "kind": kind, "match": "：", "snippet": make_snippet(text, s_idx, e_idx, 22),
            })
        for match_txt, s_idx, e_idx in find_cjk_slashes(text):
            findings["cjk_slashes"].append({
                "loc": loc, "kind": kind, "match": match_txt, "snippet": make_snippet(text, s_idx, e_idx, 20),
            })
        for reason, sent_snip in find_heavy_parens(text):
            findings["heavy_parens"].append({
                "loc": loc, "kind": kind, "match": reason, "snippet": sent_snip,
            })
        for m in re.finditer(r"亦", text):
            telemetry["yi_count"] += 1
            findings["yi_occurrences"].append({
                "loc": loc, "kind": kind, "match": "亦", "snippet": make_snippet(text, m.start(), m.end(), 18),
            })

        # Sentence-level checks: vague citation shells, pct-point ambiguity, unsupported degree adverbs
        for sent in SENT_SPLIT_RE.split(text):
            s_strip = sent.strip()
            if not s_strip:
                continue
            has_cite = bool(ANY_CITE_RE.search(s_strip))
            has_digit = bool(re.search(r"\d", s_strip))

            if not has_cite:
                for m in VAGUE_CITE_SHELL_RE.finditer(s_strip):
                    findings["vague_citations"].append({
                        "loc": loc, "kind": kind, "match": m.group(0), "snippet": make_snippet(s_strip, m.start(), m.end(), 26),
                    })

            for match_txt, clause_txt in find_pct_point_risks(s_strip):
                findings["pct_point_risk"].append({
                    "loc": loc, "kind": kind, "match": match_txt, "snippet": clause_txt[:70],
                })

            if not has_digit and not has_cite:
                for m in DEGREE_ADVERB_RE.finditer(s_strip):
                    findings["unsupported_degree"].append({
                        "loc": loc, "kind": kind, "match": m.group(0), "snippet": make_snippet(s_strip, m.start(), m.end(), 24),
                    })

        # 7. Guardrail D-level phrasing hints
        for label, rx in GUARDRAIL_D_PATTERNS:
            for m in rx.finditer(text):
                findings["guardrail_d_hints"].append({
                    "loc": loc, "kind": kind, "match": f"{label}: {m.group(0)}", "snippet": make_snippet(text, m.start(), m.end(), 20),
                })

    telemetry["diam_symbols"] = dict(telemetry["diam_symbols"].most_common())
    per10k = max(telemetry["cjk_chars"] / 10000.0, 0.0001)
    telemetry["yi_per_10k"] = round(telemetry["yi_count"] / per10k, 2) if telemetry["cjk_chars"] else 0.0
    cjk_sp_tot = telemetry["cjk_num_spaced"] + telemetry["cjk_en_spaced"]
    cjk_all_tot = cjk_sp_tot + telemetry["cjk_num_tight"] + telemetry["cjk_en_tight"]
    telemetry["cjk_spacing_flag"] = bool(cjk_sp_tot >= 10 and cjk_all_tot > 0 and (cjk_sp_tot / cjk_all_tot) >= 0.5)
    if not telemetry["cjk_spacing_flag"]:
        findings["cjk_spacing_hints"] = []
    return {"telemetry": telemetry, "findings": findings}


def format_markdown(result: dict, max_items: int = 20) -> str:
    t = result["telemetry"]
    f = result["findings"]

    cite_tot = t["cite_total"]
    cite_narr = t["cite_narrative"]
    cite_narr_pct = (100.0 * cite_narr / cite_tot) if cite_tot else 0.0
    unit_tot = t["unit_spaced"] + t["unit_tight"]
    pct_tot = t["pct_spaced"] + t["pct_tight"]
    temp_tot = t["temp_spaced"] + t["temp_tight"]
    range_tot = t["range_tilde"] + t["range_dash"]
    cjk_num_tot = t["cjk_num_spaced"] + t["cjk_num_tight"]
    cjk_en_tot = t["cjk_en_spaced"] + t["cjk_en_tight"]

    lines = [
        f"# 草稿只读体检报告（`{t['source']}`）",
        "",
        "> 本报告由 `lint_draft.py` 自动生成：**严格只读、不打分、不测“AI 率”、不自动改字**；所有命中项均须结合学科语境与 `guardrails.md` 禁令层由作者裁定。",
        "",
        "## 1. 扫描概览与学科惯例体征",
        "",
        f"- 扫描单元：{t['units_scanned']}（中文字数约 {t['cjk_chars']:,}；已自动跳过参考文献行/段：{t['refs_skipped']}）",
        f"- **引文挂载结构**：正文方括号引文 {cite_tot} 处，其中“作者等[n]+动词”叙事引用 {cite_narr} 处（约 {cite_narr_pct:.1f}%）",
        f"- **直径/希腊符号**：{t['diam_symbols'] if t['diam_symbols'] else '无命中'}",
        f"- **数值与单位空格**：留空 {t['unit_spaced']} vs 紧贴 {t['unit_tight']}"
        + (f"（留空占 {100.0 * t['unit_spaced'] / unit_tot:.1f}%）" if unit_tot else ""),
        f"- **百分号空格**：`10 %` {t['pct_spaced']} vs `10%` {t['pct_tight']}"
        + (f"（紧贴占 {100.0 * t['pct_tight'] / pct_tot:.1f}%）" if pct_tot else ""),
        f"- **摄氏度空格**：`30 ℃` {t['temp_spaced']} vs `30℃` {t['temp_tight']}"
        + (f"（留空占 {100.0 * t['temp_spaced'] / temp_tot:.1f}%）" if temp_tot else ""),
        f"- **数值范围号**：波浪号 `～/~` {t['range_tilde']} vs 横线 `-/–/—` {t['range_dash']}"
        + (f"（波浪号占 {100.0 * t['range_tilde'] / range_tot:.1f}%）" if range_tot else ""),
        f"- **中西文/数字手动空格（C 级体例）**：汉字↔数字 留空 {t['cjk_num_spaced']} vs 紧贴 {t['cjk_num_tight']}"
        + (f"（留空占 {100.0 * t['cjk_num_spaced'] / cjk_num_tot:.1f}%）" if cjk_num_tot else "")
        + f"；汉字↔西文 留空 {t['cjk_en_spaced']} vs 紧贴 {t['cjk_en_tight']}"
        + (f"（留空占 {100.0 * t['cjk_en_spaced'] / cjk_en_tot:.1f}%）" if cjk_en_tot else "")
        + ("（**偏高**：Word 默认开启中西文自动间距，按需用 `paper-docx --fix-cjk-spacing` 清理，勿删单位与千位空格）" if t["cjk_spacing_flag"] else ""),
        f"- **书面词 `亦` 频率**：正文 {t['yi_count']} 处（{t['yi_per_10k']:.2f} / 万字"
        + ("，**偏高，建议核查是否机械重复**）" if t["yi_per_10k"] > 3.0 and t["yi_count"] >= 3 else "）"),
        "",
    ]

    if t["profile_hints"]:
        lines.append("### 对照参考（摘自传入的 `domain-profile.md`）")
        lines.append("")
        for h in t["profile_hints"]:
            lines.append(f"- {h}")
        lines.append("")

    sections = [
        ("arrow_numeric", "2. 数值变化箭头简写（建议核对是否改为中文“由…降至/增至…”）"),
        ("encoding_symbols", "3. 伪上下标、不可见字符与异体符号（定稿进 Word 建议用 paper-docx 修复）"),
        ("exclusive_claims", "4. 排他性与首创性高危断言（二选一：加检索边界或降级为事实陈述）"),
        ("pct_point_risk", "5. 百分点 vs 相对百分比口径预警（核对原文是“百分点”还是“相对 %”）"),
        ("vague_citations", "6. 疑似虚假引用壳（同句未见 `[n]` 引文标注）"),
        ("buzzwords", "7. 非学术营销/口号词（建议替换为朴素学术表述）"),
        ("meta_writing", "8. 疑似元写作/报幕与汇报泄漏词（核查对话约束、报幕体或句首举例口语）"),
        ("heavy_parens", "9. 压缩包与举例补充括号预警（长括号 >15 字、单句 ≥2 对或短举例/补充括号，建议融进正句）"),
        ("cjk_slashes", "10. 汉字并列斜杠 `/`（中文正文并列建议改为顿号或连词）"),
        ("prose_colons", "11. 正文叙述冒号 `：`（观测项：参照 domain-profile.md 实测基线决定改逗号/句号）"),
        ("unsupported_degree", "12. 无同句数值/引文的程度修饰词（确认是否有前文数据或检验支撑）"),
        ("guardrail_d_hints", "13. 护栏 D 级腔调线索（仅供参考，服从学术豁免与学科画像）"),
        ("term_exempt_watch", "14. 术语豁免与跨界观察词（真实学科术语一律放过，排查隐喻/跨界汇报词滥用）"),
        ("narrative_citations", "15. 叙事引用明细（用于自查是否退化为连续人名流水账）"),
    ]
    if t["yi_per_10k"] > 3.0 and t["yi_count"] >= 3:
        sections.append(("yi_occurrences", "16. 高频书面词 `亦` 明细（>3 次/万字，排查机械重复）"))
    if t["cjk_spacing_flag"]:
        sections.append(("cjk_spacing_hints", "17. 中西文/数字间手动“盘古之白”空格（C 级体例观察；保留单位与千位空格）"))

    lines.append("## 汇总计数")
    lines.append("")
    lines.append("| 检查项 | 命中数 |")
    lines.append("|---|---:|")
    for key, title in sections:
        short = title.split(". ", 1)[1].split("（", 1)[0]
        lines.append(f"| {short} | {len(f[key])} |")
    lines.append("")

    for key, title in sections:
        items = f[key]
        if not items:
            continue
        lines.append(f"## {title}（{len(items)} 处）")
        lines.append("")
        for it in items[:max_items]:
            tag = "[表] " if it["kind"] == "table" else ""
            lines.append(f"- `{it['loc']}` {tag}**{it['match']}** — `{it['snippet']}`")
        if len(items) > max_items:
            lines.append(f"- *（其余 {len(items) - max_items} 处已省略，可用 `--max-items` 或 `--json` 查看全部）*")
        lines.append("")

    return "\n".join(lines)


def main():
    ap = argparse.ArgumentParser(description="Read-only deterministic linter for Chinese academic drafts (.md/.txt/.docx).")
    ap.add_argument("draft", help="Path to draft file (.md, .txt, or .docx)")
    ap.add_argument("--profile", default=None, help="Optional path to domain-profile.md for side-by-side reference")
    ap.add_argument("--max-items", type=int, default=20, help="Max items shown per category in Markdown report (default: 20)")
    ap.add_argument("--json", action="store_true", help="Output JSON")
    ap.add_argument("--out", default=None, help="Write report to file")
    args = ap.parse_args()

    p = Path(args.draft)
    if not p.is_file():
        print(f"[lint_draft] File not found: {p}", file=sys.stderr)
        return 1

    ext = p.suffix.lower()
    try:
        if ext == ".docx":
            units, refs_skipped = extract_docx_units(p)
        elif ext in (".md", ".txt", ".markdown"):
            units, refs_skipped = extract_text_units(p)
        else:
            print(f"[lint_draft] Unsupported file type '{ext}'. Supported: .md, .txt, .docx", file=sys.stderr)
            return 1
    except Exception as exc:
        print(f"[lint_draft] Failed to read {p}: {exc}", file=sys.stderr)
        return 1

    profile_hints = extract_profile_hints(Path(args.profile)) if args.profile else []
    result = lint_units(units, refs_skipped, p.name, profile_hints)
    output = json.dumps(result, ensure_ascii=False, indent=2) if args.json else format_markdown(result, args.max_items)
    if args.out:
        Path(args.out).write_text(output, encoding="utf-8")
    try:
        print(output)
    except BrokenPipeError:
        pass
    return 0


if __name__ == "__main__":
    sys.exit(main())
