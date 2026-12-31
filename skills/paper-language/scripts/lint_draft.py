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
 10. Domain lexicon verification & Chinese technical syntax checks (v0.4.0, C-level):
     optional --lexicon (auto-discovered next to --profile, requires >=20 Chinese papers)
     for zero/low-DF calque & coined-compound hints, AI prepositional compression packs,
     causal-spine breaks, bare hyphenated English terms, and P95+ extreme-tail overloaded
     sentences (> max(120, lexicon P95) chars, >=4 commas, no semicolon).

What it deliberately NEVER does (per references/guardrails.md):
  - Never outputs an "AI probability" or pass/fail score.
  - Never checks sentence-length variance, paragraph uniformity, or deletes hedges.
  - Never auto-rewrites text.

Usage:
    python lint_draft.py draft.md [--profile domain-profile.md] [--lexicon domain_lexicon.json] [--json] [--out lint_report.md]
    python lint_draft.py manuscript.docx [--profile domain-profile.md] [--lexicon domain_lexicon.json]
"""
import argparse
import json
import re
import sys
import warnings
from collections import Counter
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except (AttributeError, OSError, ValueError):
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

# --- v0.4.0 domain lexicon verification & Chinese technical syntax checks (C-level) ---
CJK_ONLY_RE = re.compile(r"^[\u4e00-\u9fff]+$")
HEADING_OR_META_LINE_RE = re.compile(
    r"^\s*(?:#{1,6}\s*|\d+(?:\.\d+)*\s+|Fig\.?|Figure|Table|DOI|Abstract|Key\s*words|"
    r"Foundation|Corresponding|（\s*\d+\s*[\.、]|\(\s*\d+\s*[\.、])",
    re.I,
)
CALQUE_WATCH_TERMS = (
    "谷部", "趾部", "肩部", "脚部", "服役", "分异", "产能补偿", "能量赤字",
    "效能衰减", "鲁棒性", "范式", "解耦", "表征维度", "粒度谱", "颗粒床",
)
COMPOUND_NOISE_WORDS = {
    "灰色", "阴影", "感觉", "方面", "问题", "情况", "过程", "结果", "研究", "分析",
    "方法", "试验", "实验", "工作", "文献", "论文", "模型", "系统", "结构", "关系",
    "效果", "条件", "参数", "指标", "数据", "比例", "程度", "水平", "状态", "现象",
    "规律", "特征", "特点", "影响", "变化", "作用", "机制", "机理", "方式", "手段",
    "能力", "效率", "性能", "质量", "数量", "时间", "空间", "方向", "位置", "表面",
    "内部", "外部", "局部", "整体", "常规", "传统", "典型", "工业", "现场", "实际",
    "理论", "数值", "物理", "化学", "机械", "工程", "技术", "工艺", "设备", "材料",
    "产品", "样品", "试样", "颗粒", "分布", "行为", "特性", "范围", "阶段", "周期",
    "大小", "高低", "前后", "左右", "上下", "内外", "不同", "相同", "主要", "次要",
}
BUILTIN_COMPOUND_SLOT_RE = re.compile(r"的([\u4e00-\u9fff]{4})(?:方面|问题|机制|过程|效应|阶段)")

AI_PACK_RE = re.compile(
    r"在以[^，。；\n]{1,18}作[^，。；\n]{1,14}的同时"
    r"|在[^，。；\n]{1,22}基础上[^，。；\n]{1,18}的同时"
    r"|在[^，。；\n]{1,18}的同时[^，。；\n]{0,6}又?进一步(?:实现|完成|发展出|构建)"
    r"|以[^，。；\n]{1,16}为(?:基准|前提|依托)的同时"
)
CAUSAL_START_RE = re.compile(r"^(?:由于|因为)")
CAUSAL_CONN_RE = re.compile(r"因此|所以|故|导致|使得|造成|引发|从而|致使|进而|因而|促使|引起|带来|产生|出现|成为")
CAUSAL_MID_INTRO_RE = re.compile(r"例如|比如|如|且|并|同时|而|但|导致|使得|造成|引发|从而|致使")

BARE_EN_HYPHEN_RE = re.compile(r"(?<![A-Za-z0-9/])([A-Za-z][A-Za-z0-9]*(?:-[A-Za-z][A-Za-z0-9]*)+)(?![A-Za-z0-9\-/])")
ALL_CAPS_CHAIN_RE = re.compile(r"^[A-Z0-9]+(?:-[A-Z0-9]+)+$")
PROPER_PAIR_RE = re.compile(r"^[A-Z][a-z]{2,}-[A-Z][a-z]{2,}$")
BENIGN_HYPHEN_EN = {
    "e-mail", "email", "x-ray", "t-test", "p-value", "f-test", "u-test",
    "co-occurrence", "3d-printed", "non-newtonian", "semi-autogenous",
}
EN_GLOSS_DEF_RE = re.compile(r"[\u4e00-\u9fff][（(]([A-Za-z][A-Za-z0-9\- ]{1,30})[）)]")
CN_TERM_HEAD_RE = re.compile(r"(?:构型|模型|法|机制|指数|模式|状态|结构|效应|公式|曲线|区域|现象)\s*$")


def load_jieba_posseg(mode: str = "auto"):
    """Load optional jieba + posseg quietly; return (tok_name, jieba_mod, pseg_mod)."""
    if mode in ("auto", "jieba"):
        try:
            with warnings.catch_warnings():
                warnings.filterwarnings("ignore", category=UserWarning)
                import jieba
                import jieba.posseg as pseg
                jieba.setLogLevel(60)
            return "jieba", jieba, pseg
        except ImportError:
            if mode == "jieba":
                raise RuntimeError("jieba is not installed. Install via: pip install jieba")
    return "builtin", None, None


def load_lexicon(lexicon_path: Path):
    """Read domain_lexicon.json (strictly read-only)."""
    if not lexicon_path or not lexicon_path.is_file():
        return None
    obj = json.loads(lexicon_path.read_text(encoding="utf-8"))
    if not isinstance(obj, dict):
        raise ValueError("Lexicon JSON root must be an object")
    return obj


def _is_prose_line_for_v040(text: str) -> bool:
    s = text.strip()
    if not s or HEADING_OR_META_LINE_RE.match(s) or META_COLON_LINE_RE.match(s) or EN_CAPTION_LINE_RE.match(s):
        return False
    if (s.startswith("（") and s.endswith("）") and "（" not in s[1:-1]) or (
        s.startswith("(") and s.endswith(")") and "(" not in s[1:-1]
    ):
        return False
    return len(CJK_RE.findall(s)) >= 10


def find_lexicon_zero_df(
    text: str,
    df_lookup: dict,
    zh_n: int,
    jieba_mod=None,
    pseg_mod=None,
) -> list:
    """Detect corpus-unverified calques (DF<=1) and rare-building-block 4-char coined compounds (DF=0)."""
    hits = []
    seen = set()

    # (a) Corpus-verified calque / literal-translation watch (automatically exempted if DF >= 2)
    for cw in CALQUE_WATCH_TERMS:
        pos = text.find(cw)
        if pos != -1:
            df = int(df_lookup.get(cw, 0))
            if df <= 1 and cw not in seen:
                seen.add(cw)
                hits.append((
                    f"{cw} (DF={df}/{zh_n})",
                    make_snippet(text, pos, pos + len(cw), 18),
                ))

    # (b) Rare-building-block 4-char coined compounds (DF == 0)
    if jieba_mod is not None and pseg_mod is not None:
        toks = list(pseg_mod.cut(text))
        for i in range(len(toks) - 1):
            w1, f1 = toks[i].word, toks[i].flag
            w2, f2 = toks[i + 1].word, toks[i + 1].flag
            if not (CJK_ONLY_RE.match(w1) and CJK_ONLY_RE.match(w2)):
                continue
            if len(w1) != 2 or len(w2) != 2:
                continue
            if f1 not in ("n", "vn") or f2 not in ("n", "vn"):
                continue
            if w1 in COMPOUND_NOISE_WORDS or w2 in COMPOUND_NOISE_WORDS:
                continue
            if w2[-1] in ("于", "在", "为", "了", "着", "过", "的", "地", "得", "需", "则", "会"):
                continue
            comp = w1 + w2
            if comp in seen:
                continue
            if (
                int(df_lookup.get(comp, 0)) == 0
                and int(jieba_mod.dt.FREQ.get(comp, 0)) == 0
                and min(int(df_lookup.get(w1, 0)), int(df_lookup.get(w2, 0))) == 0
                and max(int(df_lookup.get(w1, 0)), int(df_lookup.get(w2, 0))) <= 2
            ):
                seen.add(comp)
                pos = text.find(comp)
                hits.append((
                    f"{comp} (DF=0/{zh_n})",
                    make_snippet(text, pos if pos >= 0 else 0, (pos if pos >= 0 else 0) + len(comp), 18),
                ))
    else:
        for m in BUILTIN_COMPOUND_SLOT_RE.finditer(text):
            comp = m.group(1)
            w1, w2 = comp[:2], comp[2:]
            if comp in seen or w1 in COMPOUND_NOISE_WORDS or w2 in COMPOUND_NOISE_WORDS:
                continue
            if (
                int(df_lookup.get(comp, 0)) == 0
                and min(int(df_lookup.get(w1, 0)), int(df_lookup.get(w2, 0))) == 0
                and max(int(df_lookup.get(w1, 0)), int(df_lookup.get(w2, 0))) <= 2
            ):
                seen.add(comp)
                hits.append((
                    f"{comp} (DF=0/{zh_n})",
                    make_snippet(text, m.start(1), m.end(1), 18),
                ))

    return hits


def find_causal_breaks(text: str) -> list:
    """Flag '由于/因为...' sentences missing a causal connector or interrupted by a bare numeric clause."""
    hits = []
    for sent in SENT_SPLIT_RE.split(text):
        s = sent.strip()
        if not s or not CAUSAL_START_RE.match(s):
            continue
        clauses = re.split(r"[，,]", s)
        if len(clauses) < 3:
            continue
        if not CAUSAL_CONN_RE.search(s):
            hits.append(("缺因果连词收口", s[:85] + ("…" if len(s) > 85 else "")))
        elif re.search(r"\d", clauses[1]) and not CAUSAL_MID_INTRO_RE.search(clauses[1]):
            hits.append(("中间插入无引导量化分句", s[:85] + ("…" if len(s) > 85 else "")))
    return hits


def find_bare_en_terms(text: str, defined_en: set) -> list:
    """Flag hyphenated English terms introduced in Chinese prose before any Chinese gloss."""
    gloss_positions = [
        (dm.start(1), dm.group(1).strip().lower())
        for dm in EN_GLOSS_DEF_RE.finditer(text)
    ]
    g_idx = 0
    hits = []
    for m in BARE_EN_HYPHEN_RE.finditer(text):
        pos = m.start()
        while g_idx < len(gloss_positions) and gloss_positions[g_idx][0] <= pos:
            defined_en.add(gloss_positions[g_idx][1])
            g_idx += 1
        term = m.group(1)
        tl = term.lower()
        if tl in defined_en or tl in BENIGN_HYPHEN_EN:
            continue
        if ALL_CAPS_CHAIN_RE.match(term) or PROPER_PAIR_RE.match(term):
            continue
        before_ch = text[pos - 1] if pos > 0 else ""
        after_ch = text[m.end()] if m.end() < len(text) else ""
        if before_ch in "(（" and after_ch in ")）":
            defined_en.add(tl)
            continue
        if CN_TERM_HEAD_RE.search(text[:pos]):
            defined_en.add(tl)
            continue
        hits.append((term, make_snippet(text, pos, m.end(), 18)))
    while g_idx < len(gloss_positions):
        defined_en.add(gloss_positions[g_idx][1])
        g_idx += 1
    return hits


def find_super_long_sentences(text: str, threshold: int) -> list:
    """Flag ONLY extreme-tail overloaded sentences (> threshold chars, >=4 commas, no semicolon)."""
    hits = []
    for sent in SENT_PERIOD_SPLIT_RE.split(text):
        s = sent.strip()
        if not s or len(CJK_RE.findall(s)) < 15:
            continue
        L = len(s)
        cc = s.count("，") + s.count(",")
        has_semi = ("；" in s) or (";" in s)
        if L > threshold and cc >= 4 and not has_semi:
            hits.append((f"{L}字 / {cc}逗（阈值>{threshold}）", s[:85] + ("…" if L > 85 else "")))
    return hits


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


def lint_units(
    units: list,
    refs_skipped: int,
    source_name: str,
    profile_hints: list,
    lexicon: dict = None,
    lexicon_path_name: str = "",
    min_lexicon_papers: int = 20,
    long_sent_chars: int = None,
    tok_name: str = "builtin",
    jieba_mod=None,
    pseg_mod=None,
):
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
        "lexicon_zero_df": [],
        "ai_compression_packs": [],
        "causal_breaks": [],
        "bare_en_terms": [],
        "super_long_sentences": [],
        "narrative_citations": [],
    }
    lex_meta = (lexicon.get("meta") or {}) if isinstance(lexicon, dict) else {}
    lex_zh_n = int(lex_meta.get("zh_paper_count", 0)) if lex_meta else 0
    lex_sent_p95 = int(((lex_meta.get("sentence_length_stats") or {}).get("p95") or 0))
    if not lexicon:
        lex_status = "not_provided"
        df_lookup = {}
    elif lex_zh_n < min_lexicon_papers:
        lex_status = "skipped_too_few_papers"
        df_lookup = {}
    else:
        lex_status = "active"
        df_lookup = {}
        df_lookup.update(lexicon.get("low_df_terms") or {})
        df_lookup.update(lexicon.get("terms_df") or {})

    if long_sent_chars is not None:
        long_sent_threshold = int(long_sent_chars)
    elif lex_sent_p95 > 0:
        long_sent_threshold = max(120, lex_sent_p95)
    else:
        long_sent_threshold = 120

    defined_en = set()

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
        "lexicon_path": lexicon_path_name,
        "lexicon_zh_papers": lex_zh_n,
        "lexicon_status": lex_status,
        "lexicon_tokenizer": tok_name,
        "long_sent_threshold": long_sent_threshold,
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

        # 9. v0.4.0 domain lexicon verification & Chinese technical syntax checks (body prose only)
        if _is_prose_line_for_v040(text):
            if lex_status == "active":
                for match_txt, snip in find_lexicon_zero_df(text, df_lookup, lex_zh_n, jieba_mod, pseg_mod):
                    findings["lexicon_zero_df"].append({
                        "loc": loc, "kind": kind, "match": match_txt, "snippet": snip,
                    })
            for m in AI_PACK_RE.finditer(text):
                findings["ai_compression_packs"].append({
                    "loc": loc, "kind": kind, "match": m.group(0), "snippet": make_snippet(text, m.start(), m.end(), 18),
                })
            for reason, snip in find_causal_breaks(text):
                findings["causal_breaks"].append({
                    "loc": loc, "kind": kind, "match": reason, "snippet": snip,
                })
            for term, snip in find_bare_en_terms(text, defined_en):
                findings["bare_en_terms"].append({
                    "loc": loc, "kind": kind, "match": term, "snippet": snip,
                })
            for reason, snip in find_super_long_sentences(text, long_sent_threshold):
                findings["super_long_sentences"].append({
                    "loc": loc, "kind": kind, "match": reason, "snippet": snip,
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
        f"- **领域词表验词（C 级）**：状态 `{t['lexicon_status']}`"
        + (f"（`{t['lexicon_path']}`，中文语料 {t['lexicon_zh_papers']} 篇，分词 `{t['lexicon_tokenizer']}`）" if t["lexicon_path"] else "")
        + f"｜极端超长句阈值：**>{t['long_sent_threshold']} 字且 ≥4 逗号无分号**（仅查 P95+ 逻辑过载，不调节奏）",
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
        ("lexicon_zero_df", "15. 语料零/极低频疑似直译或生造词（C 级提示：需核对本领域惯用表达）"),
        ("ai_compression_packs", "16. AI 介词压缩包句式（C 级提示：拆开时间/基准嵌套）"),
        ("causal_breaks", "17. 因果主干断裂预警（C 级提示：“由于/因为”缺收口或中插裸数字分句）"),
        ("bare_en_terms", "18. 裸放连字符英文术语（C 级提示：首次出现建议写“中文意译（英文原名）”）"),
        ("super_long_sentences", f"19. P95+ 极端过载长句（C 级提示：>{t['long_sent_threshold']} 字且 ≥4 逗号无分号）"),
        ("narrative_citations", "20. 叙事引用明细（用于自查是否退化为连续人名流水账）"),
    ]
    if t["yi_per_10k"] > 3.0 and t["yi_count"] >= 3:
        sections.append(("yi_occurrences", "21. 高频书面词 `亦` 明细（>3 次/万字，排查机械重复）"))
    if t["cjk_spacing_flag"]:
        sections.append(("cjk_spacing_hints", "22. 中西文/数字间手动“盘古之白”空格（C 级体例观察；保留单位与千位空格）"))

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
    ap = argparse.ArgumentParser(
        description="Read-only deterministic linter for Chinese academic drafts (.md/.txt/.docx).",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "Examples:\n"
            "  python scripts/lint_draft.py draft.md --profile domain-profile.md --out lint_report.md\n"
            "  python scripts/lint_draft.py manuscript.docx --lexicon domain_lexicon.json --json"
        ),
    )
    ap.add_argument("draft", help="Path to draft file (.md, .txt, or .docx)")
    ap.add_argument("--profile", default=None, help="Optional path to domain-profile.md for side-by-side reference")
    ap.add_argument("--lexicon", default=None, help="Optional path to domain_lexicon.json (auto-discovered next to --profile if present)")
    ap.add_argument("--min-lexicon-papers", type=int, default=20, help="Min Chinese papers in lexicon to enable zero/low-DF checks (default: 20)")
    ap.add_argument("--long-sent-chars", type=int, default=None, help="Override extreme-tail long-sentence threshold (default: max(120, lexicon P95))")
    ap.add_argument("--tokenizer", choices=["auto", "jieba", "builtin"], default="auto", help="Tokenizer for compound OOV checks (default: auto)")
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
    lex_path = Path(args.lexicon) if args.lexicon else None
    if lex_path is None and args.profile:
        candidate = Path(args.profile).parent / "domain_lexicon.json"
        if candidate.is_file():
            lex_path = candidate
    lexicon = None
    lex_name = ""
    if lex_path is not None:
        if not lex_path.is_file():
            print(f"[lint_draft] Lexicon file not found: {lex_path}", file=sys.stderr)
            return 1
        try:
            lexicon = load_lexicon(lex_path)
            lex_name = lex_path.name
        except Exception as exc:
            print(f"[lint_draft] Failed to read lexicon {lex_path}: {exc}", file=sys.stderr)
            return 1

    try:
        tok_name, jieba_mod, pseg_mod = load_jieba_posseg(args.tokenizer)
    except RuntimeError as exc:
        print(f"[lint_draft] {exc}", file=sys.stderr)
        return 1

    result = lint_units(
        units,
        refs_skipped,
        p.name,
        profile_hints,
        lexicon=lexicon,
        lexicon_path_name=lex_name,
        min_lexicon_papers=args.min_lexicon_papers,
        long_sent_chars=args.long_sent_chars,
        tok_name=tok_name,
        jieba_mod=jieba_mod,
        pseg_mod=pseg_mod,
    )
    output = json.dumps(result, ensure_ascii=False, indent=2) if args.json else format_markdown(result, args.max_items)
    if args.out:
        try:
            out_path = Path(args.out)
            out_path.parent.mkdir(parents=True, exist_ok=True)
            out_path.write_text(output, encoding="utf-8")
        except OSError as exc:
            print(f"[lint_draft] Failed to write output file {args.out}: {exc}", file=sys.stderr)
            return 1
    try:
        print(output)
    except BrokenPipeError:
        pass
    return 0


if __name__ == "__main__":
    sys.exit(main())
