#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""draftgauge: Batch quantitative convention analyzer for a local PDF corpus.

Scans a folder of domain reference PDFs (excluding scans and user drafts) to
measure empirical discipline conventions:
  1. Numeric-change notation: arrow shorthand (e.g. "420→280") vs Chinese prose
     ("由…降至/增至/提高到…"), with context snippets to distinguish chemical equations.
  2. Citation integration style: parenthetical end-of-clause "[1-3]" vs narrative
     author-subject citations ("某某等[1]指出/发现/表明").
  3. Symbol & unit spacing norms: diameter symbol family (Φ vs φ vs ⌀ vs Ø),
     range punctuation (～ vs -), number-to-unit spacing (e.g. "25 mm" vs "25mm").
  4. Top-level section heading skeletons (e.g. 引言 / 实验方法 / 结果与讨论 / 结论).
  5. Hedging & degree-word baseline density (per 10,000 CJK chars).

Usage:
    python corpus_stats.py /path/to/papers [--exclude-pattern "草稿|draft"] [--markdown] [--out stats.md]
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

CJK_RE = re.compile(r"[\u4e00-\u9fff]")

# 1. Arrow vs prose numeric change
ARROW_NUM_RE = re.compile(r"\d+(?:\.\d+)?\s*[→⟶➔⇒]\s*\d+(?:\.\d+)?")
ARROW_ASCII_RE = re.compile(r"\d+(?:\.\d+)?\s*->\s*\d+(?:\.\d+)?")
PROSE_CHANGE_RE = re.compile(
    r"(?:由|从)\s*\d[^，。；\n]{0,16}?(?:降至|下降到|降低到|减至|增至|提高到|提升至|上升到|延长至|缩短至)"
    r"|(?:降至|下降到|降低到|提升至|提高到)\s*\d"
)

# 2. Citation styles
NARRATIVE_CITE_RE = re.compile(
    r"[\u4e00-\u9fffA-Za-z]{2,12}(?:等|等人)?\s*\[\s*\d+(?:[\s,\-–—]+\d+)*\s*\]\s*"
    r"(?:指出|研究|发现|提出|表明|报道|采用|利用|建立|分析|认为|通过|对)"
)
ANY_CITE_RE = re.compile(r"\[\s*\d+(?:[\s,\-–—]+\d+)*\s*\]")

# 3. Symbols & unit spacing
UNIT_SPACED_RE = re.compile(r"\d\s+(?:mm|cm|m|km|μm|nm|kg|g|mg|t/h|kW|MPa|kPa|Pa|Hz|r/min|min|h|s|mL|L)\b")
UNIT_TIGHT_RE = re.compile(r"\d(?:mm|cm|μm|nm|kg|mg|t/h|kW|MPa|kPa|Hz|r/min|mL)\b")
PCT_SPACED_RE = re.compile(r"\d\s+%")
PCT_TIGHT_RE = re.compile(r"\d%")
TEMP_SPACED_RE = re.compile(r"\d\s+℃")
TEMP_TIGHT_RE = re.compile(r"\d℃")
RANGE_TILDE_RE = re.compile(r"\d+(?:\.\d+)?\s*[～~]\s*\d+(?:\.\d+)?")
RANGE_DASH_RE = re.compile(r"\d+(?:\.\d+)?\s*[—–\-]\s*\d+(?:\.\d+)?")

# 4. Top-level Chinese paper headings
HEADING_H1_RE = re.compile(r"^\s*([1-9])\s+([\u4e00-\u9fff]{2,14})\s*$")

# 5. Hedging & degree words
HEDGES = ["可能", "通常", "一般", "在一定程度上", "初步", "据报道", "推测"]
DEGREE_WORDS = ["显著", "明显", "大幅", "极大", "重要", "关键"]

# 6. Prose punctuation & archaic-adverb baselines (v0.3.0, aligned with lint_draft.py)
REF_SPLIT_RE = re.compile(r"(?m)^\s*(?:参\s*考\s*文\s*献|references)\s*[:：]?\s*$", re.I)
META_COLON_LINE_RE = re.compile(
    r"^\s*(?:摘要|摘\s*要|关键词|关\s*键\s*词|中图分类号|文献标志码|文章编号|收稿日期|修回日期|"
    r"基金项目|作者简介|第一作者|通讯作者|通信作者|引文格式|引用格式|注|说明|图\s*\d|表\s*\d|"
    r"Abstract|Keywords|DOI|E-mail|Tel)(?:\s*[：:]|[\s\u3000]+)",
    re.I,
)
LIST_COLON_FOLLOW_RE = re.compile(r"^[：:]\s*(?:$|[（(]?[1１一①]|[\-•])")
CJK_SLASH_RE = re.compile(r"(?<![A-Za-z0-9:/\\])([\u4e00-\u9fff]{1,2})/([\u4e00-\u9fff]{1,2})(?![A-Za-z0-9/\\])")
CJK_UNIT_NUMERATORS = ("元", "次", "吨", "件", "人", "个", "只", "台", "克", "毫克", "公斤", "千瓦", "度", "转", "米", "毫米", "升")
CJK_UNIT_DENOMINATORS = ("吨", "天", "日", "年", "月", "时", "小时", "分", "分钟", "秒", "升", "克", "米", "台", "人", "次")


def strip_references_tail(text: str) -> str:
    m = REF_SPLIT_RE.search(text)
    return text[: m.start()] if m else text


def count_prose_colons(body_text: str) -> int:
    total = 0
    for ln in body_text.splitlines():
        s = ln.strip()
        if not s or "：" not in s:
            continue
        if META_COLON_LINE_RE.match(s):
            continue
        for m in re.finditer(r"：", s):
            before = s[: m.start()].strip()
            # Skip short field-label colons at line start (e.g. "通讯地址：", "单位：")
            if len(before) <= 6 and not re.search(r"[，。；]", before):
                continue
            # Skip list-introducer colons immediately preceding "(1)" / end-of-line list header
            if LIST_COLON_FOLLOW_RE.match(s[m.start() :]):
                continue
            total += 1
    return total


def count_cjk_slashes(body_text: str) -> int:
    total = 0
    for m in CJK_SLASH_RE.finditer(body_text):
        left, right = m.group(1), m.group(2)
        if left.endswith(CJK_UNIT_NUMERATORS) and right.startswith(CJK_UNIT_DENOMINATORS):
            continue
        total += 1
    return total


def load_pdf_backend():
    try:
        import fitz
        return "pymupdf", fitz
    except ImportError:
        pass
    try:
        import pypdf
        return "pypdf", pypdf
    except ImportError:
        return None, None


def extract_full_text(pdf_path: Path, backend_name: str, backend_mod, max_pages: int):
    if backend_name == "pymupdf":
        with backend_mod.open(str(pdf_path)) as doc:
            pages = len(doc)
            if pages > max_pages:
                return None, pages, "too_long"
            parts = [page.get_text("text") or "" for page in doc]
            return "\n".join(parts), pages, ""
    reader = backend_mod.PdfReader(str(pdf_path))
    pages = len(reader.pages)
    if pages > max_pages:
        return None, pages, "too_long"
    parts = [page.extract_text() or "" for page in reader.pages]
    return "\n".join(parts), pages, ""


def analyze_corpus(pdfs: list, backend_name: str, backend_mod, max_pages: int, min_cjk: int):
    stats = {
        "total_input": len(pdfs),
        "max_pages": max_pages,
        "valid_papers": 0,
        "skipped_scans": 0,
        "skipped_too_long": 0,
        "skipped_non_cn": 0,
        "errors": 0,
        "cjk_min": None,
        "cjk_max": 0,
        "cjk_total": 0,
        "arrow_num_docs": 0,
        "arrow_num_hits": 0,
        "arrow_ascii_hits": 0,
        "arrow_samples": [],
        "prose_change_docs": 0,
        "prose_change_hits": 0,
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
        "h1_headings": Counter(),
        "hedges": Counter(),
        "degree_words": Counter(),
        "prose_colon_docs": 0,
        "prose_colon_hits": 0,
        "cjk_slash_docs": 0,
        "cjk_slash_hits": 0,
        "yi_docs": 0,
        "yi_hits": 0,
    }

    for p in pdfs:
        try:
            text, pages, reason = extract_full_text(p, backend_name, backend_mod, max_pages)
        except Exception:
            stats["errors"] += 1
            continue
        if reason == "too_long":
            stats["skipped_too_long"] += 1
            continue
        if not text or len(text.strip()) < 300 or len(text.strip()) / max(pages, 1) < 80:
            stats["skipped_scans"] += 1
            continue

        cjk_n = len(CJK_RE.findall(text))
        if cjk_n < min_cjk:
            stats["skipped_non_cn"] += 1
            continue

        stats["valid_papers"] += 1
        stats["cjk_total"] += cjk_n
        stats["cjk_min"] = cjk_n if stats["cjk_min"] is None else min(stats["cjk_min"], cjk_n)
        stats["cjk_max"] = max(stats["cjk_max"], cjk_n)

        # 1. Arrows vs prose change
        a_matches = list(ARROW_NUM_RE.finditer(text))
        if a_matches:
            stats["arrow_num_docs"] += 1
            stats["arrow_num_hits"] += len(a_matches)
            for m in a_matches[:2]:
                if len(stats["arrow_samples"]) < 12:
                    snippet = text[max(0, m.start() - 18) : min(len(text), m.end() + 18)].replace("\n", " ")
                    stats["arrow_samples"].append({"file": p.name, "snippet": snippet.strip()})
        stats["arrow_ascii_hits"] += len(ARROW_ASCII_RE.findall(text))

        pc_hits = len(PROSE_CHANGE_RE.findall(text))
        if pc_hits:
            stats["prose_change_docs"] += 1
            stats["prose_change_hits"] += pc_hits

        # 2. Citations
        stats["cite_total"] += len(ANY_CITE_RE.findall(text))
        stats["cite_narrative"] += len(NARRATIVE_CITE_RE.findall(text))

        # 3. Symbols & spacing
        for sym in ("Φ", "φ", "⌀", "Ø"):
            cnt = text.count(sym)
            if cnt:
                stats["diam_symbols"][sym] += cnt
        stats["unit_spaced"] += len(UNIT_SPACED_RE.findall(text))
        stats["unit_tight"] += len(UNIT_TIGHT_RE.findall(text))
        stats["pct_spaced"] += len(PCT_SPACED_RE.findall(text))
        stats["pct_tight"] += len(PCT_TIGHT_RE.findall(text))
        stats["temp_spaced"] += len(TEMP_SPACED_RE.findall(text))
        stats["temp_tight"] += len(TEMP_TIGHT_RE.findall(text))
        stats["range_tilde"] += len(RANGE_TILDE_RE.findall(text))
        stats["range_dash"] += len(RANGE_DASH_RE.findall(text))

        # 4. Top-level headings
        for ln in text.splitlines():
            hm = HEADING_H1_RE.match(ln)
            if hm:
                title = hm.group(2).strip()
                if not re.search(r"[，。；：]", title):
                    stats["h1_headings"][title] += 1

        # 5. Hedges & degree words
        for w in HEDGES:
            stats["hedges"][w] += text.count(w)
        for w in DEGREE_WORDS:
            stats["degree_words"][w] += text.count(w)

        # 6. Prose punctuation & archaic adverb baselines (exclude references tail)
        body_no_refs = strip_references_tail(text)
        pc_colons = count_prose_colons(body_no_refs)
        if pc_colons:
            stats["prose_colon_docs"] += 1
            stats["prose_colon_hits"] += pc_colons
        cs_hits = count_cjk_slashes(body_no_refs)
        if cs_hits:
            stats["cjk_slash_docs"] += 1
            stats["cjk_slash_hits"] += cs_hits
        yi_n = body_no_refs.count("亦")
        if yi_n:
            stats["yi_docs"] += 1
            stats["yi_hits"] += yi_n

    # Convert Counters for serialization
    stats["diam_symbols"] = dict(stats["diam_symbols"].most_common())
    stats["h1_headings"] = dict(stats["h1_headings"].most_common(15))
    stats["hedges"] = dict(stats["hedges"])
    stats["degree_words"] = dict(stats["degree_words"])
    return stats


def format_markdown(root: Path, s: dict) -> str:
    n = max(s["valid_papers"], 1)
    per10k = max(s["cjk_total"] / 10000.0, 0.0001)
    unit_tot = s["unit_spaced"] + s["unit_tight"]
    pct_tot = s["pct_spaced"] + s["pct_tight"]
    temp_tot = s["temp_spaced"] + s["temp_tight"]
    range_tot = s["range_tilde"] + s["range_dash"]
    cite_narr_pct = (100.0 * s["cite_narrative"] / s["cite_total"]) if s["cite_total"] else 0.0

    lines = [
        f"# 学科文献语料统计报告（`{root.name}`）",
        "",
        "## 1. 样本基线",
        "",
        f"- 输入 PDF：{s['total_input']} 篇｜**有效中文论文：{s['valid_papers']} 篇**",
        f"- 跳过统计：纯扫描件 {s['skipped_scans']}｜超长（>{s.get('max_pages', 30)}页/教材学位）{s['skipped_too_long']}｜"
        f"非中文/过短 {s['skipped_non_cn']}｜读取失败 {s['errors']}",
        f"- 有效样本中文字数范围：{s['cjk_min'] or 0:,} – {s['cjk_max']:,} 字（合计 {s['cjk_total']:,} 字，排除扫描件假阴性）",
        "",
        "## 2. 数值变化写法（箭头简写 vs 中文表述）",
        "",
        "| 写法 | 命中篇数 | 占比 | 总次数 |",
        "|---|---:|---:|---:|",
        f"| `数字→数字`（含 `⟶ ➔ ⇒`） | {s['arrow_num_docs']} / {s['valid_papers']} | {100.0 * s['arrow_num_docs'] / n:.1f}% | {s['arrow_num_hits']} |",
        f"| `由…降至/增至/提高到…` 中文表述 | {s['prose_change_docs']} / {s['valid_papers']} | {100.0 * s['prose_change_docs'] / n:.1f}% | {s['prose_change_hits']} |",
        "",
    ]
    if s["arrow_samples"]:
        lines.append("抽样查看 `数字→数字` 上下文（用于核查是化学/流程式还是数值范围简写）：")
        for item in s["arrow_samples"][:8]:
            lines.append(f"- `{item['file']}`：`{item['snippet']}`")
        lines.append("")

    lines.extend([
        "## 3. 引文、符号与空格惯例",
        "",
        f"- **引文挂载**：总方括号引文 {s['cite_total']} 处，其中“作者等[n]+动词”叙事引用 {s['cite_narrative']} 处（约 {cite_narr_pct:.1f}%），其余多为句末括号集中挂载。",
        f"- **直径/希腊符号分布**：{s['diam_symbols'] if s['diam_symbols'] else '无显著命中'}",
        f"- **数值与单位空格**：留空格 {s['unit_spaced']} vs 紧贴 {s['unit_tight']}"
        + (f"（留空占 {100.0 * s['unit_spaced'] / unit_tot:.1f}%）" if unit_tot else ""),
        f"- **百分号空格**：`10 %` {s['pct_spaced']} vs `10%` {s['pct_tight']}"
        + (f"（紧贴占 {100.0 * s['pct_tight'] / pct_tot:.1f}%）" if pct_tot else ""),
        f"- **摄氏度空格**：`30 ℃` {s['temp_spaced']} vs `30℃` {s['temp_tight']}"
        + (f"（留空占 {100.0 * s['temp_spaced'] / temp_tot:.1f}%）" if temp_tot else ""),
        f"- **数值范围号**：波浪号 `～/~` {s['range_tilde']} vs 横线 `-/–/—` {s['range_dash']}"
        + (f"（波浪号占 {100.0 * s['range_tilde'] / range_tot:.1f}%）" if range_tot else ""),
        "",
        "## 4. 高频一级章节名",
        "",
    ])
    if s["h1_headings"]:
        lines.append("、".join(f"`{k}`({v})" for k, v in list(s["h1_headings"].items())[:10]))
    else:
        lines.append("（样本中未匹配到标准数字一级标题）")

    lines.extend([
        "",
        "## 5. 限定词与程度词基线（每万中文字）",
        "",
        f"- **限定词**：" + "｜".join(f"{w} {c / per10k:.2f}" for w, c in s["hedges"].items()),
        f"- **程度词**：" + "｜".join(f"{w} {c / per10k:.2f}" for w, c in s["degree_words"].items()),
        f"- **正文叙述冒号 `：`**（排除摘要/注/分条总起）：命中 {s['prose_colon_docs']} / {s['valid_papers']} 篇，合计 {s['prose_colon_hits']} 处（{s['prose_colon_hits'] / per10k:.2f} / 万字）",
        f"- **汉字并列斜杠 `/`**（排除中文复合单位）：命中 {s['cjk_slash_docs']} / {s['valid_papers']} 篇，合计 {s['cjk_slash_hits']} 处（{s['cjk_slash_hits'] / per10k:.2f} / 万字）",
        f"- **书面词 `亦`**：命中 {s['yi_docs']} / {s['valid_papers']} 篇，合计 {s['yi_hits']} 处（{s['yi_hits'] / per10k:.2f} / 万字）",
        "",
        "> 说明：以上为本地语料的**学科惯例统计**（非人机频率比），用于校准 `domain-profile.md` 中的写法取舍。",
    ])
    return "\n".join(lines)


def main():
    ap = argparse.ArgumentParser(description="Batch quantitative convention analyzer for a local PDF corpus.")
    ap.add_argument("directory", nargs="?", default=None, help="Directory containing domain reference PDFs")
    ap.add_argument("--file-list", default=None, help="Path to a .json (from discover_pdfs.py --json) or newline-separated .txt of PDF paths")
    ap.add_argument("--exclude-pattern", default=None, help="Regex to exclude paths (e.g. your own drafts)")
    ap.add_argument("--max-pages", type=int, default=30, help="Skip PDFs over N pages (default: 30)")
    ap.add_argument("--min-cjk", type=int, default=800, help="Minimum CJK chars to count as a Chinese paper")
    ap.add_argument("--max-files", type=int, default=600, help="Maximum PDF files to process (default: 600)")
    ap.add_argument("--json", action="store_true", help="Output JSON")
    ap.add_argument("--out", default=None, help="Write output report to file")
    args = ap.parse_args()

    if not args.directory and not args.file_list:
        ap.error("Provide either a PDF directory or --file-list")

    backend_name, backend_mod = load_pdf_backend()
    if not backend_name:
        print(
            "[corpus_stats] Neither PyMuPDF (fitz) nor pypdf is installed.\n"
            "Install one via: pip install PyMuPDF   (or pip install pypdf)",
            file=sys.stderr,
        )
        return 1

    excl_re = re.compile(args.exclude_pattern, re.I) if args.exclude_pattern else None
    if args.file_list:
        fl = Path(args.file_list)
        if not fl.exists():
            print(f"[corpus_stats] File list not found: {fl}", file=sys.stderr)
            return 1
        raw_text = fl.read_text(encoding="utf-8")
        if fl.suffix.lower() == ".json":
            obj = json.loads(raw_text)
            raw_paths = obj.get("valid_paths") or [x["path"] for x in obj.get("recommended_sample", [])]
        else:
            raw_paths = [ln.strip() for ln in raw_text.splitlines() if ln.strip() and not ln.strip().startswith("#")]
        pdfs = [Path(x) for x in raw_paths if Path(x).is_file() and not (excl_re and excl_re.search(x))]
        root = Path(fl.stem)
    else:
        root = Path(args.directory)
        if not root.exists():
            print(f"[corpus_stats] Path not found: {root}", file=sys.stderr)
            return 1
        pdfs = [p for p in sorted(root.rglob("*.pdf")) if not (excl_re and excl_re.search(str(p)))]
    if len(pdfs) > args.max_files:
        pdfs = pdfs[: args.max_files]

    stats = analyze_corpus(pdfs, backend_name, backend_mod, args.max_pages, args.min_cjk)
    output = json.dumps(stats, ensure_ascii=False, indent=2) if args.json else format_markdown(root, stats)
    if args.out:
        Path(args.out).write_text(output, encoding="utf-8")
    print(output)
    return 0


if __name__ == "__main__":
    sys.exit(main())
