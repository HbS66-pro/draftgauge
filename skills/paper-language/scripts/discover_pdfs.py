#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""draftgauge: Multi-source local PDF discovery & cross-author sampling helper.

Read-only tool to help users locate local reference PDFs (whether stored in
plain folders, Zotero, EndNote, NoteExpress, CNKI E-Study, or Mendeley),
filter out scanned/non-paper/self-draft PDFs, and select a diverse cross-author
subset (recommended 8-12 papers, minimum 6 distinct first authors) for close
style-profile reading.

Usage:
    # Step 1: Auto-discover local PDF folders & reference managers (read-only)
    python discover_pdfs.py --auto

    # Step 2: Inspect a PDF folder and propose a cross-author reading sample
    python discover_pdfs.py /path/to/papers --select 10 --exclude-pattern "草稿|draft|初稿"
    python discover_pdfs.py /path/to/papers --json --out candidates.json
"""
import argparse
import json
import os
import re
import shutil
import sqlite3
import sys
import tempfile
from collections import Counter, defaultdict
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except (AttributeError, OSError, ValueError):
    pass

SKIP_DIRS = {
    ".git", ".hg", ".svn", "node_modules", "__pycache__", ".venv", "venv",
    ".pytest_cache", "dist", "build", "$RECYCLE.BIN", "System Volume Information",
}
DEFAULT_DRAFT_RE = re.compile(
    r"(草稿|初稿|修改稿|定稿|论文稿|我的论文|待改|返修|审稿意见|draft|manuscript|v\d+\.\d+)",
    re.I,
)
CJK_RE = re.compile(r"[\u4e00-\u9fff]")
# Common Chinese paper author line right after title: e.g. "张三1，李四2" or "张三, 李四"
CN_AUTHOR_LINE_RE = re.compile(
    r"^([\u4e00-\u9fff]{2,4}(?:\s*[\d\*＊¹²³]*)?(?:[\s,，、；;]+[\u4e00-\u9fff]{2,4}(?:\s*[\d\*＊¹²³]*)?){0,8})$"
)
AFFIL_RE = re.compile(r"(大学|学院|研究所|研究院|实验室|公司|集团|中心|医院)")
AFFIL_NOISE_RE = re.compile(r"^(?:基金项目|资助|收稿|通信作者|出版确认|中图分类|网络首发)|电子杂志社|光盘版|中国学术期刊")
NON_AUTHOR_WORDS = re.compile(
    r"(摘要|关键词|引言|综述|研究|进展|学报|期刊|杂志|基金|收稿|矿山|金属|科学|技术|工程|工艺|"
    r"材料|冶金|化工|机械|大学|学院|评论|导报|文摘|专论|试验|实验|分析|模型|方法|报告|理论|"
    r"应用|发展|现状|特征|机理|系统|中国|世界|现代|新型|基于|关于|浅谈|探讨|目录|前言|结论|"
    r"分类号|文献标识|中图分类|出版确认|网络首发)|[机器仪法学论述度率量性体场区层板]$"
)


def load_pdf_backend():
    try:
        import fitz  # PyMuPDF
        return "pymupdf", fitz
    except ImportError:
        pass
    try:
        import pypdf
        return "pypdf", pypdf
    except ImportError:
        return None, None


def inspect_pdf_quick(pdf_path: Path, backend_name: str, backend_mod):
    """Extract page count, text-layer stats, title, first author, and affiliation hint."""
    info = {
        "path": str(pdf_path),
        "name": pdf_path.name,
        "size_kb": round(pdf_path.stat().st_size / 1024.0, 1),
        "pages": 0,
        "chars": 0,
        "cjk_chars": 0,
        "title": "",
        "first_author": "",
        "affiliation_hint": "",
        "is_scan": False,
        "error": "",
    }
    try:
        first_page_text = ""
        meta_author = ""
        meta_title = ""
        total_chars = 0
        total_cjk = 0
        pages = 0

        if backend_name == "pymupdf":
            with backend_mod.open(str(pdf_path)) as doc:
                pages = len(doc)
                meta = doc.metadata or {}
                meta_author = (meta.get("author") or "").strip()
                meta_title = (meta.get("title") or "").strip()
                # Sample up to first 6 pages for speed, enough to detect scans & language
                sample_n = min(pages, 6)
                for idx in range(sample_n):
                    txt = doc[idx].get_text("text") or ""
                    if idx == 0:
                        first_page_text = txt
                    total_chars += len(txt.strip())
                    total_cjk += len(CJK_RE.findall(txt))
                if pages > sample_n and sample_n > 0:
                    scale = pages / float(sample_n)
                    total_chars = int(total_chars * scale)
                    total_cjk = int(total_cjk * scale)
        else:
            reader = backend_mod.PdfReader(str(pdf_path))
            pages = len(reader.pages)
            meta = reader.metadata or {}
            meta_author = str(meta.get("/Author") or "").strip()
            meta_title = str(meta.get("/Title") or "").strip()
            sample_n = min(pages, 6)
            for idx in range(sample_n):
                txt = reader.pages[idx].extract_text() or ""
                if idx == 0:
                    first_page_text = txt
                total_chars += len(txt.strip())
                total_cjk += len(CJK_RE.findall(txt))
            if pages > sample_n and sample_n > 0:
                scale = pages / float(sample_n)
                total_chars = int(total_chars * scale)
                total_cjk = int(total_cjk * scale)

        info["pages"] = pages
        info["chars"] = total_chars
        info["cjk_chars"] = total_cjk
        avg_per_page = total_chars / max(pages, 1)
        info["is_scan"] = total_chars < 300 or avg_per_page < 80

        # Infer title / first author / affiliation from CNKI filename, page 1 lines, and metadata
        lines = [ln.strip() for ln in first_page_text.splitlines() if ln.strip()][:35]
        first_author = ""
        affil = ""

        # High-confidence filename patterns:
        #   1) CNKI / Wanfang suffix: "<title>_<author>.pdf"
        #   2) Zotero standard rename: "<author> [等] - <year> - <title>.pdf"
        stem = pdf_path.stem
        m_cnki = re.search(r"_([\u4e00-\u9fff]{2,4})(?:\s*\(\d+\))?$", stem)
        m_zot = re.match(r"^([\u4e00-\u9fff]{2,4})(?:\s*等)?\s*-\s*(?:19|20)\d{2}\s*-", stem)
        if m_cnki and not NON_AUTHOR_WORDS.search(m_cnki.group(1)):
            first_author = m_cnki.group(1)
        elif m_zot and not NON_AUTHOR_WORDS.search(m_zot.group(1)):
            first_author = m_zot.group(1)

        for ln in lines[:25]:
            if not first_author:
                m = CN_AUTHOR_LINE_RE.match(ln)
                if m and not NON_AUTHOR_WORDS.search(ln):
                    raw_first = re.split(r"[\s,，、；;]+", ln)[0]
                    raw_first = re.sub(r"[\d\*＊¹²³]+$", "", raw_first)
                    if 2 <= len(raw_first) <= 4 and not NON_AUTHOR_WORDS.search(raw_first):
                        first_author = raw_first
            if not affil and AFFIL_RE.search(ln) and not AFFIL_NOISE_RE.search(ln) and len(ln) <= 80:
                affil = re.sub(r"^[\(\（\d\.．\s]+", "", ln)[:40]

        if not first_author and meta_author:
            cand = re.split(r"[,，;；、&]+", meta_author)[0].strip()
            if (
                cand
                and cand.lower() not in ("unknown", "administrator", "admin", "user", "cnki", "wanfang", "elsevier", "springer")
                and not NON_AUTHOR_WORDS.search(cand)
            ):
                first_author = cand[:24]

        # Fallback: author name near year in filename like "张三_2023_..." or "2023_张三_..."
        if not first_author:
            m = re.search(r"(?:^|[_\-\s])([\u4e00-\u9fff]{2,3})(?:等)?(?:[_\-\s]|20\d{2}|19\d{2})", stem)
            if m and not NON_AUTHOR_WORDS.search(m.group(1)):
                first_author = m.group(1)

        info["first_author"] = first_author or "(未识别)"
        info["affiliation_hint"] = affil
        info["title"] = meta_title[:60] if meta_title else (lines[0][:60] if lines else pdf_path.stem[:60])
    except Exception as e:
        info["error"] = str(e)[:120]
    return info


def probe_zotero(zotero_dir: Path):
    """Read-only probe of Zotero collections & PDF count via temporary sqlite copy."""
    res = {"manager": "Zotero", "path": str(zotero_dir), "pdf_count": 0, "collections": []}
    storage = zotero_dir / "storage"
    if storage.is_dir():
        res["pdf_count"] = sum(1 for _ in storage.rglob("*.pdf"))
    db = zotero_dir / "zotero.sqlite"
    if db.is_file():
        tmp_dir = Path(tempfile.mkdtemp(prefix="dg_zot_"))
        tmp_db = tmp_dir / "zotero.sqlite"
        try:
            shutil.copy2(db, tmp_db)
            conn = sqlite3.connect(f"file:{tmp_db}?mode=ro", uri=True)
            cur = conn.cursor()
            cur.execute(
                """
                SELECT c.collectionName, COUNT(DISTINCT ia.itemID) AS pdfs
                FROM collections c
                LEFT JOIN collectionItems ci ON c.collectionID = ci.collectionID
                LEFT JOIN itemAttachments ia
                  ON (ci.itemID = ia.parentItemID OR ci.itemID = ia.itemID)
                 AND ia.contentType = 'application/pdf'
                GROUP BY c.collectionID, c.collectionName
                HAVING pdfs > 0
                ORDER BY pdfs DESC
                LIMIT 20
                """
            )
            res["collections"] = [{"name": row[0], "pdf_count": row[1]} for row in cur.fetchall()]
            conn.close()
        except Exception as e:
            res["note"] = f"sqlite 只读探测跳过: {str(e)[:80]}"
        finally:
            shutil.rmtree(tmp_dir, ignore_errors=True)
    return res


def count_pdfs_bounded(root: Path, max_depth: int = 4, max_hits: int = 5000):
    """Count PDFs per directory without descending into system/code directories."""
    by_dir = Counter()
    total = 0
    root_depth = len(root.parts)
    for dirpath, dirnames, filenames in os.walk(root):
        p = Path(dirpath)
        depth = len(p.parts) - root_depth
        dirnames[:] = [d for d in dirnames if d not in SKIP_DIRS and not d.startswith(".")]
        if depth >= max_depth:
            dirnames[:] = []
        pdfs = [f for f in filenames if f.lower().endswith(".pdf")]
        if pdfs:
            by_dir[str(p)] += len(pdfs)
            total += len(pdfs)
            if total >= max_hits:
                break
    return total, by_dir


def auto_discover(cwd: Path):
    """Discover local PDF clusters in CWD, common reference managers, and Downloads/Desktop."""
    home = Path.home()
    docs = home / "Documents"
    found = {"workspace": [], "managers": [], "common_dirs": []}

    # 1. Workspace
    ws_total, ws_dirs = count_pdfs_bounded(cwd, max_depth=4)
    if ws_total:
        found["workspace"] = [
            {"dir": d, "pdf_count": n} for d, n in ws_dirs.most_common(15)
        ]

    # 2. Common reference managers (read-only)
    zot_candidates = [home / "Zotero", docs / "Zotero"]
    for zc in zot_candidates:
        if (zc / "storage").is_dir() or (zc / "zotero.sqlite").is_file():
            found["managers"].append(probe_zotero(zc))

    # EndNote: *.Data/PDF inside Documents
    if docs.is_dir():
        for item in docs.iterdir():
            if item.is_dir() and item.name.endswith(".Data"):
                epdf = item / "PDF"
                if epdf.is_dir():
                    cnt, _ = count_pdfs_bounded(epdf, max_depth=3)
                    if cnt:
                        found["managers"].append({"manager": "EndNote", "path": str(epdf), "pdf_count": cnt})

    # NoteExpress / CNKI E-Study / Mendeley common default folders
    other_managers = [
        ("NoteExpress", [docs / "NoteExpress", home / "NoteExpress"]),
        ("CNKI E-Study / 知网研学", [docs / "E-Study", docs / "CNKI", docs / "CAJViewer", docs / "知网研学"]),
        ("Mendeley", [docs / "Mendeley Desktop", home / "Mendeley Desktop"]),
    ]
    for mgr_name, paths in other_managers:
        for mp in paths:
            if mp.is_dir():
                cnt, _ = count_pdfs_bounded(mp, max_depth=4)
                if cnt:
                    found["managers"].append({"manager": mgr_name, "path": str(mp), "pdf_count": cnt})

    # 3. Downloads & Desktop (only clusters with >= 3 PDFs)
    for cname in ("Downloads", "Desktop"):
        cp = home / cname
        if cp.is_dir():
            _, cdirs = count_pdfs_bounded(cp, max_depth=2)
            for d, n in cdirs.most_common(8):
                if n >= 3:
                    found["common_dirs"].append({"dir": d, "pdf_count": n})

    return found


def select_diverse_sample(valid_papers: list, target_n: int):
    """Select up to target_n papers maximizing distinct first authors & affiliations."""
    # Prefer Chinese papers with substantial text and recognized author
    ranked = sorted(
        valid_papers,
        key=lambda x: (
            0 if x["first_author"] != "(未识别)" else 1,
            0 if x["cjk_chars"] >= 1500 else 1,
            -min(x["cjk_chars"], 12000),  # avoid giant books beating standard papers
        ),
    )
    selected = []
    seen_authors = set()
    seen_affils = Counter()

    # Pass 1: strictly distinct first authors + prefer distinct affiliations
    for p in ranked:
        if len(selected) >= target_n:
            break
        au = p["first_author"]
        af = p["affiliation_hint"]
        if au != "(未识别)" and au in seen_authors:
            continue
        if af and seen_affils[af] >= 2:
            continue
        selected.append(p)
        if au != "(未识别)":
            seen_authors.add(au)
        if af:
            seen_affils[af] += 1

    # Pass 2: relax affiliation limit if still below target_n, keeping distinct authors
    if len(selected) < target_n:
        sel_paths = {x["path"] for x in selected}
        for p in ranked:
            if len(selected) >= target_n:
                break
            if p["path"] in sel_paths:
                continue
            au = p["first_author"]
            if au != "(未识别)" and au in seen_authors:
                continue
            selected.append(p)
            sel_paths.add(p["path"])
            if au != "(未识别)":
                seen_authors.add(au)

    distinct_authors = len({x["first_author"] for x in selected if x["first_author"] != "(未识别)"})
    return selected, distinct_authors


def resolve_zotero_collection_pdfs(zotero_dir: Path, collection_name: str):
    """Read-only lookup of all PDF file paths inside a named Zotero collection."""
    db = zotero_dir / "zotero.sqlite"
    storage = zotero_dir / "storage"
    if not db.is_file():
        return []
    tmp_dir = Path(tempfile.mkdtemp(prefix="dg_zot_"))
    tmp_db = tmp_dir / "zotero.sqlite"
    paths = []
    try:
        shutil.copy2(db, tmp_db)
        conn = sqlite3.connect(f"file:{tmp_db}?mode=ro", uri=True)
        try:
            cur = conn.cursor()
            cur.execute(
                """
                SELECT DISTINCT i_att.key, ia.path
                FROM collections c
                JOIN collectionItems ci ON c.collectionID = ci.collectionID
                JOIN itemAttachments ia
                  ON (ci.itemID = ia.parentItemID OR ci.itemID = ia.itemID)
                 AND ia.contentType = 'application/pdf'
                JOIN items i_att ON i_att.itemID = ia.itemID
                WHERE c.collectionName = ?
                """,
                (collection_name,),
            )
            for key, raw_path in cur.fetchall():
                if not raw_path:
                    continue
                if raw_path.startswith("storage:"):
                    fname = raw_path[len("storage:") :]
                    cand = storage / key / fname
                    if cand.is_file():
                        paths.append(cand)
                else:
                    cand = Path(raw_path)
                    if cand.is_file():
                        paths.append(cand)
        finally:
            conn.close()
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)
    return sorted(set(paths))


def _write_out_file(out_arg: str, text: str, label: str) -> bool:
    try:
        out_path = Path(out_arg)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(text, encoding="utf-8")
        return True
    except OSError as exc:
        print(f"[{label}] Failed to write output file {out_arg}: {exc}", file=sys.stderr)
        return False


def main():
    ap = argparse.ArgumentParser(
        description="Discover local reference PDFs and propose a cross-author sample.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "Examples:\n"
            "  python scripts/discover_pdfs.py --auto\n"
            "  python scripts/discover_pdfs.py ./papers --select 10 --exclude-pattern \"草稿|draft\"\n"
            "  python scripts/discover_pdfs.py ./papers --json --out candidates.json"
        ),
    )
    ap.add_argument("directory", nargs="?", default=None, help="Directory of reference PDFs to inspect")
    ap.add_argument("--auto", action="store_true", help="Auto-discover PDF folders & reference managers")
    ap.add_argument("--zotero-collection", default=None, help="Read-only inspect a named Zotero collection")
    ap.add_argument("--zotero-dir", default=None, help="Custom Zotero data dir (default: ~/Zotero)")
    ap.add_argument("--select", type=int, default=10, help="Target sample size for close reading (default: 10)")
    ap.add_argument("--min-pages", type=int, default=2, help="Skip PDFs shorter than N pages (default: 2)")
    ap.add_argument("--max-pages", type=int, default=30, help="Skip PDFs longer than N pages (theses/books; default: 30)")
    ap.add_argument("--min-cjk", type=int, default=800, help="Minimum Chinese characters for Chinese paper sampling")
    ap.add_argument("--exclude-pattern", default=None, help="Regex to exclude filenames/paths (e.g. your own drafts)")
    ap.add_argument("--max-scan", type=int, default=300, help="Cap PDF inspection count in very large folders")
    ap.add_argument("--json", action="store_true", help="Output JSON")
    ap.add_argument("--out", default=None, help="Write report to file")
    args = ap.parse_args()

    if args.auto or (not args.directory and not args.zotero_collection):
        res = auto_discover(Path.cwd())
        if args.json:
            text = json.dumps(res, ensure_ascii=False, indent=2)
        else:
            lines = ["== draftgauge 本地 PDF 自动探测（只读）=="]
            lines.append("\n[1] 当前工作区：")
            if res["workspace"]:
                for item in res["workspace"]:
                    lines.append(f"  - {item['pdf_count']:>4} 篇  {item['dir']}")
            else:
                lines.append("  （当前目录及 4 层子目录内未发现 PDF）")

            lines.append("\n[2] 常见文献管理器本地库：")
            if res["managers"]:
                for m in res["managers"]:
                    lines.append(f"  - {m['manager']}: 共 {m['pdf_count']} 篇  ({m['path']})")
                    for col in m.get("collections", [])[:10]:
                        lines.append(f"      收藏夹「{col['name']}」: {col['pdf_count']} 篇")
            else:
                lines.append("  （未在默认位置检测到 Zotero / EndNote / NoteExpress / 知网研学 / Mendeley）")

            lines.append("\n[3] 下载/桌面 PDF 聚簇（>=3 篇）：")
            if res["common_dirs"]:
                for item in res["common_dirs"]:
                    lines.append(f"  - {item['pdf_count']:>4} 篇  {item['dir']}")
            else:
                lines.append("  （未发现）")

            lines.append(
                "\n[下一步引导]\n"
                "  1. 如果上面已有目标文献目录，运行：python discover_pdfs.py <目录路径> --select 10\n"
                "  2. 如果你用 NoteExpress / 知网研学 / EndNote 等且存放在自定义盘符：\n"
                "     直接把对应文献目录路径传给本脚本，或在管理器里把同方向 10+ 篇不同作者的 PDF 导出到一个本地文件夹。\n"
                "  3. 注意：若目录里混有你自己的旧稿 PDF，请加 --exclude-pattern \"草稿|初稿\" 排除。"
            )
            text = "\n".join(lines)
        if args.out and not _write_out_file(args.out, text, "discover_pdfs"):
            return 1
        print(text)
        return 0

    if args.zotero_collection:
        zdir = Path(args.zotero_dir) if args.zotero_dir else (Path.home() / "Zotero")
        try:
            all_pdfs = resolve_zotero_collection_pdfs(zdir, args.zotero_collection)
        except (sqlite3.Error, OSError) as exc:
            print(f"[discover_pdfs] Failed to read Zotero database under {zdir}: {exc}", file=sys.stderr)
            return 1
        if not all_pdfs:
            print(f"[discover_pdfs] No PDFs found in Zotero collection {args.zotero_collection!r} under {zdir}", file=sys.stderr)
            return 1
        root = Path(f"Zotero:{args.zotero_collection}")
    else:
        root = Path(args.directory)
        if not root.exists():
            print(f"[discover_pdfs] Path not found: {root}", file=sys.stderr)
            return 1
        if not root.is_dir():
            print(f"[discover_pdfs] Path is not a directory: {root}", file=sys.stderr)
            return 1
        all_pdfs = sorted(root.rglob("*.pdf"))

    backend_name, backend_mod = load_pdf_backend()
    if not backend_name:
        print(
            "[discover_pdfs] Neither PyMuPDF (fitz) nor pypdf is installed.\n"
            "Install one via: pip install PyMuPDF   (or pip install pypdf)",
            file=sys.stderr,
        )
        return 1

    try:
        excl_re = re.compile(args.exclude_pattern, re.I) if args.exclude_pattern else None
    except re.error as exc:
        print(f"[discover_pdfs] Invalid --exclude-pattern regex {args.exclude_pattern!r}: {exc}", file=sys.stderr)
        return 1
    total_found = len(all_pdfs)
    if total_found > args.max_scan:
        all_pdfs = all_pdfs[: args.max_scan]

    valid, scans, too_short, too_long, draft_suspects, excluded, errors = [], [], [], [], [], [], []
    for p in all_pdfs:
        if excl_re and excl_re.search(str(p)):
            excluded.append(str(p))
            continue
        if DEFAULT_DRAFT_RE.search(p.name):
            draft_suspects.append(str(p))
        info = inspect_pdf_quick(p, backend_name, backend_mod)
        if info["error"]:
            errors.append(info)
        elif info["is_scan"]:
            scans.append(info)
        elif info["pages"] < args.min_pages:
            too_short.append(info)
        elif info["pages"] > args.max_pages:
            too_long.append(info)
        elif info["cjk_chars"] >= args.min_cjk:
            valid.append(info)

    sample, distinct_authors = select_diverse_sample(valid, args.select)
    payload = {
        "directory": str(root),
        "backend": backend_name,
        "total_pdfs_found": total_found,
        "inspected": len(all_pdfs),
        "excluded_by_pattern": len(excluded),
        "valid_cn_papers": len(valid),
        "skipped_scans": len(scans),
        "skipped_too_short": len(too_short),
        "skipped_too_long": len(too_long),
        "errors": len(errors),
        "draft_suspects": draft_suspects[:20],
        "recommended_sample_size": len(sample),
        "distinct_first_authors": distinct_authors,
        "valid_paths": [x["path"] for x in valid],
        "recommended_sample": sample,
    }

    if args.json:
        text = json.dumps(payload, ensure_ascii=False, indent=2)
    else:
        lines = [
            f"== draftgauge 文献目录体检与跨作者选样：{root} ==",
            f"  解析引擎：{backend_name}｜发现 PDF {total_found} 篇（本次检查 {len(all_pdfs)} 篇）",
            f"  有效中文论文：{len(valid)} 篇｜纯扫描件跳过：{len(scans)}｜过短跳过：{len(too_short)}｜"
            f"超长({args.max_pages}页+)跳过：{len(too_long)}｜按规则排除：{len(excluded)}｜读取失败：{len(errors)}",
        ]
        if draft_suspects:
            lines.append(f"\n  [WARN] 发现 {len(draft_suspects)} 个疑似个人草稿 PDF（建议加 --exclude-pattern 排除，避免把自己的习惯当学科惯例）：")
            for ds in draft_suspects[:8]:
                lines.append(f"    - {Path(ds).name}")

        lines.append(
            f"\n== 推荐精读样本（目标 {args.select} 篇，实际选中 {len(sample)} 篇，"
            f"已识别不同第一作者 {distinct_authors} 位）=="
        )
        if distinct_authors < 6:
            lines.append(
                "  [WARN] 已识别的不同第一作者少于 6 位！建议补充同方向不同课题组的期刊论文（推荐 8-12 篇），"
                "避免被单一作者/课题组风格带偏。"
            )
        for idx, s in enumerate(sample, 1):
            af = f"｜{s['affiliation_hint']}" if s["affiliation_hint"] else ""
            lines.append(
                f"  {idx:>2}. [{s['first_author']}{af}] {s['pages']}页 ~{s['cjk_chars']}字  {s['name']}"
            )
        text = "\n".join(lines)

    if args.out and not _write_out_file(args.out, text, "discover_pdfs"):
        return 1
    print(text)
    return 0


if __name__ == "__main__":
    sys.exit(main())
