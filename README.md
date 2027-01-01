# draftgauge

[中文文档](README.zh-CN.md)

Two gauges for academic manuscripts: **literature-calibrated language profiling** and **deterministic `.docx` presentation and provenance checks**.

Every inspection and diff script is strictly read-only. Modifying runs require `--backup-dir` and default to dry-run mode. Changes are written only with `--yes`. After writing, `docx_fix.py` verifies fields, structure, diffs, references, and XML parsing.

> Currently tuned for Chinese academic manuscripts following GB/T standards and Word workflows. The architecture is language-agnostic and easy to extend to English or LaTeX workflows.

---

## What It Solves

- **Generic prompts make your draft sound like an outsider.** Fields differ in symbols, citations, and argument flow. `draftgauge` scans your local PDFs and picks 8–12 papers from distinct first authors. It then builds `domain-profile.md` and `domain_lexicon.json`.
- **Blind "de-AI" tools damage real academic prose.**  
  Aggressive rewrites strip cautious wording like "may" or "typically." They also miss reviewer red flags like unverified priority claims. `skills/paper-language` blocks those rewrites with an empirical banlist. It also adds evidence checks.
- **Word files hide defects you cannot spot by eye.** Edited `.docx` drafts often carry pseudo-scripts, homoglyphs, mixed fonts, or leftover comments. `docx_audit.py` and `docx_fix.py` fix these deterministically without harming citation fields.
- **Learning from manual edits takes tedious copy-pasting.** Manual comparisons drown in citation renumbering and Word markup noise. `diff_revisions.py` outputs a compact, read-only edit table for `.docx`, `.md`, and `.txt` drafts.

---

## Installation & Common Workflows

Requires Python 3.9+.

```bash
git clone https://github.com/HbS66-pro/draftgauge.git
cd draftgauge
pip install python-docx lxml

# Optional: needed for local PDF discovery and corpus statistics (pick one)
pip install PyMuPDF
# or: pip install pypdf

# Optional: improves Chinese domain lexicon extraction (falls back to built-in n-grams)
pip install jieba
```

For agents that read `SKILL.md`, copy or symlink `skills/paper-language/` or `skills/paper-docx/` into the agent's skills folder.

### Quick Demo (No Real Manuscript Needed)

Generate synthetic `demo_paper.docx` and `demo_draft.md`, then run audit, fix, re-audit, and lint:

```bash
python examples/make_demo_files.py --out-dir ./demo_out
python scripts/docx_audit.py ./demo_out/demo_paper.docx
python scripts/docx_fix.py ./demo_out/demo_paper.docx --backup-dir ./demo_out/bak \
    --preset p1 --fix-encoding --fix-cjk-spacing --fix-provenance --author "Demo Author" --yes
python scripts/docx_audit.py ./demo_out/demo_paper.docx
python scripts/lint_draft.py ./demo_out/demo_draft.md
```

### Workflow 1: Build a discipline baseline from local PDFs

```bash
# 1. Locate local PDF folders and reference managers (read-only)
python scripts/discover_pdfs.py --auto

# 2. Scan a folder and pick 10 papers from distinct first authors
python scripts/discover_pdfs.py /path/to/papers --select 10 --exclude-pattern "草稿|draft" --json --out candidates.json

# 3. Measure discipline conventions and export domain_lexicon.json + sentence-length stats
python scripts/corpus_stats.py --file-list candidates.json --out corpus_stats.md --lexicon-out domain_lexicon.json

# 4. Run read-only lint checks on a draft (.md / .txt / .docx)
python scripts/lint_draft.py draft.md --profile domain-profile.md --lexicon domain_lexicon.json --out lint_report.md
```

### Workflow 2: Audit and repair a `.docx` manuscript

```bash
# 1. Run a read-only encoding, typography, layout, and metadata report
python scripts/docx_audit.py manuscript.docx --out audit_report.txt

# 2. Preview encoding fixes without writing to disk (dry-run default)
python scripts/docx_fix.py manuscript.docx --backup-dir ./bak_enc --fix-encoding

# 3. Apply encoding fixes plus journal preset P1 and verify
python scripts/docx_fix.py manuscript.docx --backup-dir ./bak_fmt \
    --preset p1 --fix-encoding --body --headings --captions --page-number --yes

# 4. Remove generator self-descriptions and template thumbnails, and set real author
python scripts/docx_fix.py manuscript.docx --backup-dir ./bak_prov \
    --fix-provenance --author "Author Name" --yes
```

### Workflow 3: Diff a baseline draft against manual edits

```bash
# Read-only edit table; skips references and ignores pure [n] renumbering
python scripts/diff_revisions.py baseline.docx revised.docx --ignore-cite-nums --out diff_report.md

# Emit structured JSON for downstream scripts
python scripts/diff_revisions.py baseline.md revised.md --json
```

---

## Modules & Scripts Overview

| Component | Reads | Writes | Purpose |
|---|---|---|---|
| `scripts/discover_pdfs.py` | Local folders, read-only Zotero sqlite copy, EndNote, NoteExpress, CNKI E-Study, Mendeley, and Downloads paths | None (`--out` report only) | Locate reference PDFs, skip scans and oversized books, warn on self-drafts, and select a cross-author sample |
| `scripts/corpus_stats.py` | Local PDF folder or `--file-list` JSON/TXT | None (`--out` / `--lexicon-out` only) | Measure numeric-change style, citations, diameter and range symbols, unit spacing, colon/slash/`亦` baselines, headings, hedges, DF≥3 lexicon, and P50–P98 sentence lengths |
| `scripts/lint_draft.py` | `.md`, `.txt`, or `.docx` draft (optional `domain-profile.md` / `domain_lexicon.json`) | None (`--out` report only) | Check numeric arrows, pseudo-scripts, exclusive claims, percentage-point ambiguity, buzzwords, meta-writing leaks, dense parens, slashes, colons, `亦`, CJK spacing, low-DF terms, and P95+ long sentences |
| `scripts/diff_revisions.py` | Baseline and revised drafts (`.docx` / `.md` / `.txt`) | None (`--out` report only) | Diff paragraphs, sentences, and tables; detect splits, merges, and moves while skipping deleted revisions, field instructions, and pure `[n]` renumbering |
| `scripts/docx_audit.py` | Single `.docx` or directory | None (`--out` report only) | Check package integrity, ECMA-376 order, encoding, symbols, typography uniformity, layout conventions, and F1–F4 provenance signals |
| `scripts/docx_fix.py` | Target `.docx` | Backup + `fix_log.txt`; target `.docx` only with `--yes` | Convert pseudo-scripts to `vertAlign`, normalize homoglyphs, run `--fix-cjk-spacing`, unify P1/P2 typography, reorder OOXML elements, and apply truthful metadata cleanup |
| `skills/paper-language/` | `SKILL.md` + `references/` | User-local `domain-profile.md` | Orchestrate cross-author style extraction, Claim-Evidence Map drafting, reviewer checklist, empirical banlist, and dual-layer preference profiles |
| `skills/paper-docx/` | `SKILL.md` + `references/` | Via `docx_fix.py` after confirmation | Five-step Word delivery flow (preset → scan → confirm → backup fix → verify) |

---

## Behavior and Limits

### PDF Discovery & Cross-Author Sampling
- **Lookup order**: `--auto` scans the workspace up to depth 4. It then checks default paths for Zotero, EndNote (`*.Data/PDF`), NoteExpress, CNKI E-Study, and Mendeley. It also lists Downloads or Desktop folders with at least 3 PDFs. Zotero's `zotero.sqlite` is copied to a temp folder and opened read-only.
- **Filtering**: PDFs under 300 characters or 80 characters per page are skipped as scans. Default `--max-pages` is `30` to exclude theses and books; pass `--max-pages 120` to include theses.
- **Author guard**: First authors are inferred from CNKI suffixes, Zotero renames, page-1 author lines, and PDF metadata. Fewer than 6 distinct first authors triggers a warning.

### Text Lint, Lexicon & Revision Diff
- **Lexicon threshold**: `lint_draft.py` auto-loads `domain_lexicon.json` sitting next to `--profile`. It skips zero-DF and low-DF term checks when the lexicon covers fewer than 20 Chinese papers to avoid false positives.
- **Long-sentence bound**: Extreme-tail checks use `max(120, corpus P95)` characters with at least 4 commas and no semicolon. This flags overloaded clauses only and never tunes rhythm.
- **Diff noise filtering**: `diff_revisions.py` skips `w:del`, `w:delText`, `w:instrText`, and `fldChar` instructions across paragraphs. It merges `w:proofErr`-split runs and deduplicates merged table cells. References are skipped unless `--include-refs` is passed.
- **Rule scope**: `lint_draft.py` flags numeric arrows, pseudo-scripts, and homoglyphs (`∶`, `−`, `⌀`, `µ`). It checks exclusive claims, percentage-point ambiguity, dense parens, CJK slashes, narrative colons, and `亦` density. It also reports CJK spacing, AI packs, causal breaks, and bare hyphenated English terms. Logic remains the author's call via `references/review-checklist.md`.

### DOCX Handling & CLI Interface
- **Field and run safety**: Encoding scans and fixes skip `w:instrText` from Zotero, EndNote, NoteExpress, and Word fields. `--refs` still normalizes fonts on visible bibliography text inside fields. Splitting runs for `vertAlign` preserves `w:tab`, `w:br`, `w:cr`, `w:sym`, and `w:drawing` tags.
- **CJK spacing cleanup**: `--fix-cjk-spacing` removes single manual spaces between CJK characters and digits, ASCII letters, or Greek symbols. It preserves GB unit spaces (`530 kW`), thousands spaces (`6 357`), heading/caption numbering, references, and English paragraphs.
- **ECMA-376 ordering**: After saving, `docx_fix.py` stably reorders children of every `w:pPr` and `w:rPr` across XML parts to match ECMA-376 Part 1 sequences.
- **CLI interface & exit codes**: Five read-only scripts support `--json` and `--out` (`discover_pdfs.py`, `corpus_stats.py`, `lint_draft.py`, `diff_revisions.py`, `docx_audit.py`). Exit code `0` means success. Exit code `1` means input, dependency, or I/O error. Exit code `2` means an `argparse` usage error or a `docx_fix.py` check failure. Restore from `--backup-dir` after a write check failure.

### Common Questions

- **Will `docx_fix.py` overwrite my original file?** No, not unless you pass `--yes`. It defaults to dry-run and requires `--backup-dir` to save a byte-for-byte backup first.
- **Can I use `draftgauge` before collecting 10 reference PDFs?** Yes. `docx_audit.py`, `docx_fix.py`, `diff_revisions.py`, and basic `lint_draft.py` rules run with zero PDFs. Low-DF lexicon checks stay off until a corpus reaches 20 Chinese papers.
- **Does any script upload manuscripts or call remote APIs?** No. All six scripts run locally on your machine with read-only defaults.

### Common Errors

- **`Neither PyMuPDF (fitz) nor pypdf is installed`**: Install one backend via `pip install PyMuPDF` or `pip install pypdf`.
- **`jieba is not installed`**: Raised only with explicit `--tokenizer jieba`. Run `pip install jieba` or use default `--tokenizer auto` to fall back to built-in n-grams.
- **`Invalid --file-list` / `Invalid --exclude-pattern`**: Check regex syntax. JSON lists need `valid_paths` (strings) or `recommended_sample` (objects with `path`).
- **`lexicon_status: skipped_too_few_papers`**: Your lexicon has fewer than 20 Chinese papers, so low-DF checks stay off. Add more papers or adjust `--min-lexicon-papers`.
- **`docx_fix.py` leaves the file unchanged**: Dry-run is the default. Review the backup log and rerun with `--yes` to write changes.
- **`Failed to open ... as a valid .docx file`**: The file may be empty, corrupt, or a legacy `.doc`. Re-save it as `.docx` in Word or LibreOffice first.
- **`docx_fix.py` exits with code `2`**: Either CLI flags are invalid (e.g. missing `--backup-dir`), or post-write checks failed. Restore from `--backup-dir` if a write ran.

### Deliberate Non-Goals
- No AI-probability scores or "lower AI rate" promises.
- No provenance forgery. `docx_fix.py` never fabricates `w:rsid`, `TotalTime`, timestamps, or `Application` strings. Cleanup only removes generator tags and thumbnails.
- No ungrounded drafting and no bundled copyrighted PDFs.

---

## Benchmark

Deterministic synthetic runs (`--repeats 5`, Windows / AMD64 / 20 CPUs / Python 3.13.9). Full breakdown and scope limits are in [benchmarks/REPORT.md](benchmarks/REPORT.md).

| Track | Key Result | Latency (Median / P95) |
|---|---|---|
| `paper-docx` (`docx_audit` → `docx_fix --yes` → re-audit) | Auto-fix closure **9/9 (100.0%)**; protected false-mod **0/12 (0.0%)**; `X` blockers detected **4/4** | 995.16 ms / 1085.09 ms roundtrip |
| `paper-language` (`lint_draft --json` + synthetic lexicon) | Recall **23/23 (100.0%)**; exemption false positives **0/18 (0.0%)** | 123.68 ms / 154.37 ms |
| `diff_revisions --json --ignore-cite-nums` | Scenario checks **6/6 (100.0%)** (incl. DOCX noise filtering) | 103.32 ms / 129.06 ms |
| Negative boundaries | **12/12 (100.0%)** non-zero exit, zero `Traceback`, unchanged SHA-256 | — |

Reproduce locally:

```bash
python benchmarks/run_bench.py
```

Invalid UTF-8 `.md` files are decoded with `errors='replace'` (exit `0`, no `Traceback`, unchanged file). Invalid UTF-8 `--lexicon` JSON exits `1`.

---

## Development, Testing & License

```bash
pip install pytest PyMuPDF
python -m pytest tests -v
```

All tests run on synthetic `.docx`, PDF, and Markdown fixtures generated inside temporary directories.

- Empirical baselines and falsified rules in `skills/paper-language/references/guardrails.md` come from `lieflat-less-ai-tone` (MIT). See [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md).
- Licensed under the [MIT License](LICENSE).
