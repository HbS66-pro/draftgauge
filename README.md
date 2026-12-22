# draftgauge

[中文文档](README.zh-CN.md)

Two gauges for academic manuscripts: **literature-calibrated language profiling** and **deterministic `.docx` presentation and provenance auditing**.

All inspection scripts are strictly read-only. Every file modification requires `--backup-dir`, runs in dry-run mode by default, writes only with `--yes`, and verifies fields, structural tags, text diff, and XML integrity afterward.

> Currently tuned for Chinese academic manuscripts (journal papers, reviews, and theses following GB/T standards and Word workflows). The architecture is language-agnostic and ready for future extensions.

---

## Problems It Solves

- **Generic writing prompts flatten field conventions.** When drafting or reviewing a paper in a specialized field, universal style checklists miss how that discipline actually reports units, citations, and mechanisms. `draftgauge` scans your local reference PDFs (across plain folders or reference managers), picks 8–12 papers from different first authors, and builds a reusable `domain-profile.md`.
- **Naive "humanizing" rules break academic rigor.** Over-eager rewriting prompts often jitter sentence length, split paragraphs artificially, or drop hedges like "possibly" and "typically." `skills/paper-language` pairs a reviewer checklist with an empirical banlist that blocks those harmful edits.
- **Models cannot see inside a `.docx` zip archive.** AI-edited or script-generated Word files frequently carry Unicode pseudo-superscripts (`m³`, `min⁻¹`), non-keyboard homoglyphs (`∶`, `−`, `⌀`), inconsistent fonts, broken ECMA-376 XML element ordering, or leftover template thumbnails and comments. `docx_audit.py` and `docx_fix.py` check and repair these deterministically without touching citation fields.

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

# Optional: improves Chinese domain lexicon & compound extraction (falls back to built-in n-gram if absent)
pip install jieba
```

To use as agent skills with any agent that reads `SKILL.md`, copy or symlink `skills/paper-language/` and/or `skills/paper-docx/` into your agent's skills directory.

### Workflow 1: Build a discipline language baseline from local PDFs

```bash
# 1. Locate local PDF folders and reference managers (read-only)
python scripts/discover_pdfs.py --auto

# 2. Inspect a directory and select 10 papers from distinct first authors
python scripts/discover_pdfs.py /path/to/papers --select 10 --exclude-pattern "草稿|draft" --json --out candidates.json

# 3. Measure discipline-wide conventions and export domain_lexicon.json + sentence-length baseline
python scripts/corpus_stats.py --file-list candidates.json --out corpus_stats.md --lexicon-out domain_lexicon.json

# 4. Run deterministic read-only text lint on a draft (.md / .txt / .docx)
python scripts/lint_draft.py draft.md --profile domain-profile.md --lexicon domain_lexicon.json --out lint_report.md
```

### Workflow 2: Audit and fix a `.docx` manuscript before submission

```bash
# 1. Full read-only report (encoding, typography, layout conventions, container metadata)
python scripts/docx_audit.py manuscript.docx --out audit_report.txt

# 2. Preview encoding cleanup without modifying the file (dry-run default)
python scripts/docx_fix.py manuscript.docx --backup-dir ./bak_enc --fix-encoding

# 3. Apply encoding + journal preset P1 and run 4-point verification
python scripts/docx_fix.py manuscript.docx --backup-dir ./bak_fmt \
    --preset p1 --fix-encoding --body --headings --captions --page-number --yes

# 4. Truthful metadata cleanup (clears generator self-description & template thumbnail, sets real author)
python scripts/docx_fix.py manuscript.docx --backup-dir ./bak_prov \
    --fix-provenance --author "Author Name" --yes
```

---

## Modules & Scripts Overview

| Component | Reads | Writes | Purpose |
|---|---|---|---|
| `scripts/discover_pdfs.py` | Local directories; read-only copy of Zotero sqlite; EndNote, NoteExpress, CNKI E-Study, Mendeley, and Downloads paths | None (`--out` report only) | Locate reference PDFs, skip scans and oversized books, warn on self-drafts, and select a cross-author reading sample |
| `scripts/corpus_stats.py` | Local PDF folder or `--file-list` JSON/TXT | None (`--out` / `--lexicon-out` only) | Batch-measure arrow vs. prose numeric changes, citation integration, diameter/range symbols, unit spacing, prose colon/CJK-slash/`亦` baselines, headings, hedges, **DF≥3 domain lexicon/collocations (optional `jieba`), and empirical sentence-length P50–P98 baseline** |
| `scripts/lint_draft.py` | `.md`, `.txt`, or `.docx` draft (+ optional `domain-profile.md` / `domain_lexicon.json`) | None (`--out` report only) | Read-only linter for numeric arrows, pseudo-scripts/homoglyphs, exclusive claims, percentage-point ambiguity, buzzwords/meta-writing leaks, dense parentheses, CJK slashes, narrative colons, `亦` density, CJK-ASCII/digit spacing, **corpus zero/low-DF calque & coined-compound hints (≥20 papers), AI compression packs, causal breaks, bare hyphenated English terms, and P95+ extreme-tail overloaded sentences** |
| `scripts/docx_audit.py` | `.docx` file or directory | None (`--out` report only) | Read-only audit across package structure, ECMA-376 order, encoding, symbols, typography uniformity, layout conventions (incl. CJK spacing), and F1–F4 provenance |
| `scripts/docx_fix.py` | `.docx` file | Pre-edit backup + `fix_log.txt`; target `.docx` only with `--yes` | Convert Unicode super/subscripts to Word `vertAlign`, normalize homoglyphs, safely clean CJK-ASCII/digit spaces (`--fix-cjk-spacing`, preserving GB unit & thousands spaces), unify P1/P2 typography, reorder OOXML elements, and perform truthful metadata cleanup |
| `skills/paper-language/` | `SKILL.md` + `references/` | Project-local `domain-profile.md` (when invoked) | Agent workflow for cross-author style extraction, Claim-Evidence Map drafting, reviewer checklist, and falsified-rule guardrails |
| `skills/paper-docx/` | `SKILL.md` + `references/` | Via `docx_fix.py` after user confirmation | Five-step Word delivery workflow (ask preset → scan → confirm → backup fix → verify) |

---

## Mechanics & Boundaries

### PDF Discovery & Sampling
- **Lookup order**: `--auto` scans the current workspace (depth ≤ 4), then probes default local paths for Zotero, EndNote (`*.Data/PDF`), NoteExpress, CNKI E-Study, Mendeley, and Downloads/Desktop clusters (≥ 3 PDFs). Zotero's `zotero.sqlite` is copied to a temporary directory before read-only querying so a running client is never locked.
- **Filtering**: PDFs under 300 characters or 80 characters/page are skipped as scans. Default `--max-pages` is `30` to exclude theses and textbooks during journal sampling; pass `--max-pages 120` if you want theses included.
- **Cross-author guard**: Author names are inferred from CNKI filenames (`title_author.pdf`), Zotero renames (`author - year - title.pdf`), page-1 author lines, and PDF metadata. When fewer than 6 distinct first authors are found, the tool emits a warning.

### DOCX Handling & Safety
- **Field isolation**: Citation instructions (`w:instrText` from Zotero, EndNote, NoteExpress, or native Word fields) are skipped during encoding scans and fixes. Visible bibliography text inside fields is still font-normalized under `--refs`.
- **Run preservation**: Splitting a run for `vertAlign` never drops sibling `w:tab`, `w:br`, `w:cr`, `w:sym`, or `w:drawing` tags.
- **ECMA-376 compliance**: After saving, `docx_fix.py` stably reorders children of every `w:pPr` and `w:rPr` across all XML parts to satisfy ECMA-376 Part 1 sequences.
- **Automation interface**: `discover_pdfs.py`, `corpus_stats.py`, `lint_draft.py`, and `docx_audit.py` all support `--json` and `--out`. Exit codes: `0` success, `1` input/dependency error, `2` post-write verification failure in `docx_fix.py` (restore from `--backup-dir`).

### Deliberate Non-Goals
- **No AI-probability scoring or "lower AI rate" promises.** Classifiers are opaque and domain-dependent.
- **No provenance forgery.** `docx_fix.py` does not fabricate `w:rsid` sessions, `TotalTime`, timestamps, or `Application` strings. Metadata cleanup only removes generator self-descriptions, removes stray template thumbnails, and writes the real author name.
- **No content fabrication or bundled papers.** Drafting requires user-supplied evidence; copyrighted PDFs stay strictly local.

---

## Development, Testing & License

```bash
pip install pytest PyMuPDF
pytest tests -v
```

Tests run exclusively on synthetic `.docx` and PDF fixtures generated inside temporary directories.

- Upstream empirical general-prose baselines and falsified-rule measurements referenced in `skills/paper-language/references/guardrails.md` come from `lieflat-less-ai-tone` (MIT). See [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md).
- Licensed under the [MIT License](LICENSE).
