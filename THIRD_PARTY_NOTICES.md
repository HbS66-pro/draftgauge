# Third-Party Notices

`draftgauge` incorporates empirical baseline data and design insights from upstream open-source work:

## lieflat-less-ai-tone

- **License**: MIT License
- **What is referenced**: The general-prose human-vs-AI frequency ratios and falsified-rule baseline (e.g., sentence-length CV, paragraph dispersion, question/metaphor frequencies) cited in `skills/paper-language/references/guardrails.md` originate from the `lieflat-less-ai-tone` comparative corpus study (2.83M Chinese characters, 2026).
- **What is original in `draftgauge`**: The two-pillar architecture (literature-calibrated language layer + OOXML engineering layer), multi-manager PDF discovery and cross-author corpus calibration pipeline, academic exemption & reviewer red-flag checklist, F1–F4 docx container provenance grading & non-forgery ethics boundary, and all Python tooling under `scripts/`.

## Standards & Literature Cited

- GB/T 7713.2—2022 (*Presentation of Academic Papers*)
- GB 3100 / 3101 / 3102 (Quantities and Units)
- GB/T 15834 / 15835 (Punctuation and Numbers)
- GB/T 7714—2015 / 2025 (Information and Documentation — Rules for Bibliographic References)
- ECMA-376 Part 1 (Office Open XML File Formats — WordprocessingML element sequence)
- ScienceDirect (2024), PII S2666281724001458 (rsid co-occurrence & clustering methodology; abstract/outline level citation)
- Zenodo (2026), record 19447994 (*Comprehensive Editorial Protocols for Detecting AI-Generated Manuscripts in Scientific Journals*)
