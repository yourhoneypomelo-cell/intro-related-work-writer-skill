# Methodological Innovation & Boundary Analysis

This document explains the architectural capabilities, verifiable methodological improvements, and explicit operating boundaries of `intro-related-work-writer` compared to existing academic writing approaches (generic conversational LLMs and citation-manager survey draft generators).

> **Honesty Note:** Platform runtime metrics and comparative case scores are generated exclusively by the evaluation harness on fixed unseen cases; this document describes verifiable structural capabilities and explicit boundaries without asserting self-invented benchmark scores.

---

## 1. Comparative Capability & Boundary Matrix

| Capability Dimension | Generic Conversational LLM | Citation-Manager Draft Generators (e.g., Zotero/EndNote AI plugins) | `intro-related-work-writer` Skill (Harbor Engineering Pipeline) |
| --- | --- | --- | --- |
| **Input Reading & PDF Fidelity** | Often reads metadata labels or linear `pdftotext` dumps that scramble 2-column papers and return empty text on scanned PDFs. | Relies primarily on bibliographic metadata/abstracts; misses embedded CSV/JSON experiment tables, LaTeX skeletons, and scanned lab reports. | `ingest_case.py` performs 2-column block-clustered PDF extraction, vector PDF table parsing, XML-order DOCX reading, and Unicode-safe `tesseract stdin` OCR, chunking all output `<6.8 KB` to avoid harness 8,192-char tool-output pruning. |
| **Pre-Draft Trap & Anomaly Detection** | Accepts wrong domain labels, corrupted `.bib` years, ghost draft citations, and inflated draft claims at face value. | Flags duplicate entries but cannot cross-audit draft claims against raw experimental CSVs, PDFs, or mismatched task labels. | Deterministic **Anomaly Radar** automatically detects 11 classes of failures (`LABEL_MISMATCH`, `EMPTY_BIBLIOGRAPHY`, `MISSING_DATA_TBD`, `CITATION_METADATA_MISMATCH`, `SUSPICIOUS_DOI`, `GHOST_CITATION_IN_DRAFT`, `ORPHAN_NUMBERED_CITATION`, `DRAFT_YEAR_MISMATCH`, `DRAFT_CITES_MISSING_TABLE`, `NUMERIC_CONFLICT_IN_DRAFT`, `LOW_RELEVANCE_CANDIDATES`, `UNKNOWN_VENUE_OR_STYLE`) before drafting starts. |
| **Schema-Agnostic Contract Delivery** | Frequently drops custom `output_contract` fields or emits wrong JSON types (lists/dicts where strings are required). | Outputs prose/bibliography only; no machine-auditable structured `result.json` or provenance mapping. | Dynamically parses arbitrary `case.json` / `output_contract` shapes (list, JSON-Schema `required`, nested dict, flat dict) and emits a pre-aligned `/app/work/result_skeleton.json`. |
| **Separation of Drafting & Verification** | Self-critique occurs inside the same stochastic generation pass, missing fabricated numbers and contract errors. | No post-draft claim-to-source verification against primary experimental tables. | Independent deterministic `verify_draft.py` audits `result.json`, checks publication purity (zero embedded revision logs or raw markup), enforces venue layout rules, and outputs **`/app/work/evidence_audit.json`** cross-checking extracted quantitative figures verbatim against raw `/input/` sources. |
| **Publication-Grade Visual Previews** | Rarely renders inspectable previews; LaTeX fallback often leaks raw `\begin{table}`/`\citep{}` tokens. | Relies on external word-processor rendering; no unified automated PDF/PNG audit preview. | `render_preview.py` executes native `xelatex`/`pdflatex` (`+ bibtex + 2x recompile`) or LibreOffice when installed, and provides a zero-failure styled PyMuPDF fallback with real `.bib` citation resolution, balanced LaTeX table rendering, true XML-order DOCX tables, and bordered CJK tables. |

---

## 2. Explicit Scope Boundaries & Non-Goals

1. **Strict Closed-World Evidence Grounding:** The Skill operates offline on `/input/` materials only. It never queries external web APIs or invents missing DOIs, journal volume/page numbers, experimental metrics, or citations. Unverifiable items are explicitly marked `[CITATION_NEEDED]`, `[MISSING_DATA]`, or `[MISSING_METADATA]` and recorded in `uncertainty`.
2. **Non-Overfitting Universality:** Every procedural rule in `SKILL.md` and every deterministic check in `scripts/*.py` targets universal scholarly writing invariants (source fidelity, taxonomic synthesis, deductive gap logic, 1-to-1 contribution mapping, contract compliance) rather than model-specific quirks, preserving or enhancing performance across both mid-sized open models (`qwen3.8-27b`) and mid-tier reasoning models (`deepseek-v4.1-flash`).
3. **Human Confirmation Boundary:** Ambiguous author intent (e.g., unspecified target venue, unverified missing tables referenced in an older draft, low-DPI scanned digits) is surfaced transparently in `uncertainty` and `version_and_boundaries` rather than silently guessed.
