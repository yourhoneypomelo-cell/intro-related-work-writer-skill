# Local Independent Evaluation Evidence, Stress Benchmarks & Failure Analysis

> **Honesty & Scope Notice:** Every figure in this document is measured on an **independent local 40-case development benchmark** (`C01`–`C40`) using a strict two-layer deterministic + multimodal VLM (`qwen3.8-max`) rubric. None of these figures are official platform scores on hidden evaluation cases.

---

## 1. Local Evaluation Protocol

- **Corpus Breadth:** 40 distinct domain/venue/layout cases (`C01`–`C40`) spanning catalysis, polymer materials, electrochemistry, AI/ML, physics (PRL), clinical medicine (Lancet), Chinese core journals (`GB/T 7714-2015`), Chinese PhD thesis Ch.1 (DOCX), NSFC grant proposals (`立项依据`), scanned OCR PDFs, unseen flat/JSON-Schema `output_contract` variants, and 25 adversarial traps (wrong domain labels, ghost citations, corrupted `.bib` metadata, empty bibliography, `[TBD]` data, numeric/unit conflicts, overclaims, off-topic distractors).
- **Cross-Model Universality (`no overfitting`):** Paired Baseline vs. Skill runs evaluated on two distinct model tiers (`qwen3.8-27b` and `deepseek-v4.1-flash`) under official-parity limits (`60 s` default shell timeout, `900 s` wall-clock cap, `64` max requests, `16,384` max tokens, `8,192`-char stdout pruner).
- **Anti-Optimism Scoring:** Layer 1 enforces deterministic contract/fact/citation/trap hard caps (including `forbidden_claims` penalties for untested property overclaims on `C02`); Layer 2 inspects up to 3 rendered page PNGs via a hostile Area-Chair multimodal VLM judge.

---

## 2. Measured Cross-Model A/B Results (Local 40-Case Suite)

| Model | Condition | Cases | Mean Score (100) | Mean Det (100) | Min Score | Avg Requests | Paired Gain |
| --- | --- | ---: | ---: | ---: | ---: | ---: | ---: |
| `qwen3.8-27b` | Baseline (no Skill) | 40 | 77.45 | 84.85 | 22.00 | 11.50 | — |
| `qwen3.8-27b` | Skill `v9` | 40 | 90.13 | 99.60 | 81.70 | 9.32 | **+12.67 pts** (`-2.17 req`, 37W/2T/1L) |
| `qwen3.8-27b` | Skill `v10` (with stricter `C02` `forbidden_claims`) | 39* | 89.72 | 99.70 | **85.55** | 11.00 | **+12.27 pts** (floor `+3.85`) |
| `deepseek-v4.1-flash` | Baseline (no Skill) | 40 | 54.52 | 59.31 | 22.00 | 19.05 | — |
| `deepseek-v4.1-flash` | Skill `v9` | 40 | 89.93 | 98.65 | 55.00 | 14.85 | **+35.41 pts** (`-4.20 req`, 38W/0T/2L) |
| `deepseek-v4.1-flash` | Skill `v10` (with stricter `C02` `forbidden_claims`) | 40 | 89.44 | 98.80 | 60.00 | 16.82 | **+34.92 pts** (`C33`: `55.0 -> 90.65`) |

*\*39/40 completed at snapshot time; `v10.1` adds `siunitx` expansion, mandatory `.tex`/`.docx` preview gate, and hard `UNFIXED_NUMERIC_CONFLICT_IN_PROSE` enforcement.*

---

## 3. Targeted Engineering Fixes Verified by Case Autopsy

| Case | Root Defect Diagnosed in `v8`/`v9` | Engineering Remedy in `v10` / `v10.1` | Measured Local Gain |
| --- | --- | --- | --- |
| `C02` | Overclaimed untested hydrolytic robustness and room-temperature healing (only 35 °C measured); missed figure-only B-VPE control (`28.1 MPa`, `3.1%`). | `UNSUPPORTED_CLAIM` guard, `REFERENCED_EVIDENCE_NOT_SUPPLIED`, `Facts only in figures`, BibTeX `and` normalization, gold `forbidden_claims`. | Both models **92.3 / 100** (`0` penalties, `7 req` on `qwen3.8-27b`) |
| `C09` | CJK preview PDF embedded full system TTC font (`18.75 MB`); bold Chinese meta-header `**目标期刊**：` bypassed warning. | `doc.subset_fonts()` + `deflate=True` (`18.75 MB -> ~200 KB`); upgraded bold En/Zh meta-header to hard `ERROR`. | `qwen`: `84.60 -> 89.55` (`+4.95`), preview `< 2 MB` |
| `C22` | Non-ASCII author line (`Rampášek`) dropped; `\log`, `\boldsymbol`, and raw BibTeX `and` leaked in preview. | Unicode-aware author regex in `ingest_case.py`; expanded math & author-list formatter in `render_preview.py`. | `qwen`: `90.10 -> 92.30`; `flash`: `84.60 -> 86.80` |
| `C29` | `\usepackage[super]{natbib}` rendered parenthetically; literal `\clearpage` leaked; Table 1 omitted. | `natbib` `[super]`/`[numbers]` parser, `\clearpage` stripping, `MISSING_COMPARISON_TABLE` upgraded to hard `ERROR`. | `qwen`: `81.70 -> 91.80` (**+10.10**) |
| `C33` | `flash` kept 4 removed ghost citations in a prose audit table (`55.0`); `qwen` leaked `^[1]` caret. | Zero-exemption `UNREMOVED_GHOST_CITATION` ERROR + `^[n]` caret ERROR + parentheses-journal `et al.` regex. | `flash`: `55.00 -> 90.65` (**+35.65**) |
| `C37` / `C39` | CJK font lacked `⁻`/`₂`/`₃`/`₄` glyphs (tofu boxes `□`); schema tags leaked into Chinese headings; Chinese `materials/` path bypassed ASCII space boundary. | `fitz.Font.has_glyph()` fallback (zero tofu boxes), `SCHEMA_KEY_LEAK_IN_HEADING` ERROR, boundary-free `materials/` regex. | `C37 flash`: `86.25 -> 94.50` (**+8.25**); `C39`: `+3.85` / `+5.14` |
| `C13` / `C24` | Unexpanded `\SI{...}{...}` / `\textsuperscript` / `\,` macros, skipped `.tex` preview, and retained `15 uM` unit conflict in `v10`. | Added `siunitx` + `\textsuperscript` + `\,` rendering (`render_preview.py`), mandatory `.tex`/`.docx` preview ERROR, and `UNFIXED_NUMERIC_CONFLICT_IN_PROSE` ERROR (`v10.1`/`v10.2`). | Targeted 8/8 re-run (`C13`/`C21`/`C24`/`C33`): **100.0% det, 0 penalties** (`C13 qwen`: `85.7 -> 92.3`, `C13 flash`: `84.6/39req -> 89.5/16req`, `C33`: `92.3 / 92.3`, `C24`: `90.1 / 84.6`) |

---

## 4. Runtime & Packaging Stress Benchmarks (Harbor 60 s Shell Parity)

| Stress Test | `v9` Baseline | `v10` / `v10.1` Measured | Gate Requirement |
| --- | --- | --- | --- |
| 9-page image-only scanned PDF (`ingest_case.py`) | `102.2 s` (exceeds 60 s shell limit; leaves 0 outputs on kill) | Writes `result_skeleton.json` + digests in Pass 1 (`< 5 s`), parallel OCR in Pass 2 within `45 s` budget, emits `PARTIAL_EXTRACTION` + idempotent `--resume` | `< 50 s` per call; resumable (`AC1`) |
| 5 multi-page 2-column papers (66 pages total) | `35.5 s` (unconditional `find_tables()` on all pages) | Targeted `find_tables()` only on vector/table pages; finishes well under `45 s` with 100% pages extracted | `< 45 s` (`AC2`) |
| Chinese Markdown/DOCX visual preview PDF | `18.75 MB` (`19,662 KB`, full TTC font embedded) | `< 0.3 MB` (`~203 KB`, subsetted fonts + `deflate=True`, title text intact, 0 tofu boxes) | `< 2.0 MB` (`AC3` / `G8`) |
| Harbor static package compliance | 13 files, 4 `.py`, `182 KB` | 14 UTF-8 LF-only zero-BOM files, 4/6 `.py`, `~224 KB` (`<= 2048 KB`), 4/4 trigger phrases, 0 secrets | `G1`–`G11` 100% pass (`AC12`/`AC15`) |
