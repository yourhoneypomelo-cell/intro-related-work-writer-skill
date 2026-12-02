# Academic Introduction & Related Work Writer Skill (`intro-related-work-writer`)

A universal, model-agnostic, Harbor-compliant Agent Skill for producing publication-grade, source-traceable **Introduction & Related Work** deliverables across disciplines, languages (English, Simplified Chinese, cross-lingual En↔Zh), target venues, and editable/rendered document formats.

---

## 1. Natural Invocation Triggers

Designed to trigger cleanly under authentic scholarly writing instructions, including:
- **Chinese:** “写引言” / “撰写引言与相关工作” / “整理相关工作” / “按路线分组比较文献” / “补引用并核对元数据” / “核对贡献与图表一致性” / “修改引言并消除夸大表述”
- **English:** “Draft Introduction & Related Work” / “Restructure Related Work into thematic taxonomy” / “Audit and verify citations against source PDFs” / “Align contributions with experimental tables/figures”

---

## 2. Package Layout (13 UTF-8 Text Files, Zero Binaries, Zero Symlinks)

```text
/skills/weekly-skill/
├── SKILL.md                                  # Core Skill contract, YAML frontmatter (<=500c), 4-step execution spine
├── README.md                                 # Complete usage guide, runtime deps, scope, limitations, self-check
├── scripts/
│   ├── ingest_case.py                        # Universal parser (2-col PDF, PDF tables, chi_sim+eng OCR stdin, XML-order DOCX, XLSX, PPTX, TeX/BIB/RIS/CSV/JSON) + anomaly radar + dynamic result_skeleton.json
│   ├── verify_draft.py                       # Independent post-draft auditor + deterministic claim-to-source evidence_audit.json
│   ├── render_preview.py                     # Native LaTeX (+bibtex+2x) / LibreOffice + styled PyMuPDF fallback (LaTeX tables, resolved .bib cites, XML-order DOCX, bordered CJK tables)
│   └── build_docx.py                         # Styled Markdown -> editable DOCX builder
├── references/
│   ├── venue_styles.md                       # 14 target venue & citation style profiles
│   ├── exception_playbook.md                 # Handling playbook for all exception/trap classes
│   ├── innovation_and_boundaries.md          # Methodological comparison & operating boundaries vs. generic LLMs / citation managers
│   ├── self_check_checklist.md               # Standalone reusable pre-submission scholarly audit checklist
│   └── failure_mode_taxonomy.md              # Shareable 10-class Base-Agent failure-mode & countermeasure taxonomy
├── templates/
│   └── output_templates.md                   # Reusable taxonomy matrix, gap chain, contribution ledger, result.json schema
└── examples/
    └── minimal_example.md                    # Synthetic minimal invocation example (clearly labeled; not a formal test answer)
```

---

## 3. Runtime Dependencies, Versions & Preinstalled Tool Paths

- **Core Runtime:** Python 3.9+ standard library (`json`, `re`, `csv`, `html`, `argparse`, `subprocess`, `pathlib`, `tempfile`, `shutil`).
- **Preinstalled Container Tools Leveraged with Graceful Fallback:**
  | Capability | Primary Tool / Package | Fallback Path | Failure Behavior |
  | --- | --- | --- | --- |
  | 2-Col PDF + Tables | `pymupdf` (`fitz`) | `pdftotext` (poppler-utils) | Never crashes; logs extractor used |
  | Scanned PDF OCR | `tesseract` (`tesseract stdin stdout --psm 6`, Unicode-path safe) | Renders 220 DPI page PNGs under `/app/work/pages/` | Flags OCR pages explicitly in `anomalies` & `uncertainty` |
  | Editable DOCX | `python-docx` | Plain Markdown deliverable | Clean error message if `.docx` required without `python-docx` |
  | LaTeX Preview | `xelatex` / `pdflatex` + `bibtex` (3-pass compile) | Styled PyMuPDF HTML fallback with `.bib` citation & balanced-table parser | Always yields inspectable PDF + PNG pages |
  | Office Preview | `soffice` / `libreoffice --headless` | XML-order DOCX extraction + PyMuPDF styled/CJK table renderer | Always yields inspectable PDF + PNG pages |
  | CJK Typography | Auto-discovers `NotoSansCJK`, `NotoSerifCJK`, `wqy-zenhei`, `uming`, `msyh`, `simhei`, `simsun` | Standard Latin fallback for ASCII-only docs | Zero tofu boxes when any CJK font exists |
- **Zero external network dependencies** and **zero hardcoded personal paths**: all CLI scripts accept `--input-dir`, `--work-dir`, `--output-dir` (defaulting to Harbor paths `/input`, `/app/work`, `/app/output`).

---

## 4. Supported Scope

- **Languages:** English, Simplified Chinese, and cross-lingual Zh→En / En→Zh synthesis.
- **Disciplines:** Chemical Engineering, Catalysis, Materials Science, Electrochemistry, Polymer Science, Computer Science / AI / Systems, Physics / Quantum, Biology / Bioinformatics, Clinical Medicine, Energy, Environmental Engineering, Mechanical / Aerospace, Economics / Management / HCI.
- **Venues & Citation Styles:** Nature / Science family (integrated Intro, superscript), Physical Review Letters (compact single-flow Letter), ACS / RSC / Wiley (`¹` or `[1]`), Elsevier (`[1]`), IEEE (`[1]`), NeurIPS / ICML / ACL / EMNLP / JMLR / AGU / INFORMS (`\citep` / Author-Year), Lancet / Vancouver, Chinese Core Journals (`GB/T 7714-2015 [1]`), Chinese PhD Thesis Ch.1 (`1.1`–`1.4`), NSFC Grant Proposals (`立项依据` with strict pilot-vs-proposed tense separation), and Unspecified/`TBD` venues (conservative numbered `[1]` default with explicit confirmation note).

---

## 5. End-to-End Invocation Workflow

```bash
# 1. Source-first ingestion, real-PDF/OCR parsing, anomaly radar & dynamic contract skeleton
python3 /skills/weekly-skill/scripts/ingest_case.py --input-dir /input --work-dir /app/work

# 2. Read compact (<6.8 KB) generated files under /app/work/ and write deliverables + /app/output/result.json

# 3. Optional DOCX build & mandatory visual preview rendering for DOCX/LaTeX/diagram outputs
python3 /skills/weekly-skill/scripts/build_docx.py --md /app/output/intro_related_work.md --out /app/output/manuscript.docx
python3 /skills/weekly-skill/scripts/render_preview.py --source /app/output/manuscript.docx --out-dir /app/output --prefix preview_page

# 4. Independent post-draft verification & deterministic claim-to-source evidence audit
python3 /skills/weekly-skill/scripts/verify_draft.py --input-dir /input --work-dir /app/work --output-dir /app/output
```

---

## 6. Limitations, Failure Handling & Maintenance

- **Closed-World Fact Boundary:** Citations, DOIs, or experimental metrics absent from `/input/` are never invented; they are explicitly marked `[CITATION_NEEDED]` / `[MISSING_DATA]` / `[MISSING_METADATA]` and logged in `uncertainty`.
- **Degraded Scans:** Very low-DPI or handwritten scanned PDFs may yield partial OCR recovery; the Skill flags affected pages in `uncertainty` for human review.
- **Budget & Partial-Delivery Safety:** Write an honest primary deliverable + `/app/output/result.json` early (using `/app/work/result_skeleton.json`) and refine in 1 verification pass; if core inputs are missing, set `"status": "partial"` with explicit boundary notes.
- **Maintenance & Reuse:** All scripts, checklists, templates, and taxonomy guides are modular and self-contained under `scripts/`, `references/`, `templates/`, and `examples/` for direct reuse across Harbor or standalone local CLI workflows. See [`references/evaluation_evidence.md`](references/evaluation_evidence.md) for independent local A/B measurements, failure-mode autopsy, and runtime stress results.

---

## 7. Version History & Maintenance Metadata

- **Current Version:** `v10.2` (`2026-12-02`)
- **Maintainer:** `intro-related-work-writer` contributors (BUCT Challenge Track — Academic Writing)
- **License / Reuse:** Modular UTF-8 LF-only text bundle (`14` files, `4` standalone stdlib-safe Python scripts, zero external network dependencies).

| Version | Date | Key Engineering Changes |
| --- | --- | --- |
| `v6` | 2026-12-02 | Baseline Harbor 4-step pipeline: 2-col PDF block clustering, `tesseract stdin` OCR, dynamic `output_contract` skeleton, post-draft `verify_draft.py`, and PyMuPDF preview fallback. |
| `v9` | 2026-12-02 | Added `.xlsx`/`.pptx`/stdlib DOCX parsers, `chi_sim+eng` OCR auto-detection, Single Primary Format & PRL word/header guards, `revtex4-2` LaTeX preview fixes, and single-owner number budget. |
| `v10` | 2026-12-02 | Added time-budgeted resumable parallel-OCR `ingest_case.py` (`--time-budget 45 --resume`), `subset_fonts()` `<2 MB` CJK preview compression + zero-tofu glyph fallback, `UNSUPPORTED_CLAIM` & measured-condition checks, zero-exemption `UNREMOVED_GHOST_CITATION`, bold meta-header & schema-heading guards, `REFERENCED_EVIDENCE_NOT_SUPPLIED` + figure-only facts, BibTeX `and` normalization, self-proving `result.json.verification` + `run_metrics`, and 3 task modes (`draft` / `revise` / `verify`). |
| `v10.1` | 2026-12-02 | Added LaTeX `siunitx` (`\SI`/`\si`/`\num`) macro expansion, mandatory preview check for all `.tex`/`.docx` deliverables, hard `UNFIXED_NUMERIC_CONFLICT_IN_PROSE` check, and documented local A/B & runtime evidence in `references/evaluation_evidence.md`. |
| `v10.2` | 2026-12-02 | Added `\textsuperscript`/`\textsubscript` and LaTeX thin-space (`\,`/`\;`) rendering fixes caught on `C24`, `META_PHRASING_IN_PROSE` guard, decoupled `parse_status` + `rubric_audit_ledger` in `result.json`, and verified 100% deterministic zero-penalty pass across targeted hard-case re-runs (`C13`/`C21`/`C24`/`C33`). |

---

## 7. License & Open-Source Reuse

Released under the **MIT License** (`LICENSE`). Install directly into DeepSeek Harness (`dsh`) or Harbor by mounting this repository directory under `/skills/weekly-skill/`.
