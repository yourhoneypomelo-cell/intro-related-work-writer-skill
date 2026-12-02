---
name: intro-related-work-writer
description: Evidence-grounded academic Introduction and Related Work writing, revision, citation verification, and contribution alignment (写引言/整理相关工作/补引用/核对贡献). Parses PDFs (2-col, tables, resumable OCR), DOCX/LaTeX/BibTeX/CSV/XLSX/PPTX under any schema, flags anomalies (wrong labels, ghost refs, overclaims, missing evidence, empty bib), drafts camera-ready prose, renders compact previews, and verifies every claim against sources.
---

# Academic Introduction & Related Work Writer

Deliver publication-ready, source-traceable **Introduction & Related Work** artifacts under `/app/output/` grounded strictly in `/input/` files. Helper scripts live alongside this `SKILL.md` under `scripts/` (in Harbor: `/skills/weekly-skill/scripts/`).

> **Fast Efficiency & Stop-on-PASS Rules (Target: 6–10 Requests Total):**
> - Treat `scripts/*.py` as black-box CLIs: never `sed`/`cat`/`grep` script source code, never run exploratory `ls`/`find` or compiler probes, and make zero network calls.
> - ALWAYS write `.md`/`.tex`/`.json`/`.bib` via `write_file` (never large bash heredocs), ALWAYS run Step 4 (`render_preview.py` for `.tex`/`.docx` + `verify_draft.py`) in EVERY mode, and **STOP immediately once `verify_draft.py` prints `VERIFY_PASS` (0 errors)** — never loop to chase minor advisory warnings!

---

## When to Use

Invoke this Skill for any academic writing request involving **写引言**, **整理相关工作**, **补引用**, **核对贡献**, drafting/restructuring Introduction & Related Work, verifying citations against source PDFs/BibTeX, or aligning contribution claims with experimental data across journals, theses, or grant proposals.

---

## Workflow

### Task Mode Selection (Apply Before Drafting)
- **Revise mode** (existing draft supplied or task asks to revise / 修改 / 改写 / 润色): preserve the author's sound structure and accurate phrasing, fix every verified factual/citation/overclaim defect, and log each edit as `{location, before, after, reason, source}` in `result.json.change_records`.
- **Verify mode** (task asks only to audit citations or contributions / 核对 / 校对 / 补引用): deliver full verification ledgers in `result.json` plus a corrected manuscript only if requested.
- **Draft mode** (default): build camera-ready Introduction & Related Work + bibliography + `result.json` from primary materials.

### Step 1 — Run Time-Budgeted Source Ingestor & Anomaly Radar (1 Command)
```bash
python3 /skills/weekly-skill/scripts/ingest_case.py --input-dir /input --work-dir /app/work
```
*(Use relative path `skills/weekly-skill` if mounted there; pass `timeoutMs: 300000` on bash tool calls when supported; fall back to `python` only if `python3` is absent.)*
- If the shell tool reports `moved to background job <id>`, call `job_output` with `wait: true` on that id and do not start ingest again.
- If stdout reports `PARTIAL_EXTRACTION`, run the printed `--resume` command once when the unfinished pages belong to the author's primary manuscript; otherwise proceed to draft and record the skipped pages in `uncertainty`.
- Extracts all input files (2-col PDFs, targeted tables, parallel OCR, XML-order DOCX, XLSX, PPTX, LaTeX, BibTeX/RIS with `and`-normalized authors, CSV/JSON, PNG figure OCR + figure-only facts) into compact `<6.8 KB` digests, `/app/work/result_skeleton.json`, and `/app/work/verified_references.bib`.

### Step 2 — Read Compact Digests (1 Parallel Read Turn)
Read ONLY the files listed under `READ THESE COMPACT FILES NEXT` in Step 1 stdout (plus `/app/work/result_skeleton.json` if custom `output_contract` fields exist). Treat `scripts/*.py` as black-box CLIs: do not inspect script source code, do not run exploratory `ls`/`find` or OS compiler probes, and make zero network calls.

### Step 3 — Draft Camera-Ready Deliverables & `/app/output/result.json` (1 Parallel Write Turn)
Write `.md`/`.tex`/`.json`/`.bib`/`.csv` files directly with `write_file` (never via large bash heredocs). Follow these core rules:

1. **Source Overrides Labels, Drafts & Unverified Properties:**
   - **Unsupported-property & measured-condition guard:** Claim a property for this work (e.g., hydrolytic/moisture stability, room-temperature healing, prospective clinical validation) ONLY if the author's own data measure and report it; otherwise state explicitly that it was `"not evaluated here"` (`本文尚未评估`). Distinguish design intent (e.g., "room-temperature") from actual measured conditions (e.g., "35 °C for 12 h"). Bound novelty claims to the cited literature (`among the works cited here`).
   - **Figure-only facts & unsupplied evidence:** Incorporate quantitative controls listed under `Facts only in figures` (e.g., figure legend controls). For labels flagged under `REFERENCED_EVIDENCE_NOT_SUPPLIED`, keep notes-reported metrics only with explicit `"of the full manuscript"` (`全文`) qualification and an `uncertainty` entry.
   - **Anomalies:** On `LABEL_MISMATCH`, ignore wrong `case.json` labels, use the true source-derived H1 title + one concise top-level correction table, and log in `uncertainty` & `change_records`. On `EMPTY_BIBLIOGRAPHY` / `MISSING_DATA_TBD`, set `status: "partial"`, use `[CITATION_NEEDED]` / `[MISSING_DATA]`, and invent zero citations, DOIs, or numbers. On `GHOST_CITATION_IN_DRAFT` / `LOW_RELEVANCE_CANDIDATES` / `NUMERIC_CONFLICT_IN_DRAFT`, remove ghosts, distractors, and inflated numbers completely from manuscript prose AND tables — log every removal/exclusion/fix strictly inside `result.json` (never embed ghost/audit tables in the manuscript!).

2. **Four-Pillar Structure, Single-Owner Budget & Table Discipline:**
   - **Introduction (2–3 concise paragraphs):** Para 1 states the concrete domain bottleneck and quantitative stakes (ban clichés like *"近年来……受到广泛关注"* / *"In recent years... attracted widespread attention"*). Para 2 gives a high-level conceptual route overview only (defer per-paper metrics to Section 2 / Table 1). Para 3 states this work's design, headline results once cleanly, and one concise boundary/limitation sentence.
   - **Related Work + Table 1:** Group all relevant verified papers along 2–4 mechanistic/methodological axes and cite every non-distractor reference in prose (never write flat chronological summaries). Make Table 1 the quantitative hub with prior works plus a `'This work'` row; populate cells only with reported values, `n.r.`, or short source quotes (no invented qualitative grades like `"Low"` when unreported; note cross-row test-condition differences in the table caption).
   - **Research Gap & Contributions:** Deduce the gap in 1 concise synthesis paragraph directly from cited limitations (never write meta-phrasing like *"the provided materials do not report..."*; preserve retrospective vs. prospective and NSFC `前期工作基础` vs. `拟开展研究内容` boundaries). List 3–4 scope-bounded contributions mapped 1-to-1 to the gaps and cross-referencing Sec. 1 / Table 1 without copy-pasting prose verbatim.

3. **Venue Layout, Single Primary Format & Publication Purity:**
   - **Single Primary Format:** Deliver ONLY the requested editable format in `/app/output/` (when `.tex` is requested, write ONLY `.tex` + `references.bib` + previews + `result.json` — no duplicate `.md`; when `.docx` is requested, write Markdown to `/app/work/manuscript_src.md` and build `/app/output/manuscript.docx`).
   - **Special Venues:** PRL Letters use one continuous ~450–650 word body (`<= 700` words) with zero section headers. Nature Integrated Introductions weave Related Work into 4–5 cohesive paragraphs with no standalone `Related Work` heading.
   - **Camera-Ready Purity & Typography:** Keep `/app/output/` manuscripts 100% camera-ready: zero `Target venue:` / `Citation style:` / `目标期刊：` / `引用规范：` meta-headers, zero `(research_background)` schema tags in headings, zero embedded audit tables, zero unrequested `audit_diff.md` files, zero `materials/...` paths in prose, zero raw BibTeX keys in human-readable References, and zero `[CITATION_NEEDED]` when a valid bibliography exists. In Markdown/DOCX, use clean Unicode (`¹`, `²`, `⁻²`, `₂`, `₃`, `₄`, `×`, `→`, `≤`, `≥`, `±`, `ΔTₘ`, `CO₂`, `H₂`, `NH₃`, `Ni₂`) — never raw `<sup>`/`<sub>`, `^1^`, `^[1]`, `$...$`, or superscripts touching unit symbols (`µm¹`). In `.tex`, escape backslashes cleanly (`\\ref`, `\\toprule`, `\\textbf`, `\\begin`).
   - **Self-Proving `result.json`:** Start from `/app/work/result_skeleton.json` so exact `case_id` and 100% of `output_contract` fields are populated. Keep every `manuscript_sections` value a plain non-empty string (`>= 30` chars, bullets joined with `\n`). Include `{fact, used_in, source, page_or_section, quote}` in `fact_source_mapping`, plus `related_work_grouping`, `gap_derivation`, and `contribution_evidence_map`. Set `status: "completed"` only when all required contract fields pass verification; otherwise `"partial"`.

### Step 4 — Build DOCX / Render Compact Previews & Verify (1 Compound Command)
```bash
# If clean refs exist and not yet copied: cp /app/work/verified_references.bib /app/output/references.bib
# If docx requested: python3 /skills/weekly-skill/scripts/build_docx.py --md /app/work/manuscript_src.md --out /app/output/manuscript.docx
# If preview needed OR docx/tex delivered: python3 /skills/weekly-skill/scripts/render_preview.py --source /app/output/<primary_file> --out-dir /app/output --prefix preview_page
python3 /skills/weekly-skill/scripts/verify_draft.py --input-dir /input --work-dir /app/work --output-dir /app/output
```

---

## Validation

`verify_draft.py` runs independent deterministic checks and writes `verification.checks` and `run_metrics` directly into `/app/output/result.json`:
1. Dynamic `output_contract` coverage, exact `case_id`, plain-string `manuscript_sections`, and `fact_source_mapping` depth.
2. Publication purity: zero meta-headers, zero schema-key heading leaks, zero embedded audit tables, zero `materials/...` paths, zero raw HTML/caret/LaTeX leaks, and single primary format compliance.
3. Anomaly & ghost-citation closure: zero ghost surnames in prose/tables, zero fake DOIs, zero cited distractors, honest `partial` status on `EMPTY_BIBLIOGRAPHY` / `MISSING_DATA_TBD`.
4. Reference coverage: all relevant verified references cited in prose and cleanly formatted without raw BibTeX keys.
5. Quantitative grounding (`/app/work/evidence_audit.json`): every extracted number/unit verified verbatim against raw `/input/` sources.
6. Unsupported-claim & table audit: flags `UNSUPPORTED_CLAIM` (untested properties, measured-vs-intent mismatch, unbounded novelty), `UNQUALIFIED_MISSING_EVIDENCE_REF`, and `UNSOURCED_TABLE_GRADE`.
7. Venue structure & previews: comparison table present (unless PRL/Nature integrated), PRL word/header rules, and valid compact (`< 2 MB`) PDF/PNG previews.

Fix every `ERROR` (plus any genuine `UNSUPPORTED_CLAIM`, `UNVERIFIED_NUMBERS_IN_PROSE`, or `UNCITED_RELEVANT_REFS_IN_PROSE` warning) in one surgical edit without reading `verify_draft.py` source code, re-render previews if prose changed, re-run `verify_draft.py`, and **stop immediately on `VERIFY_PASS`**.

---

## Failure Modes

| Symptom | Action |
| --- | --- |
| Bash returns `moved to background job <id>` | Call `job_output(id, wait=true)`; never launch a second ingest. |
| `PARTIAL_EXTRACTION` in Step 1 stdout | Run printed `--resume` command once if unfinished pages are primary manuscript; else draft and log pages in `uncertainty`. |
| `EMPTY_BIBLIOGRAPHY` or `MISSING_DATA_TBD` | Set `status: "partial"`, mark `[CITATION_NEEDED]` / `[MISSING_DATA]`, never fabricate. |
| `UNKNOWN_VENUE_OR_STYLE` | Use numbered `[1]` + BibTeX; state default in `uncertainty` & `version_and_boundaries`. |
| `REFERENCED_EVIDENCE_NOT_SUPPLIED` | Qualify cited label as `"of the full manuscript"` (`全文`) and record in `uncertainty`. |
| Cross-lingual input vs. target language | Draft in target language while keeping exact formulas, numbers, units, and citation metadata verbatim. |
| `verify_draft.py` reports `NEEDS_FIX` | Fix listed errors directly in 1 surgical `write_file` pass, rebuild `.docx`/preview if edited, re-verify once, stop on `VERIFY_PASS`. |

---

## Execution Budget & Safety

- Harness limits: `900 s` wall-clock, `64` model requests, `16,384` tokens/response, `60 s` default shell timeout (target **6–10 requests** total).
- Write valid primary deliverables and `/app/output/result.json` early (Step 3), run verification once (Step 4), and stop immediately upon `VERIFY_PASS` — never loop on micro-polishing.
