# Reusable Pre-Submission Self-Check Checklist

A standalone verification checklist for authors and Agents evaluating any drafted or revised **Introduction & Related Work** deliverable.

## 1. 立得住 — Grounded Research Background
- [ ] Opens directly with the concrete scientific/engineering bottleneck and quantitative stakes (ZERO hollow clichés such as *"近年来……受到广泛关注"* or *"In recent years... attracted widespread attention"*).
- [ ] Distinguishes established domain consensus, cited empirical findings, and author motivation/hypotheses.
- [ ] Grounded 100% in actual physical source files (`/input/materials/*`), overriding any erroneous metadata labels (`LABEL_MISMATCH`).

## 2. 分得清 — Taxonomic Related Work
- [ ] Organizes all relevant verified references into 2–4 explicit conceptual, methodological, or mechanistic axes (ZERO flat chronological paper-by-paper summaries).
- [ ] Compares prior routes along shared evaluation dimensions (**key finding + applicability condition + concrete limitation**).
- [ ] Includes a concise comparison matrix table (unless forbidden by target venue format, e.g., PRL compact Letter or Nature integrated Introduction).
- [ ] Eliminates verbatim numeric/sentence repetition across Introduction prose, Related Work narrative, and Comparison Table.
- [ ] Excludes off-topic distractor candidates from main prose and `references.bib`, documenting exclusions strictly inside `result.json`.

## 3. 说得实 — Deduced Research Gap
- [ ] Derives each research gap logically from specific limitations, unaddressed operating regimes, or reconciled contradictions across cited works.
- [ ] Never makes unsupported novelty claims (*"first in history"*, *"no prior work"*, *"universally state-of-the-art"*, *"100% conversion"*, *"zero accuracy loss"*).
- [ ] Preserves strict tense and evidence boundaries (e.g., retrospective vs. prospective clinical validity; NSFC completed pilot work `前期工作基础` vs. proposed future aims `拟开展研究内容`).

## 4. 对得上 — Aligned Contributions & Citation Integrity
- [ ] Lists 3–4 crisp, scope-bounded contributions mapped 1-to-1 to the deduced gaps and exact sections, figures, tables, or experimental data files.
- [ ] Every quantitative figure in prose matches raw source tables/PDFs verbatim (verified via `/app/work/evidence_audit.json`).
- [ ] Zero ghost citations, zero orphan numbered citations, zero fabricated DOIs/years/pages; PDF metadata overrides corrupted `.bib` metadata.
- [ ] Human-readable References list matches target venue style cleanly (numbered list `1.` for numbered styles; zero leaked raw BibTeX keys like `(yang2018ni)`).

## 5. Publication Purity, Visual Polish & Machine-Auditable Contract
- [ ] Manuscript deliverable (`.md`/`.tex`/`.docx`) contains camera-ready scholarly prose + References ONLY — zero embedded audit/revision logs, zero unrequested `audit_diff.md`/`screening_log.md` files under `/app/output/`.
- [ ] Clean typography: zero raw HTML `<sup>`/`<sub>` or raw LaTeX `$...$` leaks in Markdown; zero tables nested inside `>` blockquotes; crisp rendered PDF/PNG previews for every DOCX/LaTeX/diagram deliverable.
- [ ] `/app/output/result.json` satisfies exact `case_id`, 100% of dynamic `output_contract` keys (plain non-empty strings for `manuscript_sections`), concrete file/table pointers in `fact_source_mapping`, honest `status` (`"partial"` when blocked by empty bibliography or `[TBD]` data), and complete `uncertainty` / `change_records`.
- [ ] Independent verifier exited cleanly: `python3 /skills/weekly-skill/scripts/verify_draft.py --input-dir /input --work-dir /app/work --output-dir /app/output` -> `VERIFY_PASS`.
