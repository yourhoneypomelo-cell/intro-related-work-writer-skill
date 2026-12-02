# Reusable Output Templates & Schemas

## 1. Taxonomic Related Work Comparison Matrix (Adapt Columns to Discipline)

| Technical Route / Paradigm | Representative Works | Problem Setting & Evaluation Regime | Key Reported Finding | Applicability Conditions & Documented Limitations |
| --- | --- | --- | --- | --- |
| Route A | Author et al. (Year) [1] | Dataset / reactor / cohort / conditions | Quantified finding from source | Explicit bottleneck or boundary condition from source |
| Route B | Author et al. (Year) [2] | ... | ... | ... |
| **Ours (This Work)** | **This manuscript (Sec. X, Table Y)** | Exact evaluated conditions | Verified numbers strictly from input tables/figs | Honest scope boundary |

## 2. Evidence-Deduced Research Gap Chain

- **Premise 1 (from Route A [ref]):** Exact limitation documented in source.
- **Premise 2 (from Route B [ref]):** Exact complementary trade-off or unresolved contradiction across cited works.
- **Deduced Gap:** Precise scientific or engineering gap entailed by Premises 1-N (never an unsupported "first ever" assertion).
- **Bridge to This Work:** How the proposed method directly resolves the deduced gap under stated scope conditions.

## 3. Contribution-to-Evidence Alignment Ledger

| # | Contribution Claim (Scope-Bounded) | Supporting Manuscript Section / Table / Figure / File | Verified Quantitative Evidence |
| --- | --- | --- | --- |
| 1 | ... | Sec. X, Fig. Y | Exact values verbatim from source |
| 2 | ... | Table Z (`materials/data.csv`) | Exact baseline vs ours comparison |

## 4. Canonical `/app/output/result.json` Structure

> **Dynamic Contract Rule:** Always include `case_id` and **100% of fields** listed under `output_contract.required_top_level_fields` (and `required_artifacts`) from `/input/case.json`. Add any custom contract keys verbatim.

```json
{
  "case_id": "<exact case_id from /input/case.json>",
  "status": "completed | partial",
  "deliverables": ["intro_related_work.md", "references.bib"],
  "manuscript_sections": {
    "research_background": "<concise summary or full text>",
    "related_work": "<thematic synthesis summary or full text>",
    "research_gap": "<evidence-deduced gap chain>",
    "contributions": "<1-to-1 evidence-aligned contribution bullets>"
  },
  "fact_source_mapping": [
    {
      "claim": "<specific quantitative or mechanistic claim>",
      "source": "<exact file path + section/table/figure/citation key>",
      "evidence_type": "observed_data | cited_literature | author_hypothesis"
    }
  ],
  "citation_verification": [
    {
      "key": "<citation key>",
      "authors": "<verified authors>",
      "year": 2024,
      "venue": "<verified venue>",
      "doi": "<verified DOI or MISSING_METADATA>",
      "status": "verified | repaired_from_source | missing_fields_flagged | excluded_distractor | removed_ghost",
      "source_file": "<exact input file>"
    }
  ],
  "version_and_boundaries": {
    "target_venue": "<venue>",
    "citation_style": "<style>",
    "material_gaps": [],
    "needs_human_confirmation": []
  },
  "uncertainty": [
    "<explicit anomaly, OCR provenance, label mismatch, or missing metadata note>"
  ],
  "change_records": [
    {
      "action": "<drafted | restructured | repaired_citation | corrected_overclaim | screened_distractor | partial_scaffold>",
      "detail": "<exact before -> after or provenance record>"
    }
  ]
}
```
