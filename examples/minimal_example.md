# Minimal Worked Example (Synthetic Illustration Only)

> **NOTICE:** This file is a **minimal synthetic example** illustrating the Skill interface, commands, and expected artifact structure. It is **NOT** a prepared answer or formal evaluation case output.

## 1. Synthetic Input Layout (`/input/`)

- `/input/case.json`:
  ```json
  {
    "case_id": "EXAMPLE-001",
    "title": "Porous Carbon Adsorbents for Low-Concentration CO2 Capture",
    "domain_label": "Chemical Engineering",
    "target_venue": "Industrial & Engineering Chemistry Research",
    "citation_style": "ACS numbered superscript",
    "language": "en",
    "deliverable_format": "markdown_plus_bib",
    "needs_rendered_preview": false,
    "materials": [
      {"path": "materials/notes.md", "kind": "manuscript_notes"},
      {"path": "materials/refs.bib", "kind": "bibtex"}
    ],
    "output_contract": {
      "required_top_level_fields": [
        "case_id", "status", "deliverables", "manuscript_sections",
        "fact_source_mapping", "citation_verification",
        "version_and_boundaries", "uncertainty", "change_records"
      ]
    }
  }
  ```

## 2. Minimal Invocation Commands

```bash
# Step 1: Ingest all files (2-col PDF/tables/OCR/DOCX/CSV/BIB) & run anomaly radar + dynamic result_skeleton.json
python3 /skills/weekly-skill/scripts/ingest_case.py --input-dir /input --work-dir /app/work

# Step 2: Inspect compact (<6.8 KB) digests (/app/work/brief_and_anomalies.md, /app/work/references_catalog.md, /app/work/result_skeleton.json), then write deliverables + /app/output/result.json directly via write_file

# Step 3: (If DOCX or rendered preview needed) Generate DOCX and/or crisp PNG/PDF preview
python3 /skills/weekly-skill/scripts/build_docx.py --md /app/output/intro_related_work.md --out /app/output/manuscript.docx
python3 /skills/weekly-skill/scripts/render_preview.py --source /app/output/intro_related_work.md --out-dir /app/output --prefix preview_page

# Step 4: Run independent deterministic verification & quantitative claim-to-source audit (/app/work/evidence_audit.json)
python3 /skills/weekly-skill/scripts/verify_draft.py --input-dir /input --work-dir /app/work --output-dir /app/output
```

## 3. Illustrative Output Excerpt (`/app/output/result.json`, Synthetic Example)

```json
{
  "case_id": "EXAMPLE-001",
  "status": "completed",
  "deliverables": ["intro_related_work.md", "references.bib"],
  "manuscript_sections": {
    "research_background": "Direct capture from 400 ppm ambient air faces severe amine degradation and regeneration energy penalties^1.",
    "related_work": "Grouped into chemisorption amines^1 vs physisorption microporous carbons^2 with explicit humidity trade-off matrix.",
    "research_gap": "Amines suffer oxidative degradation^1 while bare carbons lose uptake under 60% RH^2.",
    "contributions": "Hydrophobic N-doped carbon achieves 1.92 mmol g^-1 at 400 ppm / 60% RH across 50 cycles (Table 1)."
  },
  "fact_source_mapping": [
    {"claim": "1.92 mmol g^-1 at 400 ppm and 60% RH over 50 cycles", "source": "materials/notes.md (Table 1)", "evidence_type": "observed_data"}
  ],
  "citation_verification": [
    {"key": "demo_amine2020", "status": "verified", "source_file": "materials/refs.bib"}
  ],
  "version_and_boundaries": {
    "target_venue": "Industrial & Engineering Chemistry Research",
    "citation_style": "ACS numbered superscript",
    "material_gaps": [],
    "needs_human_confirmation": []
  },
  "uncertainty": [],
  "change_records": [
    {"action": "illustrative_example_draft", "detail": "Synthetic example output only."}
  ]
}
```
