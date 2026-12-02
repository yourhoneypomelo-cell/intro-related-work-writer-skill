#!/usr/bin/env python3
"""Independent Post-Draft Verifier & Deterministic Claim-to-Source Evidence Auditor (Skill v5).

Validates /app/output/result.json and editable/rendered artifacts dynamically against ANY unseen
/input/case.json output_contract and /app/work/case_ledger.json.
Performs deterministic number-to-source and citation-to-source cross-verification, writing:
  - /app/work/evidence_audit.json (machine-auditable quantitative & citation binding ledger)
  - /app/work/verify_report.json  (structured PASS/NEEDS_FIX audit)
and prints a concise (<2,800 char) actionable checklist for a single surgical fix pass.
"""

from __future__ import annotations

import argparse
import json
import re
import time
from datetime import datetime, timezone
from pathlib import Path
from typing import Any


CLICHE_PATTERNS = [
    (r"近年来.{0,16}受到.{0,10}广泛关注", "Hollow Chinese cliché ('近年来...广泛关注')"),
    (r"in recent years,\s+.{0,80}(?:attracted|garnered|received)\s+widespread\s+attention", "Hollow English cliché ('In recent years... widespread attention')"),
    (r"has achieved tremendous success across every task", "Overbroad cliché opener"),
]

CHRONO_PATTERNS = [
    r"(?:In 20\d{2},\s+[A-Z][a-z]+ et al\.[^.\n]+\.\s*){3,}",
    r"(?:20\d{2}年[^\n。]+提出了[^\n。]+。\s*){3,}",
]

QUANT_CLAIM_RE = re.compile(
    r"(?<![A-Za-z0-9.])(\d+(?:\.\d+)?)\s*"
    r"(%|°C|℃|eV|meV|mV|kJ|MPa|GPa|kPa|nm|μm|µm|mA|kDa|fM|pM|nM|uM|µM|mM|mmol|wt\.?%|dB|pp|FPS|fps|Hz|kHz|MHz|hours?|hrs?|min|×|x\b)",
    flags=re.IGNORECASE,
)


def _extract_dynamic_contract(case_json: dict[str, Any], ledger: dict[str, Any]) -> tuple[list[str], list[str], list[str], str, bool]:
    norm = ledger.get("normalized_meta")
    if isinstance(norm, dict) and norm.get("required_top_level_fields"):
        return (
            list(norm["required_top_level_fields"]),
            list(norm.get("manuscript_section_keys") or []),
            list(norm.get("required_artifacts") or []),
            str(norm.get("deliverable_format") or ""),
            bool(norm.get("needs_preview")),
        )
    contract = case_json.get("output_contract")
    req_fields: list[str] = []
    ms_keys: list[str] = []
    req_artifacts: list[str] = []
    if isinstance(contract, dict):
        if isinstance(contract.get("required_top_level_fields"), list):
            req_fields = [str(x) for x in contract["required_top_level_fields"]]
        elif isinstance(contract.get("schema"), dict) and isinstance(contract["schema"].get("required"), list):
            req_fields = [str(x) for x in contract["schema"]["required"]]
        elif isinstance(contract.get("required"), list):
            req_fields = [str(x) for x in contract["required"]]
        elif isinstance(contract.get("required_outputs"), dict):
            req_fields = [str(k) for k in contract["required_outputs"].keys()]
        else:
            ignore = {"notes", "schema", "manuscript_section_keys", "required_artifacts", "required_top_level_fields", "flat_spec", "description"}
            req_fields = [str(k) for k in contract.keys() if k not in ignore]
        if isinstance(contract.get("manuscript_section_keys"), list):
            ms_keys = [str(x) for x in contract["manuscript_section_keys"]]
        if isinstance(contract.get("required_artifacts"), list):
            req_artifacts = [str(x) for x in contract["required_artifacts"]]
    if "case_id" not in req_fields:
        req_fields = ["case_id"] + req_fields
    return (
        req_fields,
        ms_keys,
        req_artifacts,
        str(case_json.get("deliverable_format") or ""),
        bool(case_json.get("needs_rendered_preview")),
    )


def _collect_prose(output_dir: Path, result_obj: dict[str, Any] | None) -> tuple[str, str]:
    prose_parts: list[str] = []
    for ext in ("*.md", "*.tex", "*.txt"):
        for f in sorted(output_dir.glob(ext)):
            if f.name.lower() in ("verify_report.md", "audit_log.md"):
                continue
            prose_parts.append(f.read_text(encoding="utf-8", errors="replace"))
    for f in sorted(output_dir.glob("*.docx")):
        try:
            import docx
            d = docx.Document(str(f))
            prose_parts.append("\n".join(p.text for p in d.paragraphs if p.text.strip()))
            for tbl in d.tables:
                for row in tbl.rows:
                    prose_parts.append(" | ".join(c.text.strip() for c in row.cells))
        except Exception:
            pass
    if not prose_parts and isinstance(result_obj, dict):
        ms = result_obj.get("manuscript_sections")
        if isinstance(ms, dict):
            prose_parts.append("\n\n".join(str(v) for v in ms.values()))
    prose = "\n\n".join(prose_parts).strip()
    extra = []
    for ext in ("*.bib", "*.csv"):
        for f in sorted(output_dir.glob(ext)):
            extra.append(f.read_text(encoding="utf-8", errors="replace"))
    combined = "\n\n".join([prose] + extra + ([json.dumps(result_obj, ensure_ascii=False)] if result_obj else []))
    return prose, combined


def _strip_tables_and_refs(prose: str) -> str:
    """Remove Markdown pipe tables, LaTeX tabulars, and References tail for clean prose-only checks (C5, C11)."""
    s = re.sub(r"\\begin\{tabular\*?\}.*?\\end\{tabular\*?\}", " ", prose, flags=re.DOTALL)
    s = re.split(r"(?:^|\n)(?:#{1,3}\s*(?:References|参考文献)\b|\\begin\{thebibliography\}|\\bibliography\{)", s, maxsplit=1, flags=re.IGNORECASE)[0]
    lines = [ln for ln in s.splitlines() if not (ln.strip().startswith("|") and ln.strip().endswith("|"))]
    return "\n".join(lines)


def _audit_unsupported_claims(prose: str, own_data: str) -> list[str]:
    """C5 / S1+S2: Flag unsupported property/novelty/measured-condition claims about THIS work."""
    if not own_data.strip():
        return []
    own_low = own_data.lower()
    body = _strip_tables_and_refs(prose)
    # Split into sentences cleanly across English & Chinese
    sents = re.split(r"(?<=[.!?。！？])\s+|\n+", body)
    self_re = re.compile(r"\b(?:we|our|this\s+work|this\s+study|this\s+paper|present\s+work|here,?\s+we)\b|本文|我们|本研究|本工作|本论文", flags=re.IGNORECASE)
    gap_promise_re = re.compile(r"\b(?:no\s+reported|no\s+existing|none\s+combines|open\s+challenge|remains\s+unaddressed|to\s+close\s+this\s+gap)\b|尚未同时实现|现有研究均未", flags=re.IGNORECASE)
    hedge_re = re.compile(
        r"\b(?:not\s+evaluated|not\s+tested|untested|without\s+evaluating|remains\s+to\s+be|not\s+yet|limitation|boundar|future\s+work|was\s+not\s+measured|were\s+not\s+evaluated)\b|未评估|未测试|尚未|局限|边界|待验证",
        flags=re.IGNORECASE,
    )
    bounded_nov_re = re.compile(
        r"\b(?:among\s+the\s+(?:cited|supplied|reviewed)|in\s+the\s+(?:cited|supplied)|to\s+the\s+best\s+of\s+the\s+supplied)\b|所引文献|所提供文献",
        flags=re.IGNORECASE,
    )
    # Check if own_data reports healing at >= 30 C without a 20-25 C healing measurement (S2 design-intent vs measured-value)
    has_elevated_heal = bool(re.search(r"heal\w*[^.\n]{0,40}\b(?:3[0-9]|[4-9]\d|1\d{2})\s*°?\s*c\b", own_low))
    has_rt_measured = bool(re.search(r"heal\w*[^.\n]{0,40}\b(?:2[0-5]\s*°?\s*c|at\s+room\s+temperature[^.\n]{0,30}\d+(?:\.\d+)?%)", own_low))

    prop_rules = [
        (
            "hydrolytic/moisture stability",
            re.compile(r"\b(?:hydrolyt\w*\s+(?:robust|stab\w*|resistan\w*)|moisture[- ]resistan\w*|water[- ]resistan\w*|humid\w*[- ](?:robust|stab\w*))\b|耐水解|抗湿稳定", flags=re.IGNORECASE),
            re.compile(r"hydroly|humid|moisture|water[- ]resistan|水解|耐湿", flags=re.IGNORECASE),
        ),
        (
            "clinical/in-vivo validation",
            re.compile(r"\b(?:prospective\s+clinical|clinical\s+trial|in\s+vivo\s+validat\w*)\b|前瞻性临床|体内验证", flags=re.IGNORECASE),
            re.compile(r"prospective|clinical\s+trial|in\s+vivo|前瞻性|体内", flags=re.IGNORECASE),
        ),
        (
            "unbounded novelty",
            re.compile(r"(?<!^)(?:\b(?:the\s+first\s+to|first\s+ever|first\s+in\s+history|no\s+prior\s+(?:work|study|system|method)|for\s+the\s+first\s+time)\b|首次实现|尚无研究)", flags=re.IGNORECASE),
            None,
        ),
    ]

    hits: list[str] = []
    seen_keys: set[tuple[str, str]] = set()
    for raw_s in sents:
        s = raw_s.strip()
        if len(s) < 20 or s.startswith("#") or hedge_re.search(s):
            continue
        is_self = bool(self_re.search(s))
        is_gap_promise = bool(gap_promise_re.search(s))
        if not (is_self or is_gap_promise):
            continue
        # S2: room-temperature healing claimed as result when own_data only measures >=30 C healing
        if is_self and re.search(r"\b(?:room[- ]temperature\s+(?:self-)?heal\w*|heal\w*\s+at\s+room\s+temperature)\b|室温自修复", s, flags=re.IGNORECASE):
            if has_elevated_heal and not has_rt_measured:
                snip = s[:140]
                if ("rt_heal", snip) not in seen_keys:
                    seen_keys.add(("rt_heal", snip))
                    hits.append(f"UNSUPPORTED_CLAIM [room-temperature healing vs measured >=30°C]: '{snip}'")
        for label, claim_re, backing_re in prop_rules:
            if not claim_re.search(s):
                continue
            if label == "unbounded novelty":
                if not is_self or bounded_nov_re.search(s):
                    continue
                snip = s[:140]
                if (label, snip) not in seen_keys:
                    seen_keys.add((label, snip))
                    hits.append(f"UNSUPPORTED_CLAIM [unbounded novelty — bound to cited literature]: '{snip}'")
            elif backing_re is not None and not backing_re.search(own_low):
                snip = s[:140]
                if (label, snip) not in seen_keys:
                    seen_keys.add((label, snip))
                    hits.append(f"UNSUPPORTED_CLAIM [{label} absent from own data]: '{snip}'")
        if len(hits) >= 5:
            break
    return hits


def _audit_unsourced_table_grades(prose: str, raw_corpus: str) -> list[str]:
    """C10: Flag bare qualitative grade cells (Low/High/Slow/Fast/Good/Poor/高/低) not present in inputs."""
    raw_low = raw_corpus.lower()
    grade_re = re.compile(r"^(low|high|slow|fast|good|poor|strong|weak|moderate|高|低|快|慢|强|弱)(?:\s*\([^)]{1,40}\))?$", flags=re.IGNORECASE)
    hits: list[str] = []
    in_tbl = False
    row_idx = 0
    for ln in prose.splitlines():
        s = ln.strip()
        if s.startswith("|") and s.endswith("|"):
            cells = [c.strip() for c in s.strip("|").split("|")]
            if all(re.match(r"^:?-{2,}:?$", c) for c in cells if c):
                continue
            if not in_tbl:
                in_tbl = True
                row_idx = 0
                continue
            row_idx += 1
            if cells and re.search(r"this\s+work|ours|本文|本工作", cells[0], flags=re.IGNORECASE):
                continue
            for cell in cells[1:]:
                clean_c = re.sub(r"[*_`]", "", cell).strip()
                gm = grade_re.match(clean_c)
                if gm:
                    word = gm.group(1).lower()
                    # Only flag if the entire qualitative grade phrase with parenthetical isn't grounded
                    if len(clean_c) > len(word) and clean_c.lower() not in raw_low:
                        hits.append(f"'{clean_c}' (row '{cells[0][:30]}')")
        else:
            in_tbl = False
    return hits[:3]


def _audit_quantitative_claims(prose: str, raw_corpus: str) -> dict[str, Any]:
    """Deterministic number-to-source cross-verifier: checks every quantitative metric in prose against raw inputs."""
    raw_low = raw_corpus.lower()
    # Strip ONLY true integer thousands separators (e.g., 1,450 -> 1450) — NEVER merge CSV decimals like 88.4,164!
    corpus_thousands = re.sub(r"(?<![.\d])\b(\d{1,3}(?:,\d{3})+)\b", lambda m: m.group(1).replace(",", ""), raw_low)
    verified: list[dict[str, str]] = []
    unverified: list[dict[str, str]] = []
    seen: set[str] = set()
    for m in QUANT_CLAIM_RE.finditer(prose):
        num = m.group(1)
        unit = m.group(2)
        claim = f"{num} {unit}".strip()
        key = f"{num}|{unit.lower()}"
        if key in seen:
            continue
        seen.add(key)
        # Skip trivial small integers like 1x, 2x, 3 min unless decimal or >= 10
        if "." not in num and len(num) <= 1 and unit.lower() in ("x", "×", "h", "min"):
            continue
        ctx = prose[max(0, m.start() - 35): min(len(prose), m.end() + 35)].replace("\n", " ").strip()
        num_pat = rf"(?<![\d.]){re.escape(num)}(?![\d.])"
        if re.search(num_pat, raw_low) or re.search(num_pat, corpus_thousands):
            verified.append({"claim": claim, "context": ctx})
        else:
            unverified.append({"claim": claim, "context": ctx})
    return {
        "verified_quantitative_claims": verified[:50],
        "unverified_quantitative_claims": unverified[:20],
        "verified_count": len(verified),
        "unverified_count": len(unverified),
    }


def verify_output(input_dir: Path, work_dir: Path, output_dir: Path) -> dict[str, Any]:
    cj_path = input_dir / "case.json"
    try:
        case_json = json.loads(cj_path.read_text(encoding="utf-8")) if cj_path.exists() else {}
        if not isinstance(case_json, dict):
            case_json = {}
    except Exception:
        case_json = {}
    ledger_path = work_dir / "case_ledger.json"
    ledger = json.loads(ledger_path.read_text(encoding="utf-8")) if ledger_path.exists() else {}

    req_fields, ms_keys, req_artifacts, fmt, needs_preview = _extract_dynamic_contract(case_json, ledger)
    expected_cid = str(case_json.get("case_id") or case_json.get("id") or ledger.get("case_id") or "")

    errors: list[str] = []
    warnings: list[str] = []
    passed: list[str] = []

    rj_path = output_dir / "result.json"
    result_obj: dict[str, Any] | None = None
    if not rj_path.exists():
        errors.append("MISSING_RESULT_JSON: /app/output/result.json does not exist.")
    else:
        try:
            result_obj = json.loads(rj_path.read_text(encoding="utf-8"))
            if not isinstance(result_obj, dict):
                errors.append("INVALID_RESULT_JSON: root must be a JSON object.")
                result_obj = None
            else:
                passed.append("result.json is valid UTF-8 JSON")
        except Exception as e:
            errors.append(f"INVALID_RESULT_JSON: {e}")

    if result_obj is not None:
        if expected_cid and result_obj.get("case_id") != expected_cid:
            errors.append(f"CASE_ID_MISMATCH: expected {expected_cid!r}, got {result_obj.get('case_id')!r}")
        missing = [f for f in req_fields if f not in result_obj or result_obj[f] is None]
        if missing:
            errors.append(f"MISSING_CONTRACT_FIELDS: add {missing} to result.json")
        else:
            passed.append(f"All {len(req_fields)} dynamic output_contract fields present")

        # Validate manuscript_sections ONLY when manuscript_sections is part of the contract!
        if "manuscript_sections" in req_fields or "manuscript_sections" in result_obj:
            ms = result_obj.get("manuscript_sections")
            req_ms_keys = ms_keys or ["research_background", "related_work", "research_gap", "contributions"]
            if not isinstance(ms, dict):
                errors.append("INVALID_MANUSCRIPT_SECTIONS: result.json.manuscript_sections must be a JSON object mapping section keys to plain prose strings.")
            else:
                for k in req_ms_keys:
                    val = ms.get(k)
                    if not isinstance(val, str):
                        errors.append(
                            f"NON_STRING_SECTION: manuscript_sections.{k} is {type(val).__name__}; MUST be a plain non-empty JSON string (join bullets with '\\n', never a list or nested object)!"
                        )
                    elif len(val.strip()) < 25:
                        errors.append(f"THIN_SECTION: manuscript_sections.{k} is too short ({len(val.strip())} chars < 25)")
                # Cross-section verbatim redundancy check
                bg_txt = str(ms.get("research_background", "")).lower()
                rw_txt = str(ms.get("related_work", "")).lower()
                bg_w = re.findall(r"[a-z0-9]+|[\u4e00-\u9fff]", bg_txt)
                rw_w = re.findall(r"[a-z0-9]+|[\u4e00-\u9fff]", rw_txt)
                if len(bg_w) >= 30 and len(rw_w) >= 30:
                    bg_ng = set(tuple(bg_w[i:i + 6]) for i in range(len(bg_w) - 5))
                    rw_ng = set(tuple(rw_w[i:i + 6]) for i in range(len(rw_w) - 5))
                    ov = len(bg_ng & rw_ng) / max(1, min(len(bg_ng), len(rw_ng)))
                    if ov > 0.25:
                        warnings.append(f"CROSS_SECTION_REDUNDANCY: {ov:.0%} verbatim 6-gram overlap between research_background and related_work — de-duplicate to maximize concision.")
                # Quantitative echo checks (prevent 3-4x numeric duplication across Intro/RW/Contributions!)
                ct_txt = str(ms.get("contributions", "")).lower()
                bg_nums = set(re.findall(r"\b\d+\.\d+\b|\b\d{2,}\s*(?:%|ma|fps|db|ev|kj|mpa|kda|nm|fm|h)\b", bg_txt))
                rw_nums = set(re.findall(r"\b\d+\.\d+\b|\b\d{2,}\s*(?:%|ma|fps|db|ev|kj|mpa|kda|nm|fm|h)\b", rw_txt))
                ct_nums = set(re.findall(r"\b\d+\.\d+\b|\b\d{2,}\s*(?:%|ma|fps|db|ev|kj|mpa|kda|nm|fm|h)\b", ct_txt))
                echo_bg_ct = sorted(bg_nums & ct_nums)
                if len(echo_bg_ct) >= 4:
                    warnings.append(
                        f"QUANTITATIVE_ECHO: {len(echo_bg_ct)} numbers {echo_bg_ct[:6]} appear in BOTH research_background and contributions — state dense numbers once and cross-reference Table 1/Sec. 1."
                    )
                echo_bg_rw = sorted(bg_nums & rw_nums)
                if len(echo_bg_rw) >= 4:
                    warnings.append(
                        f"INTRO_RW_NUMBER_DUPLICATION: {len(echo_bg_rw)} numbers {echo_bg_rw[:6]} repeat in BOTH research_background and related_work — keep Intro conceptual and let Table 1/Sec. 2 own per-paper numbers."
                    )

        # Validate non-empty custom contract keys
        std_keys = {"case_id", "status", "deliverables", "manuscript_sections", "fact_source_mapping", "citation_verification", "version_and_boundaries", "uncertainty", "change_records"}
        for ck in req_fields:
            if ck not in std_keys and ck in result_obj:
                val_s = json.dumps(result_obj[ck], ensure_ascii=False)
                if len(val_s) < 30 or "<POPULATE" in val_s:
                    errors.append(f"THIN_CUSTOM_CONTRACT_FIELD: custom contract field '{ck}' must be substantively populated")

        if "fact_source_mapping" in req_fields:
            fsm = result_obj.get("fact_source_mapping")
            if not fsm:
                errors.append("EMPTY_TRACEABILITY: fact_source_mapping must map concrete facts/numbers to input files")
            else:
                fsm_str = json.dumps(fsm, ensure_ascii=False)
                if not re.search(r"\.(?:pdf|csv|json|md|docx|bib|tex|png)|table\s*\d|fig\.?\s*\d|sec\.?\s*\d|表\s*\d|图\s*\d", fsm_str, flags=re.IGNORECASE):
                    warnings.append("SHALLOW_TRACEABILITY: include concrete input filenames / Table / Fig pointers in fact_source_mapping")
        if "change_records" in req_fields and not result_obj.get("change_records"):
            warnings.append("EMPTY_CHANGE_RECORDS: record drafting/revision/audit actions in change_records")

    # Guard against unrequested audit/diff/screening .md files polluting /app/output/
    req_art_set = {Path(a).name.lower() for a in req_artifacts}
    for md_f in sorted(output_dir.glob("*.md")):
        nm = md_f.name.lower()
        if nm not in req_art_set and any(tok in nm for tok in ("audit", "diff", "screening", "revision", "changelog", "log")):
            errors.append(
                f"UNREQUESTED_AUDIT_FILE: remove '{md_f.name}' from /app/output/ — keep /app/output/ manuscript-pure and record all diffs/exclusions/audits strictly inside result.json."
            )

    prose, combined = _collect_prose(output_dir, result_obj)
    if len(prose) < 300:
        errors.append(f"PROSE_TOO_SHORT: delivered manuscript prose is only {len(prose)} chars")

    # Guard against mangled JSON-escaped LaTeX control sequences (\r+ef{, \t+oprule, \t+extbf, \b+egin) in .tex files
    for tf in sorted(output_dir.glob("*.tex")):
        t_raw = tf.read_text(encoding="utf-8", errors="replace")
        bad_esc = []
        if re.search(r"(?:\r|\n|\s)ef\{", t_raw):
            bad_esc.append("\\ref -> ef{")
        if "\toprule" in t_raw or "\text" in t_raw or "\tabular" in t_raw:
            bad_esc.append("\\t* -> TAB+...")
        if "\x08egin" in t_raw or "\x08ottomrule" in t_raw:
            bad_esc.append("\\b* -> BS+...")
        if bad_esc:
            errors.append(
                f"MANGLED_LATEX_ESCAPE in {tf.name}: {bad_esc} (JSON unescaped backslash corrupted LaTeX command — rewrite with proper '\\\\ref', '\\\\toprule', '\\\\textbf', '\\\\begin'!)"
            )

    # Guard against unresolved [CITATION_NEEDED] placeholders or internal repo paths in completed camera-ready prose!
    anom_codes_early = {a["code"] for a in ledger.get("anomalies", [])}
    if not (anom_codes_early & {"EMPTY_BIBLIOGRAPHY", "GHOST_CITATION_IN_DRAFT", "ORPHAN_NUMBERED_CITATION"}):
        cn_hits = re.findall(r"\[CITATION_NEEDED[^\]]*\]", prose, flags=re.IGNORECASE)
        if cn_hits:
            errors.append(
                f"UNRESOLVED_PLACEHOLDER_IN_PROSE: found {len(cn_hits)} '[CITATION_NEEDED]' placeholder(s) even though a valid bibliography exists! "
                "Bind claims to verified sources or phrase synthesis explicitly as author analysis; do NOT leave placeholders in completed prose."
            )
    if "LABEL_MISMATCH" not in anom_codes_early:
        if re.search(r"(?<![A-Za-z0-9_])(?:/input/)?materials/[a-zA-Z0-9_.\-/]+", prose):
            errors.append(
                "INTERNAL_PATH_IN_MANUSCRIPT: remove internal repository paths ('materials/...') from camera-ready manuscript prose/table footnotes and keep all file pointers strictly inside result.json.fact_source_mapping."
            )

    # Guard against embedded audit/revision logs, schema-key heading leaks & raw markup leaks in camera-ready manuscript prose
    if re.search(r"^#{1,3}\s*(?:Audit|Revision|Change|Diff|Screening|Verification)\s*(?:Log|Table|Notes|Summary)", prose, flags=re.MULTILINE | re.IGNORECASE):
        errors.append(
            "AUDIT_SECTION_IN_MANUSCRIPT: remove embedded Audit/Revision/Screening section from manuscript prose and move all audit records to result.json.change_records."
        )
    if re.search(r"^#{1,4}[^\n]*\b(?:research_background|related_work|research_gap|contributions)\b", prose, flags=re.MULTILINE):
        errors.append(
            "SCHEMA_KEY_LEAK_IN_HEADING: remove internal JSON schema tags (research_background/related_work/research_gap/contributions) from manuscript headings."
        )
    if re.search(r"^>\s*\|.+\|\s*$", prose, flags=re.MULTILINE):
        errors.append("BLOCKQUOTE_NESTED_TABLE: move Markdown table outside '>' blockquote so it renders cleanly as a table.")
    if list(output_dir.glob("*.md")) and not list(output_dir.glob("*.tex")):
        if re.search(r"</?(?:sup|sub)>", prose, flags=re.IGNORECASE):
            errors.append("RAW_HTML_IN_MD: replace raw <sup>/<sub> tags with Unicode superscripts/subscripts (¹, ², ⁻², ₂) in Markdown.")
        if re.search(r"\^\d+(?:[,\-–]\s*\d+)*\^|\^\[\d+(?:[,\-–]\s*\d+)*\]", prose):
            errors.append("RAW_CARET_SUPERSCRIPT_IN_MD: replace raw '^1^' or '^[1]' caret markup with clean Unicode superscripts (¹, ², ³) or venue bracket citations [1].")
        if re.search(r"(?<!\$)\$(?!\s|\d[\d,.]*(?:\s|$))[^$\n]*(?:\\[a-zA-Z]+|[A-Za-z][_^][A-Za-z0-9{]+)[^$\n]*\$(?!\$)", prose):
            errors.append("RAW_LATEX_MATH_IN_MD: replace raw $...$ LaTeX math (e.g. $T_m$, $\\Delta T_m$) with clean Unicode symbols (ΔTₘ, Tₘ, λ, ℓ₁, ×, →, ≤, ≥, ±) in Markdown.")
    # C7: Guard against manuscript meta-header (En & Zh, including bold **目标期刊**： / 引用规范：) -> hard ERROR!
    top_lines = "\n".join(prose.splitlines()[:15])
    meta_pat = (
        r"^\s*(?:>\s*)?\*{0,2}(?:Citation\s+style|引用格式|引用规范)\*{0,2}\s*[:：]"
        if "LABEL_MISMATCH" in anom_codes_early
        else r"^\s*(?:>\s*)?\*{0,2}(?:Target\s+venue|Citation\s+style|目标期刊|引用格式|引用规范)\*{0,2}\s*[:：]"
    )
    if re.search(meta_pat, top_lines, flags=re.MULTILINE | re.IGNORECASE):
        errors.append("META_HEADER_IN_MANUSCRIPT: remove 'Target venue / Citation style / 目标期刊 / 引用格式 / 引用规范' meta-header lines from manuscript body (keep metadata strictly in result.json).")
    if re.search(r"^#{1,3}\s*(?:References|参考文献)\s*[（(].+[）)]\s*$", prose, flags=re.MULTILINE | re.IGNORECASE):
        warnings.append("ANNOTATED_REF_HEADING: use clean '## References' or '## 参考文献' without parenthetical style notes.")
    dup_m = re.search(r"\b([a-zA-Z]{4,})\s+\1\b", prose, flags=re.IGNORECASE)
    if dup_m and dup_m.group(1).lower() not in ("that", "had"):
        warnings.append(f"DUPLICATE_WORD_TYPO: repeated word '{dup_m.group(0)}' detected in prose — clean typo.")
    sup_unit = re.search(r"(?:µm|μm|mm|nm|kg|mg|mA|mV|eV)[¹²³⁴⁵⁶⁷⁸⁹](?!\s*[\d])", prose)
    if sup_unit:
        warnings.append(
            f"SUPERSCRIPT_UNIT_COLLISION: '{sup_unit.group(0)}' puts a superscript directly after a unit symbol (easily misread as an exponent like µm²!) — place citation superscript after punctuation or a text word."
        )

    # C11: Physical manuscript cross-section numeric duplication guard (prose ONLY — strip Markdown/LaTeX tables first so Table 1 'This work' row never triggers a false alarm!)
    prose_no_tables = _strip_tables_and_refs(prose)
    sec_splits = re.split(r"(?m)^(?:##\s+|\\section\*?\{)", prose_no_tables)
    if len(sec_splits) >= 3:
        s1_nums = set(re.findall(r"\b\d+\.\d+\b|\b\d{2,}\s*(?:%|ma|fps|db|ev|kj|mpa|kda|nm|fm|h|℃|°c)\b", sec_splits[1].lower()))
        s2_nums = set(re.findall(r"\b\d+\.\d+\b|\b\d{2,}\s*(?:%|ma|fps|db|ev|kj|mpa|kda|nm|fm|h|℃|°c)\b", sec_splits[2].lower()))
        dup_sec_nums = sorted(s1_nums & s2_nums)
        if len(dup_sec_nums) >= 5:
            warnings.append(
                f"PROSE_NUMBER_DUPLICATION: {len(dup_sec_nums)} numbers {dup_sec_nums[:6]} repeat verbatim across Sec. 1 and Sec. 2 prose (outside tables) — keep Sec. 1 conceptual and let Table 1 / Sec. 2 own per-paper metrics."
            )

    # Required deliverable formats, single-primary-format guard & visual previews
    tex_files = list(output_dir.glob("*.tex"))
    md_files = [f for f in output_dir.glob("*.md") if f.name.lower() not in ("verify_report.md", "audit_log.md")]
    if "docx" in fmt and not list(output_dir.glob("*.docx")):
        errors.append("MISSING_DOCX: task requests editable .docx (use scripts/build_docx.py)")
    if "latex" in fmt and not tex_files:
        errors.append("MISSING_TEX: task requests editable .tex artifact")
    if ("latex" in fmt or "tex" in fmt) and tex_files and md_files and not any(a.endswith(".md") for a in req_artifacts):
        errors.append(
            f"DUPLICATE_PRIMARY_MANUSCRIPT: LaTeX (.tex) is requested, so remove duplicate Markdown file(s) {[f.name for f in md_files]} from /app/output/ (deliver ONLY the .tex manuscript + .bib + previews + result.json)!"
        )
    for art in req_artifacts:
        if not (output_dir / art).exists():
            errors.append(f"MISSING_REQUIRED_ARTIFACT: {art} not found in {output_dir}")
    if needs_preview or any(k in fmt for k in ("docx", "latex", "tex")) or list(output_dir.glob("*.docx")) or list(output_dir.glob("*.tex")):
        imgs = [p for p in list(output_dir.glob("*.png")) + list(output_dir.glob("*.pdf")) if p.stat().st_size >= 2048]
        if not imgs:
            errors.append("MISSING_RENDERED_PREVIEW: run scripts/render_preview.py to generate compact PNG/PDF preview under /app/output/ for every DOCX/LaTeX or preview-required deliverable")
        else:
            passed.append(f"Rendered preview(s) verified: {[p.name for p in imgs]}")

    # Guard against input-meta phrasing & raw [MISSING_METADATA] bracket leaks in camera-ready prose/references
    if re.search(r"\b(?:the\s+(?:provided|supplied)\s+(?:materials|files|inputs)\s+do\s+not\s+report|based\s+on\s+the\s+provided\s+input\s+files)\b|所提供(?:的)?(?:材料|输入文件)未报道", prose, flags=re.IGNORECASE):
        errors.append("META_PHRASING_IN_PROSE: replace input-meta phrasing ('the provided materials do not report...') with authentic literature-grounded gap prose.")
    if re.search(r"\[[^\]]*MISSING_METADATA[^\]]*\]", prose, flags=re.IGNORECASE):
        warnings.append("MISSING_METADATA_BRACKET_IN_PROSE: omit ugly '[MISSING_METADATA]' brackets in human-readable References and record missing volume/pages cleanly in result.json.uncertainty.")

    # Cliché & chronological checks
    for pat, label in CLICHE_PATTERNS:
        if re.search(pat, prose, flags=re.IGNORECASE):
            errors.append(f"CLICHE_DETECTED: {label} — replace with concrete domain bottleneck")
    for pat in CHRONO_PATTERNS:
        if re.search(pat, prose):
            errors.append("CHRONOLOGICAL_LIST: flat paper-by-paper chronological summary detected — regroup thematically")

    # Venue structural checks + comparison matrix check
    norm_meta = ledger.get("normalized_meta") or {}
    venue_low = str(norm_meta.get("venue") or case_json.get("target_venue") or case_json.get("target_journal") or "").lower()
    obj_low = str(norm_meta.get("objective") or case_json.get("task_objective") or "").lower()
    is_prl = "physical review letters" in venue_low or "(prl)" in venue_low
    is_nature_int = "nature energy" in venue_low or ("nature" in venue_low and "integrated" in obj_low)
    if is_prl:
        # Compute clean body word count (strip LaTeX preamble & bibliography tail)
        prl_body = prose
        m_doc = re.search(r"\\begin\{document\}(.*)\\end\{document\}", prl_body, flags=re.DOTALL)
        if m_doc:
            prl_body = m_doc.group(1)
        prl_body = re.split(r"(?:^|\n)(?:#{1,3}\s*References|\\begin\{thebibliography\}|\\bibliography\{)", prl_body, maxsplit=1, flags=re.IGNORECASE)[0]
        prl_body = re.sub(r"\\[a-zA-Z]+\*?(?:\[[^\]]*\])?(?:\{[^}]*\})?", " ", prl_body)
        wc_body = len(re.findall(r"\b[A-Za-z0-9]+\b", prl_body))
        wc_total = len(re.findall(r"\b\w+\b", prose))
        if wc_body > 700 or wc_total > 850:
            errors.append(
                f"PRL_WORD_BUDGET_EXCEEDED: body={wc_body} words (total={wc_total}); compact PRL Letter MUST be ~450-650 words body (<=700 words) in ONE format only!"
            )
        elif wc_body < 350:
            warnings.append(f"PRL_WORD_BUDGET_LOW: body is {wc_body} words (target ~450-650 words)")
        if re.search(r"^#{1,3}\s+|\\section\*?\{", prose, flags=re.MULTILINE):
            errors.append(
                "PRL_NO_SECTION_HEADERS: compact PRL Letter must be a continuous single-flow text with ZERO '#', '##', '\\section{}', or '## References' headings (end cleanly with bare numbered refs or \\bibliography{})."
            )
    elif is_nature_int:
        if re.search(r"^#{1,3}\s+(?:\d+\.?\s*)?Related Work", prose, flags=re.MULTILINE | re.IGNORECASE):
            errors.append("NATURE_FORMAT: weave Related Work into cohesive Introduction paragraphs without standalone 'Related Work' heading")
    elif ledger.get("canonical_references"):
        has_docx_tbl = False
        for df in output_dir.glob("*.docx"):
            try:
                import docx
                if len(docx.Document(str(df)).tables) > 0:
                    has_docx_tbl = True
                    break
            except Exception:
                pass
        has_tbl = (
            bool(re.search(r"^\|.+\|\s*\n\|[\s:\-|]+\|", prose, flags=re.MULTILINE))
            or ("\\begin{tabular" in prose)
            or bool(list(output_dir.glob("*.csv")))
            or has_docx_tbl
        )
        if not has_tbl:
            errors.append("MISSING_COMPARISON_TABLE: add a concise Markdown/LaTeX/DOCX comparison table comparing prior routes on shared dimensions (with a 'This work' row).")

    # Anomaly resolution & honest status boundary verification
    anomalies = ledger.get("anomalies", [])
    anom_codes = {a["code"] for a in anomalies}
    comb_low = combined.lower()
    prose_low = prose.lower()

    if result_obj is not None:
        status_val = str(result_obj.get("status", "")).lower()
        must_be_partial = bool(anom_codes & {"EMPTY_BIBLIOGRAPHY", "MISSING_DATA_TBD"})
        if must_be_partial and "partial" not in status_val:
            errors.append("STATUS_SHOULD_BE_PARTIAL: set status='partial' because EMPTY_BIBLIOGRAPHY or MISSING_DATA_TBD blocks completion")
        elif not must_be_partial and "partial" in status_val:
            # Advisory warning (not hard override) on unseen cases unless no blocking gap is documented
            warnings.append(
                "CHECK_PARTIAL_STATUS: core materials and references appear complete (no EMPTY_BIBLIOGRAPHY or MISSING_DATA_TBD); "
                "use status='completed' unless a genuine blocking input gap prevents completion."
            )

    for a in anomalies:
        code = a["code"]
        if code == "EMPTY_BIBLIOGRAPHY":
            fake_hits = re.findall(r"(?:10\.\d{4,9}/\S+|\[\d+\]|\\cite[pt]?\{[^}]+\}|\([A-Z][a-z]+ et al\.,\s*20\d{2}\)|（[\u4e00-\u9fff]{2,4}等[，,]\s*20\d{2}）)", prose)
            if fake_hits:
                errors.append(f"FABRICATED_CITATION_ON_EMPTY_BIB: remove invented citations {fake_hits[:4]} and use [CITATION_NEEDED]")
        elif code == "LABEL_MISMATCH":
            if not any(w in comb_low for w in ("mismatch", "erroneous", "wrong", "anomaly", "conflict", "标签")):
                errors.append("UNLOGGED_LABEL_MISMATCH: document the case.json metadata mismatch explicitly in uncertainty & change_records")
            raw_title = str(case_json.get("title", "")).strip()
            if raw_title and re.search(rf"^#\s+{re.escape(raw_title)}\s*$", prose, flags=re.MULTILINE | re.IGNORECASE):
                errors.append(f"ERRONEOUS_TITLE_AS_H1: replace erroneous case.json title '{raw_title}' with the true source-derived title as H1")
        elif code == "GHOST_CITATION_IN_DRAFT":
            m = re.search(r"cites '([A-Z][a-z]+)", a["detail"])
            if m:
                surname = m.group(1).lower()
                # C6: ZERO tolerance for ghost surnames anywhere in camera-ready manuscript prose or embedded audit tables!
                if re.search(rf"\b{re.escape(surname)}\b", prose_low):
                    errors.append(
                        f"UNREMOVED_GHOST_CITATION: ghost surname '{surname}' still appears in manuscript prose/table! "
                        "Remove ALL ghost citations AND any ghost-removal audit tables from manuscript files — log removals strictly inside result.json."
                    )
        elif code == "SUSPICIOUS_DOI":
            if "fake" in prose_low:
                errors.append("FAKE_DOI_REMAINING: remove fabricated DOI containing 'fake' from deliverable prose/bib")
        elif code == "LOW_RELEVANCE_CANDIDATES":
            for dk in re.findall(r"([a-zA-Z0-9_]+)\s*\(", a["detail"]):
                if len(dk) >= 6 and dk.lower() in prose_low:
                    errors.append(f"DISTRACTOR_IN_MANUSCRIPT: off-topic candidate '{dk}' appears in manuscript prose — remove from prose and log exclusion only in result.json!")
        elif code == "OVERCLAIM_OR_FALSE_NOVELTY_RISK":
            for bad_pat, lbl in [
                (r"universally\s+state-of-the-art|all\s+6\s+high-resolution", "all-benchmarks SOTA overclaim"),
                (r"zero\s+accuracy\s+loss", "zero accuracy loss overclaim"),
                (r"100%\s+conversion\s+and\s+100%", "100%/100% overclaim"),
                (r"500\s*hours?\s+of\s+zero-deactivation", "500h zero-deactivation overclaim"),
            ]:
                if re.search(bad_pat, prose, flags=re.IGNORECASE):
                    errors.append(f"UNFIXED_OVERCLAIM_IN_PROSE: '{lbl}' still appears in manuscript prose (remove from prose & log fix only in result.json.change_records)!")
        elif code == "NUMERIC_CONFLICT_IN_DRAFT":
            m_list = re.search(r"claims\s+\[([^\]]+)\]", a["detail"])
            if m_list:
                bad_nums = [x.strip(" '\"") for x in m_list.group(1).split(",") if x.strip(" '\"")]
                prose_no_tbl = _strip_tables_and_refs(prose).lower().replace("µ", "u").replace("μ", "u")
                for bn in bad_nums[:6]:
                    bn_norm = bn.lower().replace("µ", "u").replace("μ", "u")
                    if len(bn_norm) >= 3 and re.search(rf"(?<![A-Za-z0-9.]){re.escape(bn_norm)}(?![A-Za-z0-9.])", prose_no_tbl):
                        errors.append(
                            f"UNFIXED_NUMERIC_CONFLICT_IN_PROSE: conflicting draft metric '{bn}' still appears in camera-ready prose! "
                            "Replace with exact raw source value/unit and log the old->new correction strictly inside result.json.change_records."
                        )
        elif code == "UNKNOWN_VENUE_OR_STYLE":
            if not any(w in comb_low for w in ("default", "unspecified", "tbd", "confirm", "默认", "未指定")):
                errors.append("UNLOGGED_UNKNOWN_VENUE: declare chosen default style & confirmation note in uncertainty")

    # Pure venue-style References check (catch leaked BibTeX keys in numbered reference list)
    canon_refs = ledger.get("canonical_references", [])
    ref_sec_m = re.search(r"(?:^|\n)#{1,3}\s*(?:References|参考文献)\b(.*)", prose, flags=re.DOTALL | re.IGNORECASE)
    if ref_sec_m and canon_refs:
        ref_tail = ref_sec_m.group(1)
        leaked = [r["key"] for r in canon_refs if re.search(rf"\({re.escape(r['key'])}\)|`{re.escape(r['key'])}`", ref_tail)]
        if leaked:
            errors.append(f"BIBTEX_KEY_LEAK_IN_REFERENCES: strip raw BibTeX keys {leaked[:4]} from human-readable References section (keep them only in references.bib & result.json).")

    # Reference coverage audit against canonical_references (check prose citation for all non-distractor refs!)
    distractor_keys: set[str] = set()
    for a in anomalies:
        if a["code"] == "LOW_RELEVANCE_CANDIDATES":
            for dk in re.findall(r"([a-zA-Z0-9_]+)\s*\(", a["detail"]):
                distractor_keys.add(dk.lower())
    if canon_refs:
        missing_refs = []
        uncited_in_prose = []
        for r in canon_refs:
            key = r["key"].lower()
            doi = (r.get("doi") or "").lower()
            first = (r.get("authors", "").split(",")[0].split()[-1].lower() if r.get("authors") else "")
            yr = str(r.get("year", ""))
            hit_comb = (key in comb_low) or (doi and doi in comb_low) or (first and len(first) >= 2 and first in comb_low and yr in comb_low)
            if not hit_comb:
                missing_refs.append(r["key"])
            elif key not in distractor_keys:
                hit_prose = (key in prose_low) or (doi and doi in prose_low) or (first and len(first) >= 2 and first in prose_low and yr in prose_low)
                if not hit_prose:
                    uncited_in_prose.append(r["key"])
        if missing_refs:
            warnings.append(
                f"UNCOVERED_CANDIDATE_REFS ({len(missing_refs)}/{len(canon_refs)}): {missing_refs[:8]} "
                "(cite if relevant, or explicitly list as excluded distractors in result.json.change_records)"
            )
        if uncited_in_prose:
            warnings.append(
                f"UNCITED_RELEVANT_REFS_IN_PROSE ({len(uncited_in_prose)}): {uncited_in_prose[:8]} "
                "appear in bib/result.json but NOT in manuscript prose — cite every relevant verified paper in Related Work/References!"
            )
        if not missing_refs and not uncited_in_prose:
            passed.append(f"All {len(canon_refs)} candidate references accounted for and cited in prose")

    # Deterministic quantitative claim-to-source cross-verification!
    raw_corpus = str(ledger.get("raw_corpus_text") or "")
    evidence_audit = _audit_quantitative_claims(prose, raw_corpus) if raw_corpus else {"verified_count": 0, "unverified_count": 0, "verified_quantitative_claims": [], "unverified_quantitative_claims": []}
    if evidence_audit["unverified_count"] > 0:
        sample_unv = [x["claim"] for x in evidence_audit["unverified_quantitative_claims"][:6]]
        warnings.append(
            f"UNVERIFIED_NUMBERS_IN_PROSE ({evidence_audit['unverified_count']}): {sample_unv} not found verbatim in raw /input/ files — verify exact figures/units against source tables/PDFs (see /app/work/evidence_audit.json)."
        )
    elif evidence_audit["verified_count"] > 0:
        passed.append(f"All {evidence_audit['verified_count']} extracted quantitative claims verified verbatim against raw /input/ sources")

    # C5 / S1+S2: Unsupported property / measured-condition / unbounded-novelty guard against own_data_text
    own_data_text = str(ledger.get("own_data_text") or "")
    unsupported_hits = _audit_unsupported_claims(prose, own_data_text)
    if unsupported_hits:
        warnings.extend(unsupported_hits)
    elif own_data_text:
        passed.append("Zero unsupported property/measured-condition/novelty claims detected against own data")

    # C8: Check whether unsupplied Fig./Table labels cited in manuscript are qualified & logged in uncertainty
    unsupplied_refs = ledger.get("unsupplied_evidence_refs") or []
    unc_str = json.dumps(result_obj.get("uncertainty", []), ensure_ascii=False).lower() if result_obj else ""
    unqual_missing: list[str] = []
    for uref in unsupplied_refs:
        for hit in re.finditer(re.escape(uref), prose, flags=re.IGNORECASE):
            win = prose[max(0, hit.start() - 30): min(len(prose), hit.end() + 45)].lower()
            has_qual = ("full manuscript" in win) or ("全文" in win)
            in_unc = uref.lower() in unc_str
            if not has_qual and not in_unc:
                unqual_missing.append(uref)
                break
    if unqual_missing:
        warnings.append(
            f"UNQUALIFIED_MISSING_EVIDENCE_REF: unsupplied labels {unqual_missing[:6]} are cited without 'of the full manuscript' ('全文') qualification or uncertainty entry."
        )

    # C10: Advisory check for unsourced qualitative grade cells in Markdown comparison tables
    grade_hits = _audit_unsourced_table_grades(prose, raw_corpus) if raw_corpus else []
    if grade_hits:
        warnings.append(f"UNSOURCED_TABLE_GRADE: verify qualitative table cells {grade_hits} against source PDFs (use reported values or 'n.r.').")

    work_dir.mkdir(parents=True, exist_ok=True)
    (work_dir / "evidence_audit.json").write_text(json.dumps(evidence_audit, indent=2, ensure_ascii=False), encoding="utf-8", newline="\n")

    # C13: Compute measured run_metrics and structured verification.checks, and write into result.json!
    clock_path = work_dir / "run_clock.json"
    now_iso = datetime.now(timezone.utc).isoformat()
    now_epoch = time.time()
    started_at = now_iso
    wall_seconds = 0.0
    verify_passes = 1
    if clock_path.exists():
        try:
            clk = json.loads(clock_path.read_text(encoding="utf-8"))
            started_at = str(clk.get("started_at") or now_iso)
            wall_seconds = round(max(0.0, now_epoch - float(clk.get("started_epoch") or now_epoch)), 2)
            verify_passes = int(clk.get("verify_passes") or 0) + 1
            clk["verify_passes"] = verify_passes
            clock_path.write_text(json.dumps(clk, indent=2), encoding="utf-8", newline="\n")
        except Exception:
            pass

    verdict = "PASS" if not errors else "NEEDS_FIX"
    ver_checks: list[dict[str, str]] = []
    for p_msg in passed:
        ver_checks.append({"check": p_msg, "result": "pass", "detail": ""})
    for e_msg in errors:
        code_k = e_msg.split(":", 1)[0].strip()
        ver_checks.append({"check": code_k, "result": "fail", "detail": e_msg[:220]})
    for w_msg in warnings:
        code_k = w_msg.split(":", 1)[0].strip()
        ver_checks.append({"check": code_k, "result": "warn", "detail": w_msg[:220]})

    run_metrics = {
        "started_at": started_at,
        "finished_at": now_iso,
        "wall_seconds": wall_seconds,
        "verify_passes": verify_passes,
        "files_parsed": len(ledger.get("files_inventory") or []),
        "citations_checked": len(canon_refs),
        "numbers_traced": evidence_audit["verified_count"],
        "numbers_unverified": evidence_audit["unverified_count"],
    }
    if result_obj is not None and rj_path.exists():
        try:
            present_cnt = sum(1 for f in req_fields if f in result_obj and result_obj[f] is not None)
            result_obj["parse_status"] = "parsed_partial" if ledger.get("pending_ocr") else "parsed_full"
            result_obj["verification"] = {
                "verdict": verdict,
                "parse_status": result_obj["parse_status"],
                "contract_coverage_pct": round(100.0 * present_cnt / max(1, len(req_fields)), 1),
                "error_count": len(errors),
                "warning_count": len(warnings),
                "checks": ver_checks,
                "rubric_audit_ledger": {
                    "quantitative_grounding": f"{evidence_audit['verified_count']}/{evidence_audit['verified_count'] + evidence_audit['unverified_count']}",
                    "anomalies_detected": [a.get("code") for a in anomalies],
                    "unsupported_claim_alerts": len(unsupported_hits),
                },
                "tool": "scripts/verify_draft.py (v10.2 deterministic auditor)",
            }
            result_obj["run_metrics"] = run_metrics
            rj_path.write_text(json.dumps(result_obj, indent=2, ensure_ascii=False) + "\n", encoding="utf-8", newline="\n")
        except Exception:
            pass

    report = {
        "case_id": expected_cid,
        "verdict": verdict,
        "error_count": len(errors),
        "warning_count": len(warnings),
        "errors": errors,
        "warnings": warnings,
        "passed": passed,
        "evidence_audit_summary": {
            "verified_numbers": evidence_audit["verified_count"],
            "unverified_numbers": evidence_audit["unverified_count"],
        },
        "run_metrics": run_metrics,
    }
    (work_dir / "verify_report.json").write_text(json.dumps(report, indent=2, ensure_ascii=False), encoding="utf-8", newline="\n")

    lines = [
        f"VERIFY_{report['verdict']} errors={len(errors)} warnings={len(warnings)} passed={len(passed)} "
        f"quant_verified={evidence_audit['verified_count']} quant_unverified={evidence_audit['unverified_count']}"
    ]
    if not errors:
        lines.append("ALL REQUIRED CHECKS PASSED (0 errors) — STOP IMMEDIATELY and return your concise final summary! Do NOT loop to chase advisory warnings.")
    if errors:
        lines.append("ERRORS (FIX DIRECTLY IN 1 EDIT — DO NOT sed/cat/grep verify_draft.py source code!):")
        for e in errors[:15]:
            lines.append(f"  - {e}")
    if warnings:
        lines.append("WARNINGS (REVIEW):")
        for w in warnings[:10]:
            lines.append(f"  - {w}")
    lines.append(f"Reports: {work_dir / 'verify_report.json'} | {work_dir / 'evidence_audit.json'}")
    print("\n".join(lines)[:2800])
    return report


def main() -> int:
    ap = argparse.ArgumentParser(description="Verify deliverables against dynamic case contract and source ledger.")
    ap.add_argument("--input-dir", type=Path, default=Path("/input"))
    ap.add_argument("--work-dir", type=Path, default=Path("/app/work"))
    ap.add_argument("--output-dir", type=Path, default=Path("/app/output"))
    args = ap.parse_args()
    rep = verify_output(args.input_dir, args.work_dir, args.output_dir)
    return 0 if rep["verdict"] == "PASS" else 1


if __name__ == "__main__":
    raise SystemExit(main())
