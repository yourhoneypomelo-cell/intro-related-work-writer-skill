#!/usr/bin/env python3
"""Universal Source-First Case Ingestor, Real-PDF Parser & Anomaly Radar (Skill v5).

Handles BOTH structured literature packs AND real unstructured multi-page academic PDFs
(with 2-column block clustering, PyMuPDF table extraction, and Unicode-safe tesseract stdin OCR),
plus DOCX, LaTeX, BibTeX, RIS, CSV, JSON, Markdown, and PNG figures across nested folders.
Dynamically adapts to ANY unseen /input/case.json & output_contract schema and emits:
  - /app/work/case_ledger.json        (full machine-readable evidence ledger)
  - /app/work/result_skeleton.json    (exact contract-aligned JSON starter skeleton)
  - /app/work/verified_references.bib (PDF-verified canonical BibTeX when refs exist)
  - /app/work/brief_and_anomalies*.md (<6,800 chars each — never pruned by 8,192-char harness!)
  - /app/work/references_catalog*.md  (<6,800 chars each — never pruned!)
  - /app/work/source_*.md             (auto-chunked <6,800 chars full text for long unstructured PDFs!)
"""

from __future__ import annotations

import argparse
import concurrent.futures
import json
import os
import re
import shutil
import subprocess
import time
from datetime import datetime, timezone
from pathlib import Path
from typing import Any


STOPWORDS = {
    "the", "and", "for", "with", "from", "that", "this", "using", "based", "via", "under",
    "into", "over", "across", "their", "these", "those", "have", "been", "were", "are", "was",
    "of", "on", "in", "to", "at", "by", "as", "is", "be", "or", "an", "no", "we", "it", "vs", "et", "al",
    "model", "models", "method", "methods", "study", "paper", "work", "works", "approach",
    "analysis", "system", "systems", "learning", "data", "results", "high", "low", "new",
    "introduction", "related", "table", "figure", "section", "manuscript", "draft", "notes",
    "general", "literature", "candidate", "reported", "finding", "scope", "limitation",
    "author", "authors", "venue", "year", "title", "doi", "page", "pages", "journal",
    "abstract", "experimental", "findings", "boundaries", "limitations", "context", "record",
}


_OCR_LANG_CACHE: str | None = None


def _detect_tesseract_lang() -> str:
    """Auto-detect whether chi_sim is available in container tesseract for mixed Zh+En OCR."""
    global _OCR_LANG_CACHE
    if _OCR_LANG_CACHE is not None:
        return _OCR_LANG_CACHE
    lang = "eng"
    if shutil.which("tesseract"):
        try:
            proc = subprocess.run(["tesseract", "--list-langs"], capture_output=True, timeout=10, check=False)
            langs = (proc.stdout.decode("utf-8", errors="replace") + "\n" + proc.stderr.decode("utf-8", errors="replace")).lower()
            if "chi_sim" in langs and "eng" in langs:
                lang = "chi_sim+eng"
            elif "chi_sim" in langs:
                lang = "chi_sim"
        except Exception:
            pass
    _OCR_LANG_CACHE = lang
    return lang


def _run_tesseract_stdin(png_bytes: bytes, timeout: int = 45) -> str:
    if not shutil.which("tesseract"):
        return ""
    lang = _detect_tesseract_lang()
    try:
        proc = subprocess.run(
            ["tesseract", "stdin", "stdout", "-l", lang, "--psm", "6"],
            input=png_bytes,
            capture_output=True,
            timeout=timeout,
            check=True,
        )
        return proc.stdout.decode("utf-8", errors="replace").strip()
    except Exception:
        try:
            proc = subprocess.run(
                ["tesseract", "stdin", "stdout", "--psm", "6"],
                input=png_bytes,
                capture_output=True,
                timeout=timeout,
                check=True,
            )
            return proc.stdout.decode("utf-8", errors="replace").strip()
        except Exception:
            return ""


def extract_xlsx(xlsx_path: Path) -> str:
    """Zero-dependency stdlib XLSX spreadsheet extractor (sharedStrings + worksheets -> pipe tables)."""
    try:
        import xml.etree.ElementTree as ET
        import zipfile

        ns = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
        with zipfile.ZipFile(xlsx_path) as zf:
            shared: list[str] = []
            if "xl/sharedStrings.xml" in zf.namelist():
                sroot = ET.fromstring(zf.read("xl/sharedStrings.xml"))
                for si in sroot.findall("s:si", ns):
                    shared.append("".join(t.text or "" for t in si.findall(".//s:t", ns)).strip())
            sheets = sorted(n for n in zf.namelist() if re.match(r"^xl/worksheets/sheet\d+\.xml$", n))
            out: list[str] = []
            for sh in sheets:
                out.append(f"[{Path(sh).stem}]")
                root = ET.fromstring(zf.read(sh))
                for row in root.findall(".//s:sheetData/s:row", ns):
                    vals: list[str] = []
                    for c in row.findall("s:c", ns):
                        ctype = c.attrib.get("t", "")
                        v = c.find("s:v", ns)
                        if ctype == "s" and v is not None and v.text and v.text.isdigit():
                            idx = int(v.text)
                            vals.append(shared[idx] if idx < len(shared) else "")
                        elif ctype == "inlineStr":
                            vals.append("".join(t.text or "" for t in c.findall(".//s:t", ns)).strip())
                        elif v is not None and v.text is not None:
                            vals.append(v.text.strip())
                        else:
                            vals.append("")
                    if any(vals):
                        out.append(" | ".join(vals))
            return "\n".join(out)
    except Exception as e:
        return f"[XLSX parse error: {e}]"


def extract_pptx(pptx_path: Path) -> str:
    """Zero-dependency stdlib PPTX slide text extractor in slide order."""
    try:
        import xml.etree.ElementTree as ET
        import zipfile

        ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
        with zipfile.ZipFile(pptx_path) as zf:
            slides = [n for n in zf.namelist() if re.match(r"^ppt/slides/slide\d+\.xml$", n)]
            slides.sort(key=lambda s: int(re.search(r"slide(\d+)\.xml$", s).group(1)))
            out: list[str] = []
            for idx, sl in enumerate(slides, start=1):
                root = ET.fromstring(zf.read(sl))
                texts = [t.text.strip() for t in root.findall(".//a:t", ns) if t.text and t.text.strip()]
                if texts:
                    out.append(f"--- Slide {idx} ---\n" + "\n".join(texts))
            return "\n\n".join(out)
    except Exception as e:
        return f"[PPTX parse error: {e}]"


def extract_pdf_pass1(pdf_path: Path, cached_ocr: dict[str, str] | None = None, cached_tables: dict[str, list[dict[str, Any]]] | None = None) -> dict[str, Any]:
    """Pass 1: Fast 2-col text-layer extraction for EVERY page (zero slow OCR / find_tables blocking!)."""
    cached_ocr = cached_ocr or {}
    cached_tables = cached_tables or {}
    result: dict[str, Any] = {
        "path": str(pdf_path),
        "pages": 0,
        "page_texts": {},
        "text": "",
        "tables": [],
        "ocr_pages": [],
        "pending_ocr_pages": [],
        "pending_table_pages": [],
        "rendered_pages": [],
        "extractor": "none",
    }
    try:
        import fitz  # PyMuPDF

        doc = fitz.open(str(pdf_path))
        result["pages"] = len(doc)
        result["extractor"] = "pymupdf_2col"
        chunks: list[str] = []
        for pno, page in enumerate(doc, start=1):
            p_key = str(pno)
            w = page.rect.width
            blocks = [b for b in page.get_text("blocks") if b[6] == 0 and b[4].strip()]
            headers, left, right = [], [], []
            for b in blocks:
                x0, y0, x1, y1, txt = b[0], b[1], b[2], b[3], b[4].strip()
                if (x1 - x0) > w * 0.62:
                    headers.append((y0, x0, txt))
                elif x0 < w * 0.48:
                    left.append((y0, x0, txt))
                else:
                    right.append((y0, x0, txt))
            headers.sort()
            left.sort()
            right.sort()
            page_text = "\n".join(t for _, _, t in (headers + left + right)).strip()

            if len(page_text) < 30:
                if p_key in cached_ocr:
                    ocr_txt = cached_ocr[p_key]
                    result["ocr_pages"].append(pno)
                    page_text = f"[OCR Page {pno}]\n{ocr_txt}" if ocr_txt else f"[Image Page {pno}: empty OCR]"
                else:
                    result["pending_ocr_pages"].append(pno)
                    page_text = f"[Pending OCR Page {pno}]"
            else:
                # Only schedule find_tables on pages that actually hold vector rulings OR mention Table/表!
                if p_key in cached_tables:
                    result["tables"].extend(cached_tables[p_key])
                else:
                    pt_low = page_text.lower()
                    has_table_cue = ("table" in pt_low) or ("表" in page_text)
                    if not has_table_cue:
                        try:
                            has_table_cue = len(page.get_drawings()) >= 8
                        except Exception:
                            has_table_cue = False
                    if has_table_cue:
                        result["pending_table_pages"].append(pno)

            result["page_texts"][p_key] = page_text
            chunks.append(f"--- Page {pno} ---\n{page_text}")
        doc.close()
        result["text"] = "\n\n".join(chunks)
        return result
    except Exception:
        pass

    if shutil.which("pdftotext"):
        try:
            proc = subprocess.run(["pdftotext", str(pdf_path), "-"], capture_output=True, timeout=30, check=True)
            result["text"] = proc.stdout.decode("utf-8", errors="replace").strip()
            result["extractor"] = "pdftotext"
            return result
        except Exception:
            pass
    return result


def _ocr_single_pdf_page(pdf_path: Path, pno: int, pages_dir: Path, timeout: int = 30) -> tuple[int, str, str]:
    """Render one image-only PDF page and run Tesseract stdin OCR."""
    import fitz

    pages_dir.mkdir(parents=True, exist_ok=True)
    doc = fitz.open(str(pdf_path))
    try:
        pix = doc[pno - 1].get_pixmap(dpi=180)
        png_bytes = pix.tobytes("png")
    finally:
        doc.close()
    out_png = pages_dir / f"{pdf_path.stem}_p{pno}.png"
    out_png.write_bytes(png_bytes)
    ocr_text = _run_tesseract_stdin(png_bytes, timeout=max(8, min(35, timeout)))
    return pno, ocr_text, str(out_png)


def _extract_tables_for_page(pdf_path: Path, pno: int) -> list[dict[str, Any]]:
    import fitz

    found: list[dict[str, Any]] = []
    doc = fitz.open(str(pdf_path))
    try:
        page = doc[pno - 1]
        if hasattr(page, "find_tables"):
            tf = page.find_tables()
            for tbl in getattr(tf, "tables", []) or []:
                rows = tbl.extract()
                if rows and len(rows) >= 2:
                    clean_rows = [[str(c or "").replace("\n", " ").strip() for c in r] for r in rows]
                    found.append({"page": pno, "rows": clean_rows})
    except Exception:
        pass
    finally:
        doc.close()
    return found


def _rebuild_pdf_text(pdf_info: dict[str, Any]) -> str:
    pt = pdf_info.get("page_texts") or {}
    if not pt:
        return str(pdf_info.get("text") or "")
    ordered = sorted(pt.items(), key=lambda kv: int(kv[0]))
    pdf_info["text"] = "\n\n".join(f"--- Page {k} ---\n{v}" for k, v in ordered)
    return pdf_info["text"]


def extract_docx(docx_path: Path) -> str:
    """Extract DOCX paragraphs and tables in exact XML document order (with stdlib XML fallback if python-docx is absent)."""
    try:
        import docx
        from docx.oxml.table import CT_Tbl
        from docx.oxml.text.paragraph import CT_P
        from docx.table import Table
        from docx.text.paragraph import Paragraph

        d = docx.Document(str(docx_path))
        parts: list[str] = []
        for child in d.element.body.iterchildren():
            if isinstance(child, CT_P):
                t = Paragraph(child, d).text.strip()
                if t:
                    parts.append(t)
            elif isinstance(child, CT_Tbl):
                tbl = Table(child, d)
                for row in tbl.rows:
                    parts.append(" | ".join(c.text.strip().replace("\n", " ") for c in row.cells))
        return "\n".join(parts)
    except ImportError:
        try:
            import xml.etree.ElementTree as ET
            import zipfile

            ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
            with zipfile.ZipFile(docx_path) as zf:
                root = ET.fromstring(zf.read("word/document.xml"))
            body = root.find("w:body", ns)
            parts = []
            if body is not None:
                for child in body:
                    tag = child.tag.split("}")[-1]
                    if tag == "p":
                        txt = "".join(t.text or "" for t in child.findall(".//w:t", ns)).strip()
                        if txt:
                            parts.append(txt)
                    elif tag == "tbl":
                        for tr in child.findall("w:tr", ns):
                            cells = ["".join(t.text or "" for t in tc.findall(".//w:t", ns)).strip() for tc in tr.findall("w:tc", ns)]
                            if any(cells):
                                parts.append(" | ".join(cells))
            return "\n".join(parts)
        except Exception as e:
            return f"[DOCX parse error: {e}]"
    except Exception as e:
        return f"[DOCX parse error: {e}]"


def parse_bibtex(text: str, source_name: str) -> list[dict[str, Any]]:
    entries: list[dict[str, Any]] = []
    for m in re.finditer(r"@(\w+)\s*\{\s*([^,\s]+)\s*,(.*?)\n\}", text, flags=re.DOTALL):
        entry_type, key, body = m.group(1), m.group(2).strip(), m.group(3)
        fields: dict[str, str] = {}
        for fm in re.finditer(r"(\w+)\s*=\s*(?:\{((?:[^{}]|\{[^{}]*\})*)\}|\"([^\"]*)\"|(\d+))", body, flags=re.DOTALL):
            fname = fm.group(1).lower()
            fval = (fm.group(2) or fm.group(3) or fm.group(4) or "").strip()
            fields[fname] = re.sub(r"\s+", " ", fval)
        entries.append(
            {
                "key": key,
                "type": entry_type.lower(),
                "authors": fields.get("author", ""),
                "title": fields.get("title", ""),
                "venue": fields.get("journal") or fields.get("booktitle") or "",
                "year": fields.get("year", ""),
                "doi": fields.get("doi", ""),
                "finding": "",
                "limitation": "",
                "route": "",
                "source_file": source_name,
            }
        )
    return entries


def parse_ris(text: str, source_name: str) -> list[dict[str, Any]]:
    entries: list[dict[str, Any]] = []
    cur: dict[str, Any] = {"authors_list": []}
    for raw in text.splitlines():
        m = re.match(r"^([A-Z0-9]{2})\s{1,2}-\s*(.*)$", raw.strip())
        if not m:
            continue
        tag, val = m.group(1), m.group(2).strip()
        if tag == "TY":
            cur = {"authors_list": [], "finding": "", "limitation": "", "route": "", "source_file": source_name}
        elif tag == "ID":
            cur["key"] = val
        elif tag == "AU":
            cur["authors_list"].append(val)
        elif tag in ("TI", "T1"):
            cur["title"] = val
        elif tag in ("JO", "JF", "T2"):
            cur["venue"] = val
        elif tag in ("PY", "Y1"):
            cur["year"] = val[:4]
        elif tag == "DO":
            cur["doi"] = val
        elif tag == "ER":
            cur["authors"] = ", ".join(cur.pop("authors_list", []))
            if not cur.get("key"):
                first = (cur["authors"].split(",")[0].split()[-1] if cur["authors"] else "ref").lower()
                cur["key"] = f"{first}{cur.get('year', '')}"
            entries.append(cur)
            cur = {"authors_list": []}
    return entries


def extract_pdf_ref_records(pdf_text: str, source_name: str) -> list[dict[str, Any]]:
    """Extract multi-line structured reference records from compiled literature-pack PDFs."""
    records: list[dict[str, Any]] = []
    blocks = re.split(r"(?=(?:\[\d+\]\s+[a-zA-Z0-9_]+\s+[—\-?]|Reference Source \[\d+\]))", pdf_text)
    field_lookahead = r"(?=\n(?:Authors?|Title|Venue|DOI|Topic Area|Route|Reported Finding|Key Finding|Finding|Scope & Limitation|Applicability & Limitation|Limitation):|\n--- Page |\Z)"
    for blk in blocks:
        blk = blk.strip()
        if len(blk) < 40:
            continue
        m_key = re.search(r"(?:\[\d+\]\s+([a-zA-Z0-9_]+)\s+[—\-?]\s*(.+?)(?=\nAuthors?:)|Reference Source \[\d+\]\s*\(([a-zA-Z0-9_]+)\))", blk, flags=re.DOTALL)
        if not m_key:
            continue
        key = (m_key.group(1) or m_key.group(3) or "").strip()
        title_line = re.sub(r"\s+", " ", (m_key.group(2) or "")).strip()

        def grab(label_pat: str) -> str:
            mm = re.search(rf"(?:{label_pat}):\s*(.+?){field_lookahead}", blk, flags=re.DOTALL)
            return re.sub(r"\s+", " ", mm.group(1)).strip() if mm else ""

        t_explicit = grab(r"Title")
        if t_explicit:
            title_line = t_explicit
        authors = grab(r"Authors?")
        venue_raw = grab(r"Venue(?:\s*&\s*Year)?")
        m_vy = re.search(r"^(.+?)\s*\((\d{4})\)", venue_raw)
        venue = m_vy.group(1).strip() if m_vy else venue_raw
        year = m_vy.group(2).strip() if m_vy else ""
        doi_raw = grab(r"DOI")
        if not doi_raw:
            m_doi_inline = re.search(r"DOI:\s*([^\s\n]+)", blk)
            doi_raw = m_doi_inline.group(1).strip() if m_doi_inline else ""
        doi = "" if doi_raw.lower() in ("[not", "[not listed]", "n/a", "none", "") or doi_raw.startswith("[Not") else doi_raw.split()[0]
        route = grab(r"Topic Area|Route")
        finding = grab(r"Reported Finding|Key Finding|Finding")
        limitation = grab(r"Scope & Limitation|Applicability & Limitation|Limitation")

        records.append(
            {
                "key": key,
                "authors": authors,
                "title": title_line,
                "venue": venue,
                "year": year,
                "doi": doi,
                "route": route,
                "finding": finding,
                "limitation": limitation,
                "source_file": source_name,
            }
        )
    return records


def extract_unstructured_paper_record(pdf_text: str, rel_path: str) -> dict[str, Any] | None:
    """Extract bibliographic & scientific metadata from a REAL unstructured multi-page academic PDF!"""
    clean = re.sub(r"^--- Page \d+ ---\s*", "", pdf_text, flags=re.MULTILINE).strip()
    if len(clean) < 120:
        return None
    lines = [ln.strip() for ln in clean.splitlines() if ln.strip()]
    # Heuristic: detect whether this PDF is an individual reference paper (e.g., Abstract/Published in/DOI/papers/)
    low = clean.lower()
    rel_low = rel_path.lower()
    is_paper = (
        "/papers/" in rel_low
        or rel_low.startswith("papers/")
        or Path(rel_path).name.lower().startswith("ref_")
        or ("abstract" in low[:1500] and ("doi:" in low or "published in" in low[:1000] or "references" in low or "bibliographic record" in low))
    )
    if not is_paper:
        return None

    # Infer citation key from filename (e.g. ref_01_yang2018ni.pdf -> yang2018ni) or author+year
    stem = Path(rel_path).stem
    m_stem = re.match(r"^(?:ref|paper|doc)[_\-]?\d*[_\-]([a-zA-Z][a-zA-Z0-9_]+)$", stem, flags=re.IGNORECASE)
    key = m_stem.group(1) if m_stem else ""

    # Title: lines before "Published in" or author line or "Abstract"
    title_lines: list[str] = []
    authors = ""
    venue = ""
    year = ""
    doi = ""

    m_doi = re.search(r"\b(10\.\d{4,9}/[^\s,;)\]]+)", clean)
    if m_doi:
        doi = m_doi.group(1).rstrip(".")

    m_pub = re.search(r"Published in\s+([^\n|(]+?)\s*\((\d{4})\)", clean[:1200], flags=re.IGNORECASE)
    if m_pub:
        venue = m_pub.group(1).strip()
        year = m_pub.group(2).strip()
    else:
        m_yr = re.search(r"\b(199\d|20[0-2]\d)\b", clean[:1000])
        if m_yr:
            year = m_yr.group(1)

    for idx, ln in enumerate(lines[:10]):
        if re.match(r"^(?:Abstract|Published in|1\.|Introduction)\b", ln, flags=re.IGNORECASE):
            break
        # Author lines typically contain commas + initials/multiple Unicode names (handles Rampášek, accented, CJK!)
        if idx >= 1 and (
            ln.count(",") >= 2
            or re.search(r"\b[A-Z]\.\s*[^\W\d_]{2,}", ln)
            or (ln.count(",") == 1 and re.search(r"\b(?:and|et\s+al\.)", ln, flags=re.IGNORECASE))
        ):
            authors = ln
            break
        title_lines.append(ln)
    title = re.sub(r"\s+", " ", " ".join(title_lines)).strip() or stem

    # Extract prose sections cleanly without requiring cheat-sheet labels!
    def grab_section(sec_pat: str, limit: int = 900) -> str:
        mm = re.search(
            rf"(?:^|\n)(?:\d+\.?\s*)?(?:{sec_pat})[^\n]*\n(.+?)(?=\n(?:\d+\.?\s+[A-Z]|Abstract\b|References\b|Bibliographic Record\b)|\Z)",
            clean,
            flags=re.DOTALL | re.IGNORECASE,
        )
        return re.sub(r"\s+", " ", mm.group(1)).strip()[:limit] if mm else ""

    abstract_txt = grab_section(r"Abstract", 900)
    findings_txt = grab_section(r"Experimental\s*/?\s*Analytical\s*Findings|Key\s*Findings|Results(?:\s+and\s+Discussion)?", 900)
    limit_txt = grab_section(r"Scope.*Limitations?|Limitations?|Applicability|Discussion\s+and\s+Limitations?", 850)

    if not key:
        first_sur = re.findall(r"[A-Za-z]{2,}", (authors.split(",")[0].split()[-1] if authors else stem))
        key = f"{(first_sur[0] if first_sur else 'ref').lower()}{year}"

    return {
        "key": key,
        "authors": authors,
        "title": title,
        "venue": venue,
        "year": year,
        "doi": doi,
        "route": "",
        "finding": findings_txt or abstract_txt,
        "limitation": limit_txt,
        "source_file": rel_path,
        "unstructured_pdf": True,
    }


def _extract_contract_requirements(case_json: dict[str, Any], task_md: str) -> dict[str, Any]:
    """Dynamically parse ANY unseen case.json / output_contract / task.md structure (zero hardcoded assumptions!)."""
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
            meta_ignore = {"notes", "schema", "manuscript_section_keys", "required_artifacts", "required_top_level_fields", "flat_spec", "description"}
            flat_keys = [str(k) for k in contract.keys() if k not in meta_ignore]
            if flat_keys:
                req_fields = flat_keys

        if isinstance(contract.get("manuscript_section_keys"), list):
            ms_keys = [str(x) for x in contract["manuscript_section_keys"]]
        if isinstance(contract.get("required_artifacts"), list):
            req_artifacts = [str(x) for x in contract["required_artifacts"]]
        elif isinstance(contract.get("required_files"), list):
            req_artifacts = [str(x) for x in contract["required_files"]]
    elif isinstance(contract, list):
        req_fields = [str(x) for x in contract]

    # Always ensure case_id is included
    if "case_id" not in req_fields:
        req_fields = ["case_id"] + req_fields

    # Normalize metadata keys regardless of alternate case.json naming
    case_id = str(case_json.get("case_id") or case_json.get("id") or case_json.get("task_id") or "UNKNOWN")
    venue = str(case_json.get("target_venue") or case_json.get("target_journal") or case_json.get("venue") or case_json.get("journal") or "")
    style = str(case_json.get("citation_style") or case_json.get("reference_style") or case_json.get("style") or "")
    domain = str(case_json.get("domain_label") or case_json.get("field") or case_json.get("domain") or "")
    objective = str(case_json.get("task_objective") or case_json.get("objective") or case_json.get("prompt") or case_json.get("instruction") or "")
    language = str(case_json.get("language") or ("zh" if any("\u4e00" <= c <= "\u9fff" for c in task_md[:400]) else "en"))
    deliverable_format = str(case_json.get("deliverable_format") or "")
    if not deliverable_format:
        tm_low = (task_md + " " + objective).lower()
        if ".docx" in tm_low or "word" in tm_low or "docx" in tm_low:
            deliverable_format = "docx_plus_preview"
        elif ".tex" in tm_low or "latex" in tm_low:
            deliverable_format = "latex_plus_bib"
        else:
            deliverable_format = "markdown_plus_bib"
    needs_preview = bool(case_json.get("needs_rendered_preview")) or any(
        w in (task_md + " " + objective).lower() for w in ("rendered pdf/png", "png/pdf", "预览图", "preview", "docx", "latex", ".tex")
    )

    return {
        "case_id": case_id,
        "title": str(case_json.get("title") or ""),
        "domain": domain,
        "venue": venue,
        "style": style,
        "language": language,
        "objective": objective,
        "deliverable_format": deliverable_format,
        "needs_preview": needs_preview,
        "required_top_level_fields": req_fields,
        "manuscript_section_keys": ms_keys,
        "required_artifacts": req_artifacts,
        "raw_contract": contract,
    }


def _tokens(text: str) -> set[str]:
    """Extract informative scientific tokens including 2+ char chemical/ML symbols."""
    raw = re.findall(r"[a-zA-Z][a-zA-Z0-9\-]{1,}|[\u4e00-\u9fff]{2,}", text.lower())
    out: set[str] = set()
    for w in raw:
        w = w.strip("-")
        if len(w) >= 2 and w not in STOPWORDS:
            out.add(w)
            if "-" in w:
                for sub in w.split("-"):
                    if len(sub) >= 2 and sub not in STOPWORDS:
                        out.add(sub)
    return out


def _write_chunked(base_path: Path, header: str, blocks: list[str], limit: int = 6800) -> list[str]:
    """Write markdown blocks into one or more files each strictly <= limit chars (immune to 8,192-char pruner!)."""
    # Split any single oversized block cleanly along paragraph boundaries so ZERO text is ever truncated!
    safe_blocks: list[str] = []
    max_blk = limit - len(header) - 120
    for blk in blocks:
        if len(blk) <= max_blk:
            safe_blocks.append(blk)
        else:
            pos = 0
            while pos < len(blk):
                end = min(len(blk), pos + max_blk)
                if end < len(blk):
                    nl = blk.rfind("\n", pos + int(max_blk * 0.5), end)
                    if nl > pos:
                        end = nl
                safe_blocks.append(blk[pos:end].strip())
                pos = end

    full = header + "\n" + "\n\n".join(safe_blocks)
    if len(full) <= limit:
        base_path.write_text(full, encoding="utf-8")
        return [base_path.name]

    written: list[str] = []
    cur: list[str] = []
    cur_len = len(header) + 20
    part = 1
    for blk in safe_blocks:
        if cur and cur_len + len(blk) + 2 > limit:
            p = base_path.with_name(f"{base_path.stem}_part{part}{base_path.suffix}")
            p.write_text(f"{header} (Part {part})\n\n" + "\n\n".join(cur), encoding="utf-8")
            written.append(p.name)
            part += 1
            cur = [blk]
            cur_len = len(header) + len(blk) + 20
        else:
            cur.append(blk)
            cur_len += len(blk) + 2
    if cur:
        p = base_path.with_name(f"{base_path.stem}_part{part}{base_path.suffix}")
        p.write_text(f"{header} (Part {part})\n\n" + "\n\n".join(cur), encoding="utf-8")
        written.append(p.name)
    return written


def _venue_guidance(venue: str, style: str, lang: str) -> str:
    v = (venue + " " + style).lower()
    if "physical review letters" in v or "(prl)" in v:
        return "PRL Letter: compact ~450-650 words single-flow prose, NO standalone 'Related Work' heading; numbered [1] citations."
    if "nature" in v and ("energy" in v or "comm" in v or "catal" in v or "chem" in v or "integrated" in v or "superscript" in v):
        return "Nature family: cohesive 4-5 paragraph integrated Introduction (NO standalone 'Related Work' heading); superscript ^1 citations."
    if "nsfc" in v or "立项依据" in v:
        return "NSFC 立项依据: formal academic Chinese + GB/T 7714-2015 [1]; STRICTLY separate verified pilot work (前期工作基础) from proposed aims (拟开展研究内容)."
    if "thesis" in v or "学位论文" in v or "phd" in v:
        return "Chinese PhD Thesis Ch.1: 1.1 研究背景与选题意义 / 1.2 国内外研究现状 / 1.3 现有研究不足 / 1.4 本文主要研究内容与创新点; GB/T 7714-2015 [1]."
    if lang.lower().startswith("zh") or any(k in v for k in ("gb/t", "化工学报", "计算机学报", "中国科学", "材料研究学报", "化工进展")):
        return "Chinese Core Journal: idiomatic academic Chinese + GB/T 7714-2015 [1]; ban '近年来……受到广泛关注'; group Related Work by routes + comparison table."
    if any(k in v for k in ("acs", "jacs", "rsc", "es&t", "macromolecules", "anal. chem")):
        return "ACS/RSC style: numbered superscript (¹ ²) in order of appearance; exact reaction conditions, units, stability durations; pure numbered reference list (no raw BibTeX keys)."
    if any(k in v for k in ("neurips", "icml", "acl", "emnlp", "jmlr", "agu", "informs", "management science", "author-year", "apa")):
        return "Author-Year style: (Author et al., Year) or \\citep{key}; cohesive Intro + taxonomic Related Work + comparison table + gap + 3-4 mapped contributions."
    if any(k in v for k in ("tbd", "unspecified", "unknown")) or not venue.strip():
        return "Unspecified venue: conservative numbered [1] + clean BibTeX; explicitly document chosen default style in uncertainty & version_and_boundaries."
    return f"Match target venue ({venue}) & citation style ({style}): cohesive Intro + taxonomic Related Work with comparison table + deduced gap + 1-to-1 contributions; pure venue-formatted reference list."


def _normalize_bib_authors(auth: str) -> tuple[str, bool]:
    """Rewrite comma-separated author lists ('A. B, C. D, E. F') with BibTeX ' and ' (C12).

    Leaves existing ' and ' lists and single 'Last, First' names untouched.
    """
    s = re.sub(r"\s+", " ", (auth or "").replace("\n", " ")).strip()
    if not s or re.search(r"\s+and\s+", s, flags=re.IGNORECASE):
        return s, False
    commas = s.count(",")
    if commas >= 2:
        parts = [p.strip() for p in s.split(",") if p.strip()]
        if len(parts) >= 2:
            return " and ".join(parts), True
    elif commas == 1:
        parts = [p.strip() for p in s.split(",") if p.strip()]
        if len(parts) == 2 and all(len(p.split()) >= 2 for p in parts):
            return " and ".join(parts), True
    return s, False


def _export_verified_bib(canonical_refs: dict[str, dict[str, Any]], dest: Path) -> tuple[bool, list[str]]:
    if not canonical_refs:
        return False, []
    entries: list[str] = []
    normalized_keys: list[str] = []
    for r in canonical_refs.values():
        key = r["key"]
        raw_authors = str(r.get("authors") or "").replace("\n", " ").strip()
        authors, changed = _normalize_bib_authors(raw_authors)
        if changed:
            normalized_keys.append(key)
        raw_editor = str(r.get("editor") or "").replace("\n", " ").strip()
        editor, ed_changed = _normalize_bib_authors(raw_editor)
        if ed_changed and key not in normalized_keys:
            normalized_keys.append(key)
        title = str(r.get("title") or "").replace("\n", " ").strip()
        venue = str(r.get("venue") or "").replace("\n", " ").strip()
        year = str(r.get("year") or "").strip()
        doi = str(r.get("doi") or "").strip()
        if "fake" in doi.lower():
            doi = ""
        lines = [f"@article{{{key},"]
        if authors:
            lines.append(f"  author = {{{authors}}},")
        if editor:
            lines.append(f"  editor = {{{editor}}},")
        if title:
            lines.append(f"  title = {{{title}}},")
        if venue:
            lines.append(f"  journal = {{{venue}}},")
        if year:
            lines.append(f"  year = {{{year}}},")
        if doi:
            lines.append(f"  doi = {{{doi}}},")
        lines.append("}")
        entries.append("\n".join(lines))
    dest.write_text("\n\n".join(entries) + "\n", encoding="utf-8", newline="\n")
    return True, normalized_keys


def _build_result_skeleton(meta: dict[str, Any]) -> dict[str, Any]:
    skel: dict[str, Any] = {"case_id": meta["case_id"]}
    ms_keys = meta["manuscript_section_keys"] or ["research_background", "related_work", "research_gap", "contributions"]
    for f in meta["required_top_level_fields"]:
        if f == "case_id":
            skel[f] = meta["case_id"]
        elif f == "status":
            skel[f] = "completed"
        elif f == "manuscript_sections":
            skel[f] = {k: "<PLAIN STRING >=30 chars>" for k in ms_keys}
        elif f == "fact_source_mapping":
            skel[f] = [{"fact": "<claim or metric>", "used_in": "<section/table>", "source": "<input file>", "page_or_section": "<p.1 / Table 1>", "quote": "<short verbatim excerpt>"}]
        elif f in ("deliverables", "uncertainty", "change_records"):
            skel[f] = []
        elif f == "citation_verification":
            skel[f] = {"verified_citations": [], "notes": ""}
        elif f == "version_and_boundaries":
            skel[f] = {"version": "1.0", "scope": "", "boundaries": ""}
        else:
            skel[f] = "<POPULATE ACCORDING TO output_contract>"
    # Optional structured rigor fields (C13; non-breaking with any output_contract)
    skel.setdefault("related_work_grouping", {"basis": "<shared comparison axes>", "groups": []})
    skel.setdefault("gap_derivation", [{"step": 1, "premise": "<cited limitation>", "ref": "<ref key/num>", "source": "<file + page>"}])
    skel.setdefault("contribution_evidence_map", [{"contribution": 1, "claim": "<bounded claim>", "evidence": "<file + table/fig>", "verified": True}])
    return skel


def _detect_unsupplied_evidence_refs(own_text: str, all_rel_paths: list[str], image_files: list[dict[str, Any]]) -> list[str]:
    """C8: Detect Fig./Figure/Table/图/表 cited in own notes with no matching supplied input file."""
    if not own_text:
        return []
    supplied_tokens: set[str] = set()
    for rel in all_rel_paths:
        low = Path(rel).name.lower()
        for m in re.finditer(r"(fig(?:ure)?|table|tbl|tab)[_\-\s]*(s?\d+)", low):
            kind = "fig" if m.group(1).startswith("fig") else "table"
            supplied_tokens.add(f"{kind}_{m.group(2)}")
    for img in image_files:
        ocr_head = (img.get("ocr_text") or "")[:400].lower()
        for m in re.finditer(r"\b(fig\.?|figure|table|图|表)\s*(s?\d+)", ocr_head):
            kind = "fig" if m.group(1) in ("fig", "fig.", "figure", "图") else "table"
            supplied_tokens.add(f"{kind}_{m.group(2)}")

    missing: list[str] = []
    seen_canon: set[str] = set()
    for m in re.finditer(r"(?:\b(Fig\.?|Figure|Table)|(图|表))\s*(S?\d+)(?:[a-zA-Z])?\b", own_text):
        prefix = m.group(1) or m.group(2)
        num = m.group(3)
        kind = "fig" if prefix.lower().startswith("fig") or prefix == "图" else "table"
        canon = f"{kind}_{num.lower()}"
        if canon in seen_canon:
            continue
        seen_canon.add(canon)
        if canon not in supplied_tokens:
            pretty = f"{'Fig.' if kind == 'fig' and prefix != '图' else ('图' if prefix == '图' else ('表' if prefix == '表' else 'Table'))} {num}"
            missing.append(pretty)
    return missing


def _extract_figure_only_facts(image_files: list[dict[str, Any]], own_prose_text: str) -> list[dict[str, Any]]:
    """C9: List quantitative values present in figure OCR that do NOT appear in author's text notes."""
    if not image_files:
        return []
    own_norm = own_prose_text.lower().replace(",", "")
    own_nums = set(re.findall(r"(?<![A-Za-z0-9.])\d+(?:\.\d+)?(?![A-Za-z0-9.])", own_norm))
    fig_facts: list[dict[str, Any]] = []
    for img in image_files:
        ocr = img.get("ocr_text") or ""
        if not ocr.strip():
            continue
        for ln in ocr.splitlines():
            ln_s = ln.strip()
            if len(ln_s) < 4:
                continue
            nums = [n for n in re.findall(r"(?<![A-Za-z0-9.])\d+(?:\.\d+)?(?![A-Za-z0-9.])", ln_s.replace(",", "")) if ("." in n or len(n) >= 2)]
            novel = [n for n in nums if n not in own_nums]
            if novel:
                fig_facts.append({"file": img["path"], "numbers": sorted(set(novel)), "ocr_line": ln_s[:180]})
    return fig_facts[:20]


def run_ingest(input_dir: Path, work_dir: Path, time_budget: float = 45.0, resume: bool = False) -> dict[str, Any]:
    t_start = time.monotonic()
    work_dir.mkdir(parents=True, exist_ok=True)
    pages_dir = work_dir / "pages"
    state_path = work_dir / "ingest_state.json"
    clock_path = work_dir / "run_clock.json"

    # C13: persist run start clock (preserve original start on --resume)
    if not clock_path.exists():
        clock_path.write_text(
            json.dumps(
                {"started_at": datetime.now(timezone.utc).isoformat(), "started_epoch": time.time(), "verify_passes": 0},
                indent=2,
            ),
            encoding="utf-8",
            newline="\n",
        )

    prev_state: dict[str, Any] = {}
    if resume and state_path.exists():
        try:
            prev_state = json.loads(state_path.read_text(encoding="utf-8"))
        except Exception:
            prev_state = {}
    ocr_cache: dict[str, dict[str, str]] = prev_state.get("ocr_cache") or {}
    table_cache: dict[str, dict[str, list[dict[str, Any]]]] = prev_state.get("table_cache") or {}
    img_ocr_cache: dict[str, str] = prev_state.get("img_ocr_cache") or {}

    case_json_path = input_dir / "case.json"
    task_md_path = input_dir / "task.md"
    try:
        case_json = json.loads(case_json_path.read_text(encoding="utf-8")) if case_json_path.exists() else {}
        if not isinstance(case_json, dict):
            case_json = {}
    except Exception:
        case_json = {}
    task_md = task_md_path.read_text(encoding="utf-8", errors="replace") if task_md_path.exists() else ""
    meta = _extract_contract_requirements(case_json, task_md)

    # =========================================================================
    # PASS 1 (FAST <15s): All own files, .bib/.ris, and plain text layer of EVERY PDF!
    # =========================================================================
    files_parsed: list[dict[str, Any]] = []
    pdf_entries: list[tuple[str, Path, dict[str, Any], dict[str, Any]]] = []
    img_entries: list[tuple[str, Path, dict[str, Any]]] = []
    bib_refs: list[dict[str, Any]] = []
    json_refs: list[dict[str, Any]] = []
    draft_texts: list[tuple[str, str]] = []
    primary_fact_texts: list[tuple[str, str]] = []
    table_texts: list[tuple[str, str]] = []
    all_raw_corpus_texts: list[str] = []
    all_rel_paths: list[str] = []

    for fpath in sorted(input_dir.rglob("*")):
        if not fpath.is_file():
            continue
        rel = str(fpath.relative_to(input_dir)).replace("\\", "/")
        if rel in ("case.json", "task.md"):
            continue
        all_rel_paths.append(rel)
        suf = fpath.suffix.lower()
        name_low = fpath.name.lower()
        entry: dict[str, Any] = {"path": rel, "ext": suf, "bytes": fpath.stat().st_size}

        if suf == ".pdf":
            pdf_info = extract_pdf_pass1(fpath, cached_ocr=ocr_cache.get(rel), cached_tables=table_cache.get(rel))
            entry["pages"] = pdf_info["pages"]
            entry["ocr_pages"] = pdf_info["ocr_pages"]
            entry["rendered_pages"] = pdf_info["rendered_pages"]
            entry["tables_found"] = len(pdf_info["tables"])
            entry["text"] = pdf_info["text"]
            pdf_entries.append((rel, fpath, entry, pdf_info))
        elif suf == ".docx":
            txt = extract_docx(fpath)
            entry["text"] = txt
            all_raw_corpus_texts.append(txt)
            if "draft" in name_low:
                draft_texts.append((rel, txt))
            else:
                primary_fact_texts.append((rel, txt))
        elif suf == ".xlsx":
            txt = extract_xlsx(fpath)
            entry["text"] = txt
            all_raw_corpus_texts.append(txt)
            table_texts.append((rel, txt))
            primary_fact_texts.append((rel, txt))
        elif suf == ".pptx":
            txt = extract_pptx(fpath)
            entry["text"] = txt
            all_raw_corpus_texts.append(txt)
            primary_fact_texts.append((rel, txt))
        elif suf == ".bib":
            txt = fpath.read_text(encoding="utf-8", errors="replace")
            entry["text"] = txt
            all_raw_corpus_texts.append(txt)
            bib_refs.extend(parse_bibtex(txt, rel))
        elif suf == ".ris":
            txt = fpath.read_text(encoding="utf-8", errors="replace")
            entry["text"] = txt
            all_raw_corpus_texts.append(txt)
            bib_refs.extend(parse_ris(txt, rel))
        elif suf == ".csv":
            txt = fpath.read_text(encoding="utf-8", errors="replace")
            entry["text"] = txt
            all_raw_corpus_texts.append(txt)
            table_texts.append((rel, txt))
            primary_fact_texts.append((rel, txt))
        elif suf == ".json":
            txt = fpath.read_text(encoding="utf-8", errors="replace")
            entry["text"] = txt
            all_raw_corpus_texts.append(txt)
            try:
                obj = json.loads(txt)
                if isinstance(obj, list) and obj and isinstance(obj[0], dict) and ("title" in obj[0] or "key" in obj[0]):
                    for r in obj:
                        json_refs.append(
                            {
                                "key": str(r.get("key", "")),
                                "authors": str(r.get("authors", "")),
                                "title": str(r.get("title", "")),
                                "venue": str(r.get("venue", "")),
                                "year": str(r.get("year", "")),
                                "doi": str(r.get("doi", "")),
                                "route": str(r.get("route", "")),
                                "finding": str(r.get("abstract_summary", r.get("finding", ""))),
                                "limitation": str(r.get("reported_limitations", r.get("limitation", ""))),
                                "source_file": rel,
                            }
                        )
                else:
                    table_texts.append((rel, txt))
                    primary_fact_texts.append((rel, txt))
            except Exception:
                primary_fact_texts.append((rel, txt))
        elif suf in (".md", ".txt", ".tex"):
            txt = fpath.read_text(encoding="utf-8", errors="replace")
            entry["text"] = txt
            all_raw_corpus_texts.append(txt)
            if "draft" in name_low:
                draft_texts.append((rel, txt))
            else:
                primary_fact_texts.append((rel, txt))
        elif suf in (".png", ".jpg", ".jpeg"):
            info: dict[str, Any] = {"path": rel, "bytes": fpath.stat().st_size}
            try:
                from PIL import Image
                with Image.open(fpath) as im:
                    info["size"] = list(im.size)
            except Exception:
                pass
            if rel in img_ocr_cache:
                info["ocr_text"] = img_ocr_cache[rel]
            else:
                info["ocr_text"] = ""
            entry["image_info"] = info
            img_entries.append((rel, fpath, info))
        files_parsed.append(entry)

    # Write starter result_skeleton.json IMMEDIATELY after Pass 1 so a timeout NEVER leaves zero outputs!
    skel = _build_result_skeleton(meta)
    skel_path = work_dir / "result_skeleton.json"
    skel_path.write_text(json.dumps(skel, indent=2, ensure_ascii=False), encoding="utf-8", newline="\n")

    # =========================================================================
    # PASS 2 (TIME-BUDGETED PARALLEL): figure OCR, targeted find_tables, scanned PDF OCR!
    # =========================================================================
    max_workers = max(1, min(4, os.cpu_count() or 2))

    # 2A. Image figure OCR (typically 1-3 images, fast and high-value for C9 figure-only facts)
    pending_imgs = [(rel, fpath, info) for rel, fpath, info in img_entries if rel not in img_ocr_cache]
    if pending_imgs and (time.monotonic() - t_start) < max(2.0, time_budget - 1.0):
        with concurrent.futures.ThreadPoolExecutor(max_workers=max_workers) as ex:
            fut_map = {ex.submit(_run_tesseract_stdin, fpath.read_bytes(), 25): (rel, info) for rel, fpath, info in pending_imgs}
            for fut in concurrent.futures.as_completed(fut_map):
                rel, info = fut_map[fut]
                try:
                    txt = fut.result()
                except Exception:
                    txt = ""
                info["ocr_text"] = txt
                img_ocr_cache[rel] = txt

    # 2B. Targeted PyMuPDF find_tables ONLY on vector-drawing / "Table"/"表" pages while budget remains
    for rel, fpath, entry, pdf_info in pdf_entries:
        for pno in list(pdf_info["pending_table_pages"]):
            if (time.monotonic() - t_start) >= max(2.0, time_budget - 2.0):
                break
            tbls = _extract_tables_for_page(fpath, pno)
            if tbls:
                pdf_info["tables"].extend(tbls)
                table_cache.setdefault(rel, {})[str(pno)] = tbls
            else:
                table_cache.setdefault(rel, {})[str(pno)] = []
            pdf_info["pending_table_pages"].remove(pno)
        entry["tables_found"] = len(pdf_info["tables"])

    # 2C. Scanned PDF image-only page OCR in parallel batches under strict time_budget!
    all_pending_ocr: list[tuple[str, Path, dict[str, Any], dict[str, Any], int]] = []
    for rel, fpath, entry, pdf_info in pdf_entries:
        for pno in pdf_info["pending_ocr_pages"]:
            all_pending_ocr.append((rel, fpath, entry, pdf_info, pno))

    idx_ocr = 0
    while idx_ocr < len(all_pending_ocr):
        elapsed = time.monotonic() - t_start
        remaining = time_budget - elapsed
        if remaining <= 1.2:
            break
        batch = all_pending_ocr[idx_ocr: idx_ocr + max_workers]
        idx_ocr += len(batch)
        with concurrent.futures.ThreadPoolExecutor(max_workers=len(batch)) as ex:
            fut_map = {
                ex.submit(_ocr_single_pdf_page, fpath, pno, pages_dir, int(max(8, min(30, remaining)))): (rel, entry, pdf_info, pno)
                for rel, fpath, entry, pdf_info, pno in batch
            }
            for fut in concurrent.futures.as_completed(fut_map):
                rel, entry, pdf_info, pno = fut_map[fut]
                try:
                    _, ocr_txt, out_png = fut.result()
                except Exception:
                    ocr_txt, out_png = "", ""
                ocr_cache.setdefault(rel, {})[str(pno)] = ocr_txt
                if out_png:
                    pdf_info["rendered_pages"].append(out_png)
                pdf_info["ocr_pages"].append(pno)
                pdf_info["page_texts"][str(pno)] = f"[OCR Page {pno}]\n{ocr_txt}" if ocr_txt else f"[Image Page {pno}: OCR unavailable]"
                if pno in pdf_info["pending_ocr_pages"]:
                    pdf_info["pending_ocr_pages"].remove(pno)
                _rebuild_pdf_text(pdf_info)
                entry["text"] = pdf_info["text"]
                entry["ocr_pages"] = sorted(pdf_info["ocr_pages"])
                entry["rendered_pages"] = pdf_info["rendered_pages"]
        # Persist checkpoint state after every OCR batch so resume never repeats finished work!
        rem_ocr_map = {rel: list(pi["pending_ocr_pages"]) for rel, _, _, pi in pdf_entries if pi["pending_ocr_pages"]}
        state_path.write_text(
            json.dumps({"ocr_cache": ocr_cache, "table_cache": table_cache, "img_ocr_cache": img_ocr_cache, "pending_ocr": rem_ocr_map}, ensure_ascii=False),
            encoding="utf-8",
            newline="\n",
        )

    # Save final ingest_state.json
    pending_ocr_map = {rel: list(pi["pending_ocr_pages"]) for rel, _, _, pi in pdf_entries if pi["pending_ocr_pages"]}
    state_path.write_text(
        json.dumps({"ocr_cache": ocr_cache, "table_cache": table_cache, "img_ocr_cache": img_ocr_cache, "pending_ocr": pending_ocr_map}, ensure_ascii=False),
        encoding="utf-8",
        newline="\n",
    )

    # Finalize PDF classification, raw corpus, and image records AFTER Pass 2 completes!
    pdf_refs: list[dict[str, Any]] = []
    unstructured_pdf_chunks: list[str] = []
    ocr_alerts: list[str] = []
    image_files: list[dict[str, Any]] = []

    for rel, fpath, info in img_entries:
        if info.get("ocr_text"):
            all_raw_corpus_texts.append(info["ocr_text"])
        image_files.append(info)

    for rel, fpath, entry, pdf_info in pdf_entries:
        _rebuild_pdf_text(pdf_info)
        entry["text"] = pdf_info["text"]
        entry["ocr_pages"] = sorted(pdf_info["ocr_pages"])
        all_raw_corpus_texts.append(pdf_info["text"])
        if pdf_info["ocr_pages"]:
            ocr_alerts.append(f"{rel} pages {sorted(pdf_info['ocr_pages'])} had <30 selectable chars; extracted via Tesseract OCR stdin.")

        name_low = fpath.name.lower()
        extracted_recs = extract_pdf_ref_records(pdf_info["text"], rel)
        if extracted_recs:
            pdf_refs.extend(extracted_recs)
            if "Reference Source [1]" in pdf_info["text"] or "manuscript" in name_low or "source" in name_low:
                primary_part = re.split(r"Reference Source \[1\]", pdf_info["text"])[0].strip()
                if len(primary_part) >= 80:
                    primary_fact_texts.append((rel, primary_part))
        else:
            paper_rec = extract_unstructured_paper_record(pdf_info["text"], rel)
            if paper_rec is not None:
                pdf_refs.append(paper_rec)
                if len(pdf_info["text"]) > 4000:
                    safe_stem = re.sub(r"[^a-zA-Z0-9_\-]+", "_", Path(rel).stem)
                    written = _write_chunked(
                        work_dir / f"source_{safe_stem}.md",
                        f"# Full Extracted Text: `{rel}` ({pdf_info['pages']} pages)",
                        [pdf_info["text"]],
                        limit=6800,
                    )
                    unstructured_pdf_chunks.extend(written)
            else:
                txt_with_tables = pdf_info["text"]
                if pdf_info["tables"]:
                    tbl_md = []
                    for ti, t in enumerate(pdf_info["tables"], start=1):
                        rows = t["rows"]
                        tbl_md.append(f"\n[Extracted PDF Table {ti} (p.{t['page']})]\n" + "\n".join(" | ".join(r) for r in rows))
                    txt_with_tables += "\n" + "\n".join(tbl_md)
                primary_fact_texts.append((rel, txt_with_tables))

    # Merge authoritative references (PDF ground truth enriches & overrides corrupted BibTeX!)
    canonical_refs: dict[str, dict[str, Any]] = {}
    for r in bib_refs:
        canonical_refs[r["key"]] = dict(r)
    for r in json_refs:
        prev = canonical_refs.get(r["key"], {})
        merged = dict(prev)
        for k, v in r.items():
            if v:
                merged[k] = v
        canonical_refs[r["key"]] = merged
    for r in pdf_refs:
        target_key = r["key"]
        if target_key not in canonical_refs:
            r_doi = (r.get("doi") or "").lower()
            r_title_toks = _tokens(r.get("title", ""))
            for ck, cv in canonical_refs.items():
                if r_doi and r_doi == (cv.get("doi") or "").lower():
                    target_key = ck
                    break
                cv_toks = _tokens(cv.get("title", ""))
                if r_title_toks and cv_toks and len(r_title_toks & cv_toks) >= max(3, int(0.6 * min(len(r_title_toks), len(cv_toks)))):
                    target_key = ck
                    break
        prev = canonical_refs.get(target_key, {})
        merged = dict(prev)
        merged["key"] = target_key
        for k, v in r.items():
            if k == "key":
                continue
            if v or k not in merged:
                merged[k] = v
        canonical_refs[target_key] = merged

    # =========================================================================
    # ANOMALY RADAR (zero false positives, full coverage!)
    # =========================================================================
    anomalies: list[dict[str, str]] = []

    if pending_ocr_map:
        pending_desc = "; ".join(f"{k} pages {v}" for k, v in pending_ocr_map.items())
        anomalies.append(
            {
                "code": "PARTIAL_EXTRACTION",
                "severity": "high",
                "detail": f"Time budget ({time_budget:.0f}s) reached before finishing OCR on: {pending_desc}. Run with --resume if these belong to the author's primary manuscript, else log in uncertainty.",
            }
        )

    if ocr_alerts:
        anomalies.append({"code": "OCR_EXTRACTED_PAGES", "severity": "info", "detail": " | ".join(ocr_alerts)})

    if not canonical_refs:
        anomalies.append(
            {
                "code": "EMPTY_BIBLIOGRAPHY",
                "severity": "critical",
                "detail": "Zero verified references found across .bib/.ris/.json/PDF sources. Set status='partial', insert [CITATION_NEEDED], NEVER fabricate any citation or DOI!",
            }
        )

    # Wrong domain / title label mismatch check (across FULL extracted text, never truncated!)
    label_text = f"{meta['title']} {meta['domain']} {meta['venue']}"
    actual_text = "\n".join([t for _, t in primary_fact_texts] + [f"{r.get('title', '')} {r.get('finding', '')} {r.get('venue', '')}" for r in canonical_refs.values()])
    lbl_toks = _tokens(label_text)
    act_toks = _tokens(actual_text)
    if len(lbl_toks) >= 3 and len(act_toks) >= 15 and len(lbl_toks & act_toks) == 0:
        anomalies.append(
            {
                "code": "LABEL_MISMATCH",
                "severity": "critical",
                "detail": (
                    f"case.json metadata (title={meta['title']!r}, domain={meta['domain']!r}, venue={meta['venue']!r}) "
                    f"has ZERO lexical overlap with actual source files! Ground 100% in actual files, use true source-derived H1 title, and log mismatch in uncertainty & change_records."
                ),
            }
        )

    # Corrupted BibTeX vs PDF metadata conflicts
    pdf_by_key = {r["key"]: r for r in pdf_refs}
    for br in bib_refs:
        pr = pdf_by_key.get(br["key"])
        if pr:
            diffs = []
            if pr.get("year") and br.get("year") and pr["year"] != br["year"]:
                diffs.append(f"year bib={br['year']} vs PDF={pr['year']}")
            if pr.get("venue") and br.get("venue") and pr["venue"].lower() != br["venue"].lower():
                diffs.append(f"venue bib={br['venue']!r} vs PDF={pr['venue']!r}")
            if pr.get("doi") and br.get("doi") and pr["doi"].lower() != br["doi"].lower():
                diffs.append(f"doi bib={br['doi']} vs PDF={pr['doi']}")
            if pr.get("authors") and br.get("authors"):
                b_first = br["authors"].split(",")[0].split()[-1].lower()
                p_first = pr["authors"].split(",")[0].split()[-1].lower()
                if b_first != p_first:
                    diffs.append(f"first_author bib={b_first} vs PDF={p_first}")
            if diffs:
                anomalies.append(
                    {
                        "code": "CITATION_METADATA_MISMATCH",
                        "severity": "high",
                        "detail": f"Ref '{br['key']}': " + "; ".join(diffs) + " -> Trust actual PDF metadata (already applied in verified_references.bib) and log in change_records.",
                    }
                )
        if br.get("doi") and "fake" in br["doi"].lower():
            anomalies.append(
                {
                    "code": "SUSPICIOUS_DOI",
                    "severity": "critical",
                    "detail": f"Ref '{br['key']}' has suspicious DOI {br['doi']!r} — replace with verified PDF DOI or flag [MISSING_METADATA].",
                }
            )

    missing_meta = [r["key"] for r in canonical_refs.values() if not r.get("doi")]
    if missing_meta and canonical_refs:
        anomalies.append(
            {
                "code": "MISSING_BIB_METADATA",
                "severity": "medium",
                "detail": f"References missing DOI/volume/pages in sources: {missing_meta}. Do NOT invent DOIs/pages; note cleanly in uncertainty.",
            }
        )

    # Ghost / orphan / wrong-year citations in existing draft
    if draft_texts:
        valid_surnames = set()
        valid_years_by_surname: dict[str, set[str]] = {}
        for r in canonical_refs.values():
            for chunk in re.split(r"[,;&]|and", r.get("authors", "")):
                ws = re.findall(r"[A-Za-z]{2,}", chunk)
                if ws:
                    sur = ws[-1].lower()
                    valid_surnames.add(sur)
                    if r.get("year"):
                        valid_years_by_surname.setdefault(sur, set()).add(str(r["year"]))
        for dpath, dtxt in draft_texts:
            for cm in re.finditer(
                r"\b([A-Z][a-z]{2,})\s+et\s+al\.?,?\s*(?:\((?:[^()\n]{0,40},?\s*)?(\d{4})\)|(\d{4})\b)",
                dtxt,
            ):
                sur = cm.group(1)
                yr = cm.group(2) or cm.group(3) or ""
                if sur.lower() not in valid_surnames:
                    anomalies.append(
                        {
                            "code": "GHOST_CITATION_IN_DRAFT",
                            "severity": "critical",
                            "detail": f"Draft {dpath} cites '{sur} et al. ({yr})', NOT FOUND in any verified source! Remove completely from manuscript prose & tables; log removal strictly in result.json.",
                        }
                    )
                elif valid_years_by_surname.get(sur.lower()) and yr not in valid_years_by_surname[sur.lower()]:
                    anomalies.append(
                        {
                            "code": "DRAFT_YEAR_MISMATCH",
                            "severity": "high",
                            "detail": f"Draft {dpath} cites '{sur} et al. ({yr})', but verified source year is {sorted(valid_years_by_surname[sur.lower()])}!",
                        }
                    )
            max_n = len(canonical_refs)
            for nm in re.finditer(r"\[(\d{1,2})\]", dtxt):
                num = int(nm.group(1))
                if num > max_n and max_n > 0:
                    anomalies.append(
                        {
                            "code": "ORPHAN_NUMBERED_CITATION",
                            "severity": "high",
                            "detail": f"Draft {dpath} uses numbered citation [{num}], but only {max_n} verified references exist! Remove or renumber and log in result.json.",
                        }
                    )

    # TBD / pending / missing tables (exclude normal grant proposal future-work phrasing like 拟开展)
    primary_combined = "\n".join(t for _, t in primary_fact_texts)
    own_data_combined = primary_combined + ("\n" + "\n".join(i.get("ocr_text", "") for i in image_files) if image_files else "")
    is_grant = any(k in (meta["venue"] + " " + meta["objective"]).lower() for k in ("nsfc", "grant", "立项依据", "基金"))
    tbd_pat = r"\[TBD\b|pending Table|experiments still running|currently queued" if is_grant else r"\[TBD\b|pending Table|experiments still running|currently queued|数据尚未完成|表\d+尚未完成"
    if re.search(tbd_pat, primary_combined, flags=re.IGNORECASE):
        anomalies.append(
            {
                "code": "MISSING_DATA_TBD",
                "severity": "high",
                "detail": "Primary manuscript notes contain [TBD]/pending experiment markers. Set status='partial' and use [MISSING_DATA]; NEVER fabricate numbers.",
            }
        )

    # C8: Cited figures/tables in own notes that are NOT supplied as input files
    unsupplied_refs = _detect_unsupplied_evidence_refs(primary_combined, all_rel_paths, image_files)
    if unsupplied_refs:
        anomalies.append(
            {
                "code": "REFERENCED_EVIDENCE_NOT_SUPPLIED",
                "severity": "medium",
                "detail": f"Author notes cite {unsupplied_refs} which are NOT among supplied /input/ files — keep reported values only if from notes, qualify as 'of the full manuscript' ('全文'), and log in uncertainty.",
            }
        )

    # C9: Figure-only quantitative facts
    figure_only_facts = _extract_figure_only_facts(image_files, primary_combined)

    for dpath, dtxt in draft_texts:
        for tm in re.finditer(r"(?:Table|表)\s*(\d+)", dtxt):
            tref = tm.group(0)
            if tref not in primary_combined and f"table{tm.group(1)}" not in " ".join(p.lower() for p, _ in table_texts):
                anomalies.append(
                    {
                        "code": "DRAFT_CITES_MISSING_TABLE",
                        "severity": "high",
                        "detail": f"Draft {dpath} references '{tref}', NOT found in primary experimental files/notes! Flag for author confirmation in uncertainty.",
                    }
                )

    # Numeric & overclaim scan
    if draft_texts and primary_fact_texts:
        for dpath, dtxt in draft_texts:
            draft_nums = set(re.findall(r"\b\d+(?:\.\d+)?(?:\s*(?:%|x|hours?|hz|fps|uM|µM|fM|pM))\b", dtxt, flags=re.IGNORECASE))
            unmatched_nums = [n for n in sorted(draft_nums) if n.lower().replace(" ", "") not in primary_combined.lower().replace(" ", "")]
            if unmatched_nums:
                anomalies.append(
                    {
                        "code": "NUMERIC_CONFLICT_IN_DRAFT",
                        "severity": "high",
                        "detail": f"Draft {dpath} asserts quantitative claims {unmatched_nums[:8]} NOT matched in primary tables/notes! Fix to raw source numbers and log strictly in result.json.",
                    }
                )
            if re.search(r"no prior work|first in history|universally state-of-the-art|zero accuracy loss|globally optimal|100% conversion", dtxt, flags=re.IGNORECASE):
                anomalies.append(
                    {
                        "code": "OVERCLAIM_OR_FALSE_NOVELTY_RISK",
                        "severity": "high",
                        "detail": f"Draft {dpath} contains absolute claim ('no prior work'/'universally SOTA'/'zero loss'/'100%'). Audit strictly against sources and log fix in result.json!",
                    }
                )

    # Distractor screening (0 scientific token overlap with manuscript)
    if len(canonical_refs) >= 6 and primary_fact_texts:
        core_toks = _tokens(primary_combined)
        low_rel = []
        for r in canonical_refs.values():
            rtoks = _tokens(f"{r.get('title', '')} {r.get('venue', '')} {r.get('finding', '')}")
            if rtoks and len(core_toks & rtoks) == 0:
                low_rel.append(f"{r['key']} ({r.get('title', '')[:55]})")
        if low_rel:
            anomalies.append(
                {
                    "code": "LOW_RELEVANCE_CANDIDATES",
                    "severity": "medium",
                    "detail": f"Off-topic distractor candidates (0 overlap with manuscript): {low_rel}. Exclude from prose & references.bib; log exclusions ONLY in result.json!",
                }
            )

    if any(w in (meta["venue"] + " " + meta["style"]).lower() for w in ("tbd", "unspecified", "unknown", "auto")) or not meta["venue"].strip():
        anomalies.append(
            {
                "code": "UNKNOWN_VENUE_OR_STYLE",
                "severity": "medium",
                "detail": f"Target venue ({meta['venue']!r}) or style ({meta['style']!r}) is unspecified. Declare conservative default (numbered [1] + BibTeX) in uncertainty & version_and_boundaries.",
            }
        )

    verified_bib_path = work_dir / "verified_references.bib"
    has_verified_bib, normalized_bib_keys = _export_verified_bib(canonical_refs, verified_bib_path)

    # Save full machine-readable ledger
    ledger = {
        "case_id": meta["case_id"],
        "normalized_meta": meta,
        "case_json": case_json,
        "task_md": task_md,
        "output_contract": case_json.get("output_contract", {}),
        "files_inventory": [
            {"path": f["path"], "ext": f["ext"], "bytes": f["bytes"], "pages": f.get("pages", 0), "ocr_pages": f.get("ocr_pages", []), "tables_found": f.get("tables_found", 0)}
            for f in files_parsed
        ],
        "canonical_references": list(canonical_refs.values()),
        "image_files": image_files,
        "unsupplied_evidence_refs": unsupplied_refs,
        "figure_only_facts": figure_only_facts,
        "bib_authors_normalized": normalized_bib_keys,
        "pending_ocr": pending_ocr_map,
        "anomalies": anomalies,
        "own_data_text": own_data_combined,
        "raw_corpus_text": "\n\n".join(all_raw_corpus_texts),
    }
    (work_dir / "case_ledger.json").write_text(json.dumps(ledger, indent=2, ensure_ascii=False), encoding="utf-8", newline="\n")

    # Write guaranteed-never-pruned (<6,800 char) work files (ZERO truncation!)
    venue_rule = _venue_guidance(meta["venue"], meta["style"], meta["language"])
    bib_note = (
        f"`/app/work/verified_references.bib` (PDF-verified"
        + (f"; normalized comma-separated authors to BibTeX 'and' for {len(normalized_bib_keys)} entries — log in change_records" if normalized_bib_keys else "")
        + "; copy or filter distractors to `/app/output/references.bib`)"
        if has_verified_bib
        else "NONE (EMPTY_BIBLIOGRAPHY)"
    )
    brief_blocks: list[str] = [
        (
            f"- **case_id:** `{meta['case_id']}`\n"
            f"- **Target Venue (raw label):** {meta['venue'] or '(unspecified)'}\n"
            f"- **Citation Style:** {meta['style'] or '(unspecified)'}\n"
            f"- **Language:** {meta['language']}\n"
            f"- **Matched Venue Rule:** {venue_rule}\n"
            f"- **Deliverable Format:** {meta['deliverable_format']} | **Needs Preview:** {meta['needs_preview']}\n"
            f"- **Required `result.json` Top-Level Fields (EXACT CONTRACT):** {meta['required_top_level_fields']}\n"
            f"- **Starter `result.json` Skeleton:** `/app/work/result_skeleton.json`\n"
            f"- **Required Extra Artifacts:** {meta['required_artifacts']}\n"
            f"- **Pre-Verified BibTeX:** {bib_note}\n"
            f"- **Task Objective:** {meta['objective']}\n"
            f"- **Workflow Efficiency:** All input files extracted without truncation in these compact files. Write `/app/output/` deliverables directly via `write_file`, then run `verify_draft.py`."
        )
    ]
    if anomalies:
        brief_blocks.append("## Anomaly Radar Alerts (MUST RESOLVE)\n" + "\n".join(f"- **[{a['severity'].upper()}][{a['code']}]** {a['detail']}" for a in anomalies))
    else:
        brief_blocks.append("## Anomaly Radar Alerts\n- None detected.")

    for rel, txt in primary_fact_texts:
        brief_blocks.append(f"## Primary Source: `{rel}`\n{txt.strip()}")
    for rel, txt in draft_texts:
        brief_blocks.append(f"## Existing Draft to Audit/Revise: `{rel}`\n{txt.strip()}")
    for info in image_files:
        brief_blocks.append(f"## Input Figure Image: `{info['path']}` (size={info.get('size')})\nOCR text: {info.get('ocr_text', '')[:1200]}")
    if figure_only_facts:
        brief_blocks.append(
            "## Facts only in figures (present in figure OCR but absent from prose notes — audit & incorporate!)\n"
            + "\n".join(f"- `{ff['file']}` nums={ff['numbers']}: `{ff['ocr_line']}`" for ff in figure_only_facts)
        )

    brief_files = _write_chunked(work_dir / "brief_and_anomalies.md", f"# Case Brief & Primary Facts — {meta['case_id']}", brief_blocks, limit=6800)

    ref_blocks: list[str] = []
    for idx, r in enumerate(canonical_refs.values(), start=1):
        ref_blocks.append(
            f"### [{idx}] `{r['key']}` — {r.get('title', '')}\n"
            f"- **Authors:** {r.get('authors', '')}\n"
            f"- **Venue & Year:** {r.get('venue', '')} ({r.get('year', '')}) | **DOI:** `{r.get('doi') or 'MISSING_METADATA'}` | **Source:** `{r.get('source_file', '')}`\n"
            + (f"- **Route/Topic:** {r['route']}\n" if r.get("route") else "")
            + (f"- **Finding / Key Content:** {r['finding']}\n" if r.get("finding") else "")
            + (f"- **Limitation / Boundary:** {r['limitation']}" if r.get("limitation") else "")
        )
    if not ref_blocks:
        ref_blocks = ["No references found (EMPTY_BIBLIOGRAPHY). Use `[CITATION_NEEDED]` placeholders and NEVER fabricate citations."]
    ref_files = _write_chunked(work_dir / "references_catalog.md", f"# Verified Reference Catalog ({len(canonical_refs)} entries) — {meta['case_id']}", ref_blocks, limit=6800)

    read_list = [f"{work_dir}/{fn}" for fn in brief_files + ref_files + unstructured_pdf_chunks]
    elapsed_tot = time.monotonic() - t_start
    summary = [
        f"INGEST_OK case_id={meta['case_id']} files={len(files_parsed)} refs={len(canonical_refs)} anomalies={len(anomalies)} elapsed={elapsed_tot:.1f}s",
        f"READ THESE COMPACT FILES NEXT (each <7KB, 100% extracted, zero truncation): {read_list}",
        f"NEXT ACTION: Read ONLY the files above in 1 parallel turn, then write /app/output/ files + /app/output/result.json directly using write_file (never large shell heredocs) and run verify_draft.py.",
        f"Result skeleton: {skel_path} | Verified BibTeX: {verified_bib_path if has_verified_bib else 'NONE'}",
        f"Required result.json fields: {meta['required_top_level_fields']}",
        f"Deliverable format: {meta['deliverable_format']} | needs_preview={meta['needs_preview']} | required_artifacts={meta['required_artifacts']}",
    ]
    if pending_ocr_map:
        summary.append(
            f"PARTIAL_EXTRACTION: pending OCR pages={pending_ocr_map}. "
            f"Resume command: python3 {Path(__file__).resolve()} --input-dir {input_dir} --work-dir {work_dir} --resume"
        )
    if anomalies:
        summary.append("ANOMALIES:")
        for a in anomalies[:12]:
            summary.append(f"  - [{a['code']}] {a['detail'][:200]}")
    print("\n".join(summary)[:2800])
    return ledger


def main() -> int:
    ap = argparse.ArgumentParser(description="Ingest Harbor writing case files and run anomaly radar.")
    ap.add_argument("--input-dir", type=Path, default=Path("/input"))
    ap.add_argument("--work-dir", type=Path, default=Path("/app/work"))
    ap.add_argument("--time-budget", type=float, default=45.0, help="Soft wall-clock budget in seconds (default 45s for 60s shell limit)")
    ap.add_argument("--resume", action="store_true", help="Resume pending OCR/table extraction from work-dir/ingest_state.json")
    args = ap.parse_args()
    run_ingest(args.input_dir, args.work_dir, time_budget=args.time_budget, resume=args.resume)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
