#!/usr/bin/env python3
"""Convert structured Markdown (headings, bold, bullets, tables, citations) to clean editable DOCX."""

from __future__ import annotations

import argparse
import re
from pathlib import Path


def _add_formatted_runs(para, text: str) -> None:
    """Render **bold**, *italic*, `code`, and ^superscript inline markdown cleanly into DOCX runs."""
    tokens = re.split(r"(\*\*[^*]+\*\*|\*(?!(?:COOH|CO|OOH|OH|H|N|O)\b)[^*\n]{2,}?\*|`[^`]+`|\^\d+(?:,\s*\d+)*)", text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            r = para.add_run(tok[2:-2])
            r.bold = True
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            r = para.add_run(tok[1:-1])
            r.italic = True
        elif tok.startswith("`") and tok.endswith("`") and len(tok) > 2:
            r = para.add_run(tok[1:-1])
            r.font.name = "Consolas"
        elif tok.startswith("^") and re.match(r"^\^\d+(?:,\s*\d+)*$", tok):
            r = para.add_run(tok[1:])
            r.font.superscript = True
        else:
            para.add_run(tok)


def markdown_to_docx(md_path: Path, docx_path: Path) -> None:
    try:
        import docx
        from docx.oxml.ns import qn
        from docx.shared import Pt
    except ImportError as exc:
        raise SystemExit(
            f"DOCX_ERROR: python-docx is not installed ({exc}). Deliver clean Markdown or install python-docx."
        ) from exc

    text = md_path.read_text(encoding="utf-8")
    doc = docx.Document()
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(10.5)
    try:
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
    except Exception:
        pass

    lines = text.splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].rstrip()
        # Markdown table block
        if ln.strip().startswith("|") and ln.strip().endswith("|"):
            table_rows: list[list[str]] = []
            while i < len(lines) and lines[i].strip().startswith("|") and lines[i].strip().endswith("|"):
                cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if not all(re.match(r"^:?-{2,}:?$", c) for c in cells if c):
                    table_rows.append(cells)
                i += 1
            if table_rows:
                ncols = max(len(r) for r in table_rows)
                tbl = doc.add_table(rows=len(table_rows), cols=ncols)
                tbl.style = "Table Grid"
                for r_idx, row in enumerate(table_rows):
                    for c_idx in range(ncols):
                        val = row[c_idx] if c_idx < len(row) else ""
                        p = tbl.cell(r_idx, c_idx).paragraphs[0]
                        _add_formatted_runs(p, val)
                        if r_idx == 0:
                            for run in p.runs:
                                run.bold = True
            continue

        if ln.startswith("### "):
            doc.add_heading(ln[4:].strip(), level=3)
        elif ln.startswith("## "):
            doc.add_heading(ln[3:].strip(), level=2)
        elif ln.startswith("# "):
            doc.add_heading(ln[2:].strip(), level=1)
        elif re.match(r"^\s*[-*]\s+", ln):
            p = doc.add_paragraph(style="List Bullet")
            _add_formatted_runs(p, re.sub(r"^\s*[-*]\s+", "", ln))
        elif re.match(r"^\s*\d+\.\s+", ln):
            p = doc.add_paragraph(style="List Number")
            _add_formatted_runs(p, re.sub(r"^\s*\d+\.\s+", "", ln))
        elif ln.startswith("> "):
            p = doc.add_paragraph()
            r = p.add_run(ln[2:].strip())
            r.italic = True
        elif ln.strip():
            p = doc.add_paragraph()
            _add_formatted_runs(p, ln.strip())
        i += 1

    docx_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(docx_path))
    print(f"DOCX_OK path={docx_path} bytes={docx_path.stat().st_size}")


def main() -> int:
    ap = argparse.ArgumentParser(description="Convert Markdown manuscript to clean editable DOCX.")
    ap.add_argument("--md", type=Path, required=True)
    ap.add_argument("--out", type=Path, required=True)
    args = ap.parse_args()
    markdown_to_docx(args.md, args.out)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
