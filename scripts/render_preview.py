#!/usr/bin/env python3
"""Publication-grade visual preview renderer (.md / .docx / .tex -> PDF + PNG previews).

- Native xelatex/pdflatex (+ bibtex + 2x recompile) or LibreOffice (soffice) when available.
- Zero-failure styled PyMuPDF fallback with:
  * Real LaTeX table/citation/cross-ref/math resolution (using companion .bib)
  * True XML document-order DOCX extraction (interleaved paragraphs & tables)
  * Real bordered/shaded CJK tables & multi-block typography via system CJK font
  * Clean inline italics, bold, Unicode/HTML sub/superscripts, inline math, and unified blockquotes.
"""

from __future__ import annotations

import argparse
import html
import io
import re
import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Any


def _find_cjk_font() -> Path | None:
    for cand in (
        Path("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"),
        Path("/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc"),
        Path("/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc"),
        Path("/usr/share/fonts/truetype/arphic/uming.ttc"),
        Path("C:/Windows/Fonts/msyh.ttc"),
        Path("C:/Windows/Fonts/simhei.ttf"),
        Path("C:/Windows/Fonts/simsun.ttc"),
    ):
        if cand.exists():
            return cand
    return None


LATEX_MATH_SYMBOLS = [
    (r"\\rightarrow|\\to\b", "→"),
    (r"\\leftarrow", "←"),
    (r"\\leftrightarrow", "↔"),
    (r"\\times\b", "×"),
    (r"\\cdot\b", "·"),
    (r"\\pm\b", "±"),
    (r"\\approx\b", "≈"),
    (r"\\sim\b", "~"),
    (r"\\leq\b|\\le\b", "≤"),
    (r"\\geq\b|\\ge\b", "≥"),
    (r"\\neq\b|\\ne\b", "≠"),
    (r"\\infty\b", "∞"),
    (r"\\ell\b", "ℓ"),
    (r"\\lambda\b", "λ"),
    (r"\\alpha\b", "α"),
    (r"\\beta\b", "β"),
    (r"\\gamma\b", "γ"),
    (r"\\delta\b", "δ"),
    (r"\\Delta\b", "Δ"),
    (r"\\varepsilon\b|\\epsilon\b", "ε"),
    (r"\\mu\b", "μ"),
    (r"\\sigma\b", "σ"),
    (r"\\tau\b", "τ"),
    (r"\\theta\b", "θ"),
    (r"\\eta\b", "η"),
    (r"\\rho\b", "ρ"),
    (r"\\omega\b", "ω"),
    (r"\\Omega\b", "Ω"),
    (r"\\pi\b", "π"),
    (r"\\phi\b|\\varphi\b", "φ"),
    (r"\\circ\b", "°"),
    (r"\\approx\b", "≈"),
    (r"\\equiv\b", "≡"),
    (r"\\propto\b", "∝"),
    (r"\\in\b", "∈"),
    (r"\\notin\b", "∉"),
    (r"\\subset\b", "⊂"),
    (r"\\subseteq\b", "⊆"),
    (r"\\forall\b", "∀"),
    (r"\\exists\b", "∃"),
    (r"\\partial\b", "∂"),
    (r"\\nabla\b", "∇"),
    (r"\\sum\b", "∑"),
    (r"\\prod\b", "∏"),
    (r"\\log\b", "log"),
    (r"\\ln\b", "ln"),
    (r"\\exp\b", "exp"),
    (r"\\sin\b", "sin"),
    (r"\\cos\b", "cos"),
    (r"\\tan\b", "tan"),
    (r"\\max\b", "max"),
    (r"\\min\b", "min"),
    (r"\\arg\b", "arg"),
    (r"\\sup\b", "sup"),
    (r"\\inf\b", "inf"),
    (r"\\det\b", "det"),
    (r"\\dim\b", "dim"),
    (r"\\mathrm\{((?:[^{}]|\{[^{}]*\})*)\}", r"\1"),
    (r"\\text\{((?:[^{}]|\{[^{}]*\})*)\}", r"\1"),
    (r"\\mathbf\{((?:[^{}]|\{[^{}]*\})*)\}", r"\1"),
    (r"\\boldsymbol\{((?:[^{}]|\{[^{}]*\})*)\}", r"\1"),
    (r"\\bm\{((?:[^{}]|\{[^{}]*\})*)\}", r"\1"),
    (r"\\mathbb\{((?:[^{}]|\{[^{}]*\})*)\}", r"\1"),
    (r"\\mathsf\{((?:[^{}]|\{[^{}]*\})*)\}", r"\1"),
    (r"\\mathcal\{((?:[^{}]|\{[^{}]*\})*)\}", r"\1"),
    (r"\\operatorname\{((?:[^{}]|\{[^{}]*\})*)\}", r"\1"),
]


def _clean_math_expr(expr: str) -> str:
    s = expr.strip()
    # Handle degree exponent ^\circ / ^{\circ} BEFORE general symbol & superscript replacements (never emit '^°'!)
    s = re.sub(r"\^\{\s*\\circ\s*\}|\^\\circ\b", "°", s)
    for pat, repl in LATEX_MATH_SYMBOLS:
        s = re.sub(pat, repl, s)
    s = s.replace("~", " ").replace("\\,", " ").replace("\\;", " ").replace("\\ ", " ").replace("\\%", "%")
    s = re.sub(r"\^\{([^}]+)\}", r"<sup>\1</sup>", s)
    s = re.sub(r"\^([+\-]?\d+|[a-zA-Z])", r"<sup>\1</sup>", s)
    s = re.sub(r"_\{([^}]+)\}", r"<sub>\1</sub>", s)
    s = re.sub(r"_([a-zA-Z0-9]+)", r"<sub>\1</sub>", s)
    s = s.replace("{", "").replace("}", "")
    return s


def _beautify_inline(s: str) -> str:
    # Preserve safe <sup>/<sub> tags written by authors before escaping
    tokens: list[tuple[str, str]] = []

    def _stash(m: re.Match[str]) -> str:
        tag = m.group(1).lower()
        inner = html.escape(m.group(2))
        tok = f"__HTMLTAG_{len(tokens)}__"
        tokens.append((tok, f"<{tag}>{inner}</{tag}>"))
        return tok

    s = re.sub(r"<(sup|sub)>(.*?)</\1>", _stash, s, flags=re.IGNORECASE)

    # Convert inline $...$ math cleanly (ignore currency like $100)
    def _math_stash(m: re.Match[str]) -> str:
        inner = m.group(1)
        rendered = _clean_math_expr(inner)
        tok = f"__MATHTAG_{len(tokens)}__"
        tokens.append((tok, rendered))
        return tok

    s = re.sub(r"\$\$(.+?)\$\$", _math_stash, s)
    s = re.sub(r"(?<!\$)\$(?!\s|\d[\d,.]*(?:\s|$))([^$\n]+?)\$(?!\$)", _math_stash, s)

    s = html.escape(s)
    # Stash inline code and bracketed placeholders ([MISSING_DATA], [CITATION_NEEDED]) before italic/subscript formatting
    def _stash_code(m: re.Match[str]) -> str:
        tok = f"__CODETAG_{len(tokens)}__"
        tokens.append((tok, f"<code>{m.group(1)}</code>"))
        return tok

    def _stash_ph(m: re.Match[str]) -> str:
        tok = f"__PHTAG_{len(tokens)}__"
        tokens.append((tok, m.group(0)))
        return tok

    s = re.sub(r"`([^`]+)`", _stash_code, s)
    s = re.sub(r"\[[A-Z][A-Z0-9_ :\-]{3,40}\]", _stash_ph, s)
    s = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", s)
    # Render *italic* cleanly (including single-letter stats like *p*, *t*, *r*, *F*, *N*) while preserving chemical adsorption markers (*COOH, *CO, *OOH, *OH, *H, *N, *O)
    s = re.sub(
        r"(?<!\*)\*(?!\s)(?!(?:COOH|CO|OOH|OH|CHO|CH|NH|NO|H|N|O)\b)([a-z]|[A-Z](?=\s*[=<≤≥])|[^*\n]{2,}?)(?<!\s)\*(?!\*)",
        r"<i>\1</i>",
        s,
    )
    # Superscript exponents & citation markers: cm^-2, g^-1, 10^4, ^1,2, ^[1], or Pandoc ^1^
    s = re.sub(r"\^\{([^}]+)\}", r"<sup>\1</sup>", s)
    s = re.sub(r"\^\[(\d+(?:[,\-–]\s*\d+)*)\]", r"<sup>\1</sup>", s)
    s = re.sub(r"\^([+\-]?\d+(?:[,\-–]\s*\d+)*)\^?", r"<sup>\1</sup>", s)
    # Scientific subscripts ONLY (never filenames like intro_related_work.tex or ALL_CAPS placeholders!)
    s = re.sub(
        r"(?:\b|(?<=Δ))((?:FE|j|E|M|V|J|Q|k|K|T|R|P|C|O|N|H|S|B|D|3d|2p|4f|t|g|c|p|x|y|z|Ir|Ru|Ni|Fe|Pt|Cu|Co|Zn|Mn|Al|Ti|Si|Zr|La|Ba|Li|Na|Mg|Ca|Ag|Au|Pd|Sn|Bi|Mo|W|Cr|Ga|In|Ge|NH|CO|CH)(?:\([^)]+\))?)_([A-Za-z0-9]{1,4})\b(?!\.(?:md|tex|bib|csv|json|docx|pdf|png|py))",
        r"\1<sub>\2</sub>",
        s,
    )
    s = re.sub(r"\b(CO|H|N|O|SiO|TiO|Al|ZrO|CeO|CaSO|CaCO|KHCO|HCO|NH|CH|NO|SO|Ni|Cu|Fe|Pt|Ir|Ru|MoS|WS)(\d)\b", r"\1<sub>\2</sub>", s)

    for tok, val in tokens:
        s = s.replace(html.escape(tok), val).replace(tok, val)
    return s


def _strip_inline_plain(s: str) -> str:
    """Plain Unicode text version for PyMuPDF CJK textbox drawing (zero raw markdown/HTML/LaTeX leaks)."""
    s = re.sub(r"\$\$(.+?)\$\$", lambda m: re.sub(r"<[^>]+>", "", _clean_math_expr(m.group(1))), s)
    s = re.sub(r"(?<!\$)\$(?!\s|\d[\d,.]*(?:\s|$))([^$\n]+?)\$(?!\$)", lambda m: re.sub(r"<[^>]+>", "", _clean_math_expr(m.group(1))), s)
    s = re.sub(r"\*\*(.+?)\*\*", r"\1", s)
    s = re.sub(r"(?<!\*)\*(?!\s)([^*\n]{2,}?(?:\s[^*\n]+?|[a-z]{3,}))(?<!\s)\*(?!\*)", r"\1", s)
    s = re.sub(r"`([^`]+)`", r"\1", s)
    s = re.sub(r"</?(?:sup|sub|b|i|em|strong|code)>", "", s, flags=re.IGNORECASE)
    return s


def _md_to_html(md_text: str, title: str) -> str:
    lines = md_text.splitlines()
    out: list[str] = []
    if not any(ln.lstrip().startswith("# ") for ln in lines[:4]):
        out.append(f"<h1>{html.escape(title)}</h1>")
    in_table = False
    in_list = False
    list_tag = "ul"
    ol_counter = 0
    bq_buf: list[str] = []

    def flush_bq() -> None:
        nonlocal bq_buf
        if bq_buf:
            out.append("<blockquote>" + "<br/>".join(_beautify_inline(x) for x in bq_buf) + "</blockquote>")
            bq_buf = []

    def close_list() -> None:
        nonlocal in_list, ol_counter
        if in_list:
            out.append(f"</{list_tag}>")
            in_list = False
        ol_counter = 0

    for raw in lines:
        ln = raw.rstrip()
        # Unwrap blockquote-nested markdown tables gracefully
        stripped_bq = ln[2:].strip() if ln.startswith("> ") else (ln[1:].strip() if ln.strip() == ">" else None)
        if stripped_bq is not None and stripped_bq.startswith("|") and stripped_bq.endswith("|"):
            flush_bq()
            ln = stripped_bq

        if ln.strip().startswith("|") and ln.strip().endswith("|"):
            flush_bq()
            cells = [c.strip() for c in ln.strip().strip("|").split("|")]
            if all(re.match(r"^:?-{2,}:?$", c) for c in cells if c):
                continue
            if not in_table:
                close_list()
                out.append("<table><thead>")
                in_table = True
                out.append("<tr>" + "".join(f"<th>{_beautify_inline(c)}</th>" for c in cells) + "</tr></thead><tbody>")
            else:
                out.append("<tr>" + "".join(f"<td>{_beautify_inline(c)}</td>" for c in cells) + "</tr>")
            continue
        elif in_table:
            out.append("</tbody></table>")
            in_table = False

        if ln.startswith("> ") or ln.strip() == ">":
            close_list()
            content = ln[2:].strip() if ln.startswith("> ") else ""
            if content:
                bq_buf.append(content)
            continue
        else:
            flush_bq()

        if ln.startswith("### "):
            close_list()
            out.append(f"<h3>{_beautify_inline(ln[4:].strip())}</h3>")
        elif ln.startswith("## "):
            close_list()
            out.append(f"<h2>{_beautify_inline(ln[3:].strip())}</h2>")
        elif ln.startswith("# "):
            close_list()
            out.append(f"<h1>{_beautify_inline(ln[2:].strip())}</h1>")
        elif re.match(r"^\s*\d+\.\s+", ln):
            if in_list:
                out.append(f"</{list_tag}>")
                in_list = False
            ol_counter += 1
            item_txt = re.sub(r"^\s*\d+\.\s+", "", ln)
            out.append(f"<p style='margin:3pt 0 4pt 14pt; text-indent:-12pt;'><b>{ol_counter}.</b> {_beautify_inline(item_txt)}</p>")
        elif re.match(r"^\s*[-*]\s+", ln):
            if in_list and list_tag != "ul":
                close_list()
            if not in_list:
                list_tag = "ul"
                out.append("<ul>")
                in_list = True
            item_txt = re.sub(r"^\s*[-*]\s+", "", ln)
            out.append(f"<li>{_beautify_inline(item_txt)}</li>")
        elif ln.strip() == "---":
            close_list()
        elif ln.strip():
            close_list()
            out.append(f"<p>{_beautify_inline(ln.strip())}</p>")

    flush_bq()
    if in_table:
        out.append("</tbody></table>")
    close_list()
    return "\n".join(out)


def _parse_bib_dir(bib_dir: Path) -> dict[str, dict[str, str]]:
    refs: dict[str, dict[str, str]] = {}
    for bf in sorted(bib_dir.glob("*.bib")):
        txt = bf.read_text(encoding="utf-8", errors="replace")
        for m in re.finditer(r"@\w+\s*\{\s*([^,\s]+)\s*,(.*?)\n\}", txt, flags=re.DOTALL):
            key = m.group(1).strip()
            body = m.group(2)
            fields: dict[str, str] = {"key": key}
            for fm in re.finditer(r"(\w+)\s*=\s*(?:\{((?:[^{}]|\{[^{}]*\})*)\}|\"([^\"]*)\"|(\d+))", body, flags=re.DOTALL):
                val = (fm.group(2) or fm.group(3) or fm.group(4) or "").strip()
                fields[fm.group(1).lower()] = re.sub(r"\s+", " ", val)
            refs[key] = fields
    return refs


def _short_author_year(rec: dict[str, str]) -> tuple[str, str]:
    auth = rec.get("author", "").strip()
    year = rec.get("year", "n.d.").strip()
    if " and " in auth:
        parts = [p.strip() for p in re.split(r"\s+and\s+", auth) if p.strip()]
    else:
        parts = [p.strip() for p in auth.split(",") if p.strip()]
    first = parts[0] if parts else rec.get("key", "Ref")
    if "," in first:
        surname = first.split(",")[0].strip()
    else:
        toks = [t for t in first.split() if t]
        surname = toks[-1] if toks else first
    multi = len(parts) > 1
    label = f"{surname} et al." if multi else surname
    return label, year


def _consume_braced(s: str, pos: int) -> tuple[str, int]:
    """Consume a balanced { ... } argument starting at or after pos."""
    n = len(s)
    while pos < n and s[pos] in " \t\r\n":
        pos += 1
    if pos >= n or s[pos] != "{":
        return "", pos
    depth = 0
    start = pos + 1
    i = pos
    while i < n:
        if s[i] == "{" and (i == 0 or s[i - 1] != "\\"):
            depth += 1
        elif s[i] == "}" and (i == 0 or s[i - 1] != "\\"):
            depth -= 1
            if depth == 0:
                return s[start:i], i + 1
        i += 1
    return s[start:], n


def _convert_latex_tables(body: str) -> tuple[str, dict[str, str]]:
    """Convert LaTeX table/tabular environments into clean Markdown pipe tables and record label numbers."""
    labels: dict[str, str] = {}
    tbl_counter = 0

    def _replace_table(m: re.Match[str]) -> str:
        nonlocal tbl_counter
        tbl_counter += 1
        blk = m.group(0)
        cap_m = re.search(r"\\caption\{((?:[^{}]|\{[^{}]*\})*)\}", blk, flags=re.DOTALL)
        cap = re.sub(r"\s+", " ", cap_m.group(1)).strip() if cap_m else ""
        for lm in re.finditer(r"\\label\{([^}]+)\}", blk):
            labels[lm.group(1).strip()] = str(tbl_counter)

        start_m = re.search(r"\\begin\{tabular\*?\}", blk)
        end_m = re.search(r"\\end\{tabular\*?\}", blk)
        if not start_m or not end_m:
            return f"\n**Table {tbl_counter}.** {cap}\n" if cap else ""
        pos = start_m.end()
        if blk[start_m.start():start_m.end()].endswith("*}"):
            _, pos = _consume_braced(blk, pos)  # width arg for tabular*
        if pos < len(blk) and blk[pos:pos + 1] == "[":
            rb = blk.find("]", pos)
            if rb != -1:
                pos = rb + 1
        _, pos = _consume_braced(blk, pos)  # balanced column-spec arg (handles p{2.4cm}!)
        inner = blk[pos:end_m.start()]
        # Strip LaTeX table rule commands
        inner = re.sub(r"\\(?:toprule|midrule|bottomrule|hline|cline\{[^}]*\}|addlinespace(?:\[[^\]]*\])?)", "", inner)
        raw_rows = re.split(r"\\\\(?:\[[^\]]*\])?", inner)
        rows: list[list[str]] = []
        for rr in raw_rows:
            rr = re.sub(r"(?<!\\)%.*", "", rr).strip()
            if not rr:
                continue
            cells = [re.sub(r"\s+", " ", c).strip() for c in rr.split("&")]
            if any(cells):
                rows.append(cells)
        if not rows:
            return f"\n**Table {tbl_counter}.** {cap}\n" if cap else ""
        ncols = max(len(r) for r in rows)
        norm_rows = [r + [""] * (ncols - len(r)) for r in rows]
        md_lines: list[str] = [""]
        if cap:
            md_lines.append(f"**Table {tbl_counter}.** {cap}")
            md_lines.append("")
        md_lines.append("| " + " | ".join(norm_rows[0]) + " |")
        md_lines.append("| " + " | ".join("---" for _ in range(ncols)) + " |")
        for r in norm_rows[1:]:
            md_lines.append("| " + " | ".join(r) + " |")
        md_lines.append("")
        return "\n".join(md_lines)

    body = re.sub(r"\\begin\{table\*?\}.*?\\end\{table\*?\}", _replace_table, body, flags=re.DOTALL)
    body = re.sub(r"\\begin\{tabular\*?\}.*?\\end\{tabular\*?\}", _replace_table, body, flags=re.DOTALL)
    return body, labels


def _format_bib_author_display(auth: str) -> str:
    """Format BibTeX 'A and B and C' into clean human-readable 'A, B, and C' (C22)."""
    s = re.sub(r"\s+", " ", (auth or "")).strip()
    if not s:
        return ""
    if re.search(r"\s+and\s+", s):
        parts = [p.strip() for p in re.split(r"\s+and\s+", s) if p.strip()]
        if len(parts) == 1:
            return parts[0]
        if len(parts) == 2:
            return f"{parts[0]} and {parts[1]}"
        return ", ".join(parts[:-1]) + f", and {parts[-1]}"
    return s


def _expand_siunitx(text: str) -> str:
    """Expand common LaTeX siunitx macros (\\SI{val}{unit}, \\si{unit}, \\num{val}) cleanly (C13 fix)."""
    unit_map = [
        (r"\\per\s*\\centi\\meter\\squared", "cm⁻²"),
        (r"\\per\s*\\centi\\meter", "cm⁻¹"),
        (r"\\per\s*\\mole", "mol⁻¹"),
        (r"\\per\s*\\second", "s⁻¹"),
        (r"\\per\s*\\hour", "h⁻¹"),
        (r"\\per\s*\\gram", "g⁻¹"),
        (r"\\per\s*\\liter", "L⁻¹"),
        (r"\\nano\\meter", "nm"),
        (r"\\micro\\meter", "µm"),
        (r"\\milli\\meter", "mm"),
        (r"\\centi\\meter", "cm"),
        (r"\\micro\\watt", "µW"),
        (r"\\milli\\watt", "mW"),
        (r"\\kilo\\watt", "kW"),
        (r"\\watt", "W"),
        (r"\\milli\\ampere", "mA"),
        (r"\\ampere", "A"),
        (r"\\milli\\volt", "mV"),
        (r"\\volt", "V"),
        (r"\\kilo\\joule", "kJ"),
        (r"\\mega\\joule", "MJ"),
        (r"\\joule", "J"),
        (r"\\mega\\pascal", "MPa"),
        (r"\\giga\\pascal", "GPa"),
        (r"\\kilo\\pascal", "kPa"),
        (r"\\pascal", "Pa"),
        (r"\\electronvolt", "eV"),
        (r"\\decibel", "dB"),
        (r"\\degree\\celsius|\\celsius", "°C"),
        (r"\\degree", "°"),
        (r"\\kelvin", "K"),
        (r"\\percent", "%"),
        (r"\\hertz", "Hz"),
        (r"\\kilo\\hertz", "kHz"),
        (r"\\mega\\hertz", "MHz"),
        (r"\\hour", "h"),
        (r"\\minute", "min"),
        (r"\\second", "s"),
        (r"\\mole", "mol"),
        (r"\\gram", "g"),
        (r"\\liter", "L"),
        (r"\\meter", "m"),
        (r"\\squared", "²"),
        (r"\\cubed", "³"),
        (r"\\per\b", "/"),
    ]

    def _fmt_unit(u: str) -> str:
        s = u.strip()
        for pat, rep in unit_map:
            s = re.sub(pat, rep, s)
        s = re.sub(r"\\([a-zA-Z]+)", r"\1", s)
        return re.sub(r"\s+", " ", s).strip()

    text = re.sub(
        r"\\(?:SI|qty)(?:\[[^\]]*\])?\{([^}]+)\}\{([^}]+)\}",
        lambda m: f"{m.group(1).strip()}{'' if _fmt_unit(m.group(2)) in ('°', '%') else ' '}{_fmt_unit(m.group(2))}",
        text,
    )
    text = re.sub(r"\\(?:si|unit)(?:\[[^\]]*\])?\{([^}]+)\}", lambda m: _fmt_unit(m.group(1)), text)
    text = re.sub(r"\\num(?:\[[^\]]*\])?\{([^}]+)\}", lambda m: m.group(1).strip(), text)
    return text


def _strip_latex_to_markdown(tex_text: str, bib_dir: Path | None = None) -> str:
    tex_text = _expand_siunitx(tex_text)
    # Detect natbib citation style options ([super] or [numbers]) before stripping preamble!
    natbib_super = False
    natbib_numbers = False
    for nm in re.finditer(r"\\usepackage\[([^\]]*)\]\{natbib\}", tex_text):
        opts = {o.strip().lower() for o in nm.group(1).split(",")}
        if "super" in opts:
            natbib_super = True
        elif "numbers" in opts:
            natbib_numbers = True

    title_m = re.search(r"\\title\{((?:[^{}]|\{[^{}]*\})*)\}", tex_text, flags=re.DOTALL)
    doc_title = ""
    if title_m:
        doc_title = title_m.group(1)
        doc_title = re.sub(r"\\\\(?:\[[^\]]*\])?", " — ", doc_title)
        doc_title = re.sub(r"\\(?:large|Large|LARGE|huge|Huge|small|normalsize|bfseries|itshape)\b", "", doc_title)
        doc_title = doc_title.replace("\\&", "&").replace("~", " ").replace("\\%", "%")
        doc_title = re.sub(r"\s+", " ", doc_title).strip()

    body = tex_text
    m = re.search(r"\\begin\{document\}(.*)\\end\{document\}", body, flags=re.DOTALL)
    if m:
        body = m.group(1)

    # Strip revtex4-2 / article frontmatter commands that appear inside \begin{document} (never leak \title{...}!)
    body = re.sub(r"\\(?:title|author|affiliation|date|email|homepage|pacs|keywords)\*?(?:\[[^\]]*\])?\{(?:[^{}]|\{[^{}]*\})*\}", "", body, flags=re.DOTALL)

    # Extract embedded \begin{thebibliography}...\end{thebibliography} entries before stripping commands
    inline_bib_items: list[str] = []
    tb_m = re.search(r"\\begin\{thebibliography\}(?:\{[^}]*\})?(.*?)\\end\{thebibliography\}", body, flags=re.DOTALL)
    if tb_m:
        tb_inner = tb_m.group(1)
        for bi in re.split(r"\\bibitem(?:\[[^\]]*\])?\{[^}]+\}", tb_inner)[1:]:
            cleaned_bi = re.sub(r"\\(?:emph|textit)\{([^}]+)\}", r"*\1*", bi)
            cleaned_bi = re.sub(r"\\textbf\{([^}]+)\}", r"**\1**", cleaned_bi)
            cleaned_bi = re.sub(r"\s+", " ", cleaned_bi).strip()
            if cleaned_bi:
                inline_bib_items.append(cleaned_bi)
        body = body[:tb_m.start()] + body[tb_m.end():]

    # Remove LaTeX comments (preserving escaped \%) and convert prose dashes BEFORE building markdown tables!
    body = re.sub(r"(?<!\\)%[^\n]*", "", body)
    body = body.replace("---", "—").replace("--", "–")
    # Convert tables first
    body, labels = _convert_latex_tables(body)

    # Collect section & figure labels
    sec_n = 0
    def _sec_repl(sm: re.Match[str]) -> str:
        nonlocal sec_n
        sec_n += 1
        return f"\n## {sec_n}. {sm.group(1).strip()}\n"

    body = re.sub(r"\\section\*?\{([^}]+)\}", _sec_repl, body)
    body = re.sub(r"\\subsection\*?\{([^}]+)\}", r"\n### \1\n", body)
    body = re.sub(r"\\subsubsection\*?\{([^}]+)\}", r"\n### \1\n", body)
    body = re.sub(r"\\paragraph\*?\{([^}]+)\}", r"\n**\1** ", body)

    # Track remaining labels (figures/sections)
    fig_n = 0
    for lm in re.finditer(r"\\label\{([^}]+)\}", body):
        lk = lm.group(1).strip()
        if lk not in labels:
            if lk.startswith("fig"):
                fig_n += 1
                labels[lk] = str(fig_n)
            else:
                labels[lk] = "1"
    body = re.sub(r"\\label\{[^}]+\}", "", body)

    # Resolve \ref{...} & \eqref{...}
    body = re.sub(r"\\(?:eq)?ref\{([^}]+)\}", lambda rm: labels.get(rm.group(1).strip(), "1"), body)

    # Resolve \citep, \citet, \cite using companion .bib
    bib = _parse_bib_dir(bib_dir) if bib_dir else {}
    cited_order: list[str] = []
    cite_num: dict[str, int] = {}
    used_author_year = False

    def _register(k: str) -> int:
        if k not in cite_num:
            cited_order.append(k)
            cite_num[k] = len(cited_order)
        return cite_num[k]

    def _cite_repl(cm: re.Match[str]) -> str:
        nonlocal used_author_year
        cmd = cm.group(1)
        keys = [k.strip() for k in cm.group(2).split(",") if k.strip()]
        if natbib_super and cmd in ("cite", "citep", "citeyearpar"):
            nums = [str(_register(k)) for k in keys]
            return "<sup>" + ",".join(nums) + "</sup>"
        if natbib_numbers and cmd in ("cite", "citep", "citeyearpar"):
            nums = [str(_register(k)) for k in keys]
            return "[" + ", ".join(nums) + "]"
        if cmd in ("citep", "citeyearpar"):
            used_author_year = True
            parts = []
            for k in keys:
                _register(k)
                if k in bib:
                    au, yr = _short_author_year(bib[k])
                    parts.append(f"{au}, {yr}")
                else:
                    parts.append(k)
            return "(" + "; ".join(parts) + ")"
        if cmd == "citet":
            if natbib_super or natbib_numbers:
                parts = []
                for k in keys:
                    n = _register(k)
                    au = _short_author_year(bib[k])[0] if k in bib else k
                    parts.append(f"{au}<sup>{n}</sup>" if natbib_super else f"{au} [{n}]")
                return ", ".join(parts)
            used_author_year = True
            parts = []
            for k in keys:
                _register(k)
                if k in bib:
                    au, yr = _short_author_year(bib[k])
                    parts.append(f"{au} ({yr})")
                else:
                    parts.append(k)
            return ", ".join(parts)
        nums = [str(_register(k)) for k in keys]
        return "[" + ", ".join(nums) + "]"

    body = re.sub(r"\\(citep|citet|citeyearpar|cite)(?:\[[^\]]*\])*\{([^}]+)\}", _cite_repl, body)

    # Inline formatting (collapse internal newlines inside \textbf/\emph/\textit/\textsc/\textsuperscript/\textsubscript so markdown never breaks!)
    body = re.sub(r"\\textbf\{((?:[^{}]|\{[^{}]*\})*)\}", lambda bm: "**" + re.sub(r"\s+", " ", bm.group(1)).strip() + "**", body, flags=re.DOTALL)
    body = re.sub(r"\\(?:emph|textit)\{((?:[^{}]|\{[^{}]*\})*)\}", lambda em: "*" + re.sub(r"\s+", " ", em.group(1)).strip() + "*", body, flags=re.DOTALL)
    body = re.sub(r"\\texttt\{((?:[^{}]|\{[^{}]*\})*)\}", lambda tm: "`" + re.sub(r"\s+", " ", tm.group(1)).strip() + "`", body, flags=re.DOTALL)
    body = re.sub(r"\\textsuperscript\{((?:[^{}]|\{[^{}]*\})*)\}", lambda sm: "<sup>" + re.sub(r"\s+", " ", sm.group(1)).strip() + "</sup>", body, flags=re.DOTALL)
    body = re.sub(r"\\textsubscript\{((?:[^{}]|\{[^{}]*\})*)\}", lambda sm: "<sub>" + re.sub(r"\s+", " ", sm.group(1)).strip() + "</sub>", body, flags=re.DOTALL)
    body = re.sub(r"\\(?:textsc|textsf|textrm|textnormal)\{((?:[^{}]|\{[^{}]*\})*)\}", lambda sm: re.sub(r"\s+", " ", sm.group(1)).strip(), body, flags=re.DOTALL)
    body = re.sub(r"\\begin\{IEEEkeywords\}(.*?)\\end\{IEEEkeywords\}", lambda km: "\n*Index Terms:* " + re.sub(r"\s+", " ", km.group(1)).strip() + "\n", body, flags=re.DOTALL)
    # Clean common LaTeX accents & numeric comma grouping (Moir\'e -> Moiré, 1{,}000 -> 1,000)
    for acc_pat, acc_ch in [(r"\\'\{?e\}?", "é"), (r"\\'\{?a\}?", "á"), (r"\\'\{?o\}?", "ó"), (r'\\"\{?o\}?', "ö"), (r'\\"\{?u\}?', "ü"), (r'\\"\{?a\}?', "ä")]:
        body = re.sub(acc_pat, acc_ch, body)
    body = re.sub(r"(\d)\{,\}(\d{3})", r"\1,\2", body)
    if doc_title:
        for acc_pat, acc_ch in [(r"\\'\{?e\}?", "é"), (r"\\'\{?a\}?", "á"), (r"\\'\{?o\}?", "ó"), (r'\\"\{?o\}?', "ö"), (r'\\"\{?u\}?', "ü"), (r'\\"\{?a\}?', "ä")]:
            doc_title = re.sub(acc_pat, acc_ch, doc_title)

    # Preserve numbered enumerate lists as 1. 2. 3. BEFORE converting remaining \item to bullets!
    def _enum_repl(em: re.Match[str]) -> str:
        inner = em.group(1)
        cnt = 0
        def _num_item(_m: re.Match[str]) -> str:
            nonlocal cnt
            cnt += 1
            return f"\n{cnt}. "
        return "\n" + re.sub(r"\\item(?:\[[^\]]*\])?\s*", _num_item, inner) + "\n"

    body = re.sub(r"\\begin\{enumerate\}(?:\[[^\]]*\])?(.*?)\\end\{enumerate\}", _enum_repl, body, flags=re.DOTALL)
    body = re.sub(r"\\item(?:\[[^\]]*\])?\s*", "\n- ", body)
    body = body.replace("\\checkmark", "✓").replace("\\times", "×").replace("\\texttimes", "×")
    body = re.sub(
        r"\\(?:maketitle|centering|small|footnotesize|normalsize|noindent|clearpage|cleardoublepage|newpage|pagebreak|vspace\{[^}]*\}|hspace\{[^}]*\}|"
        r"begin\{(?:itemize|enumerate|abstract|figure\*?|center|quote)\}(?:\[[^\]]*\])?|"
        r"end\{(?:itemize|enumerate|abstract|figure\*?|center|quote)\}|"
        r"bibliographystyle\{[^}]+\}|bibliography\{[^}]+\}|usepackage(?:\[[^\]]*\])?\{[^}]+\})",
        "",
        body,
    )
    body = body.replace("~", " ").replace("\\,", " ").replace("\\;", " ").replace("\\:", " ").replace("\\ ", " ").replace("\\%", "%").replace("\\_", "_").replace("\\&", "&")
    body = body.replace("``", '"').replace("''", '"')

    # Unwrap LaTeX single-newline hard wraps into clean full-width paragraphs (keep blank lines, headings, tables, list starts!)
    unwrapped: list[str] = []
    para_buf: list[str] = []

    def _flush_p() -> None:
        nonlocal para_buf
        if para_buf:
            unwrapped.append(" ".join(para_buf))
            para_buf = []

    for raw_ln in body.splitlines():
        s_ln = raw_ln.strip()
        if not s_ln:
            _flush_p()
            unwrapped.append("")
        elif s_ln.startswith(("#", "|", "**Table ")) or re.match(r"^(?:[-*]|\d+\.)\s+", s_ln):
            _flush_p()
            para_buf.append(s_ln)
            if s_ln.startswith(("#", "|", "**Table ")):
                _flush_p()
        else:
            para_buf.append(s_ln)
    _flush_p()
    body = "\n".join(unwrapped)

    # Append cleanly formatted References matching citation style (or embedded \begin{thebibliography} items)
    if inline_bib_items:
        ref_lines = ["", "## References", ""]
        for idx, item in enumerate(inline_bib_items, start=1):
            ref_lines.append(f"{idx}. {item}")
        body = body.rstrip() + "\n" + "\n".join(ref_lines)
    elif cited_order and bib:
        ref_lines = ["", "## References", ""]
        def _fmt_ref(r: dict[str, str]) -> str:
            au = _format_bib_author_display(r.get("author", ""))
            yr = r.get("year", "")
            ti = r.get("title", "").strip()
            ti_end = "" if ti.endswith((".", "?", "!")) else "."
            vn = r.get("journal", r.get("booktitle", "")).strip()
            doi_s = f" DOI: {r['doi']}." if r.get("doi") else ""
            return f"{au} ({yr}). {ti}{ti_end} *{vn}*.{doi_s}".lstrip()

        if used_author_year and not (natbib_super or natbib_numbers):
            def _sort_key(k: str) -> tuple[str, str]:
                rec = bib.get(k, {})
                lbl, yr = _short_author_year(rec)
                return (lbl.lower(), yr)
            for k in sorted(cited_order, key=_sort_key):
                r = bib.get(k)
                if not r:
                    continue
                ref_lines.append(_fmt_ref(r))
        else:
            for idx, k in enumerate(cited_order, start=1):
                r = bib.get(k)
                if not r:
                    continue
                ref_lines.append(f"{idx}. {_fmt_ref(r)}")
        body = body.rstrip() + "\n" + "\n".join(ref_lines)

    if doc_title:
        body = f"# {doc_title}\n\n" + body.lstrip()
    return body.strip()


def _docx_to_markdown(docx_path: Path) -> str:
    """Extract DOCX paragraphs and tables in EXACT document XML order (with stdlib XML fallback if python-docx is absent)."""
    try:
        import docx
        from docx.oxml.table import CT_Tbl
        from docx.oxml.text.paragraph import CT_P
        from docx.table import Table
        from docx.text.paragraph import Paragraph

        d = docx.Document(str(docx_path))
        lines: list[str] = []
        for child in d.element.body.iterchildren():
            if isinstance(child, CT_P):
                p = Paragraph(child, d)
                t = p.text.strip()
                if not t:
                    continue
                sname = (p.style.name or "").lower() if p.style else ""
                if "heading 1" in sname or sname == "title":
                    lines.append(f"# {t}")
                elif "heading 2" in sname:
                    lines.append(f"## {t}")
                elif "heading 3" in sname:
                    lines.append(f"### {t}")
                elif "list" in sname:
                    lines.append(f"- {t}")
                else:
                    lines.append(t)
            elif isinstance(child, CT_Tbl):
                tbl = Table(child, d)
                rows = [[c.text.strip().replace("\n", " ") for c in r.cells] for r in tbl.rows]
                if rows:
                    lines.append("")
                    lines.append("| " + " | ".join(rows[0]) + " |")
                    lines.append("| " + " | ".join("---" for _ in rows[0]) + " |")
                    for r in rows[1:]:
                        lines.append("| " + " | ".join(r) + " |")
                    lines.append("")
        return "\n".join(lines)
    except ImportError:
        import xml.etree.ElementTree as ET
        import zipfile

        ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
        with zipfile.ZipFile(docx_path) as zf:
            root = ET.fromstring(zf.read("word/document.xml"))
        body = root.find("w:body", ns)
        lines = []
        if body is not None:
            for child in body:
                tag = child.tag.split("}")[-1]
                if tag == "p":
                    txt = "".join(t.text or "" for t in child.findall(".//w:t", ns)).strip()
                    if txt:
                        lines.append(txt)
                elif tag == "tbl":
                    rows = []
                    for tr in child.findall("w:tr", ns):
                        cells = ["".join(t.text or "" for t in tc.findall(".//w:t", ns)).strip() for tc in tr.findall("w:tc", ns)]
                        if any(cells):
                            rows.append(cells)
                    if rows:
                        lines.extend(["", "| " + " | ".join(rows[0]) + " |", "| " + " | ".join("---" for _ in rows[0]) + " |"])
                        lines.extend("| " + " | ".join(r) + " |" for r in rows[1:])
                        lines.append("")
        return "\n".join(lines)


def _rasterize_pdf(pdf_path: Path, out_dir: Path, prefix: str, max_pages: int) -> list[Path]:
    try:
        import fitz

        doc = fitz.open(str(pdf_path))
        pngs: list[Path] = []
        for idx in range(min(max_pages, len(doc))):
            p_out = out_dir / f"{prefix}_{idx + 1}.png"
            doc[idx].get_pixmap(dpi=160).save(str(p_out))
            pngs.append(p_out)
        doc.close()
        return pngs
    except ImportError:
        pdftoppm = shutil.which("pdftoppm")
        if pdftoppm:
            subprocess.run(
                [pdftoppm, "-png", "-r", "160", "-l", str(max_pages), str(pdf_path), str(out_dir / prefix)],
                check=True,
                timeout=60,
                capture_output=True,
            )
            return sorted(out_dir.glob(f"{prefix}*.png"))[:max_pages]
        return [pdf_path]


def _render_cjk_pdf(md_text: str, title: str, pdf_path: Path, cjk_font: Path, max_pages: int) -> None:
    """Styled multi-block CJK pagination with REAL bordered shaded-header tables & callout boxes."""
    import fitz

    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    y = 42.0
    left_x, right_x, bottom_y = 44.0, 551.0, 796.0
    content_w = right_x - left_x
    font_str = str(cjk_font)
    cjk_fobj = fitz.Font(fontfile=font_str)
    _GLYPH_FALLBACK = {
        "\u207b": "-", "\u2070": "0", "\u00b9": "1", "\u00b2": "2", "\u00b3": "3",
        "\u2074": "4", "\u2075": "5", "\u2076": "6", "\u2077": "7", "\u2078": "8", "\u2079": "9",
        "\u2080": "0", "\u2081": "1", "\u2082": "2", "\u2083": "3", "\u2084": "4",
        "\u2085": "5", "\u2086": "6", "\u2087": "7", "\u2088": "8", "\u2089": "9",
        "\u2098": "m", "\u2090": "a", "\u2212": "-", "\u2113": "l",
    }

    def safe_cjk_str(s: str) -> str:
        return "".join(
            (_GLYPH_FALLBACK[ch] if ch in _GLYPH_FALLBACK and not cjk_fobj.has_glyph(ord(ch)) else ch)
            for ch in s
        )

    def new_page() -> bool:
        nonlocal page, y
        if len(doc) >= max_pages:
            return False
        page = doc.new_page(width=595, height=842)
        y = 44.0
        return True

    def est_height(txt: str, width: float, size: float, lh: float = 1.48) -> float:
        cjk_n = sum(1 for c in txt if "\u4e00" <= c <= "\u9fff")
        eff_chars = cjk_n + (len(txt) - cjk_n) * 0.54
        cpl = max(8.0, width / (size * 1.03))
        lines_n = max(1, int(eff_chars / cpl) + txt.count("\n") + 1)
        return lines_n * size * lh + 6.0

    def wrap_cjk_text(txt: str, max_w: float, size: float) -> str:
        """Clean CJK + Latin greedy wrapper so PyMuPDF insert_textbox never orphans Latin tokens before Chinese clauses."""
        no_line_start = set("，。；：、？！》」』）)].,;:!?%")
        out_lines: list[str] = []
        for para in txt.splitlines():
            if not para.strip():
                out_lines.append("")
                continue
            # Tokenize into Latin words/numbers OR individual CJK chars/punctuation
            toks = re.findall(r"[A-Za-z0-9][A-Za-z0-9._/\-:%+]*|\s+|.", para)
            cur = ""
            cur_w = 0.0
            for tok in toks:
                tok_w = sum((size * 1.02 if "\u4e00" <= ch <= "\u9fff" or ch in "，。；：、？！《》「」『』（）【】—" else size * 0.54) for ch in tok)
                if cur and cur_w + tok_w > max_w and tok.strip() and tok not in no_line_start:
                    out_lines.append(cur.rstrip())
                    cur = tok.lstrip()
                    cur_w = sum((size * 1.02 if "\u4e00" <= ch <= "\u9fff" or ch in "，。；：、？！《》「」『』（）【】—" else size * 0.54) for ch in cur)
                else:
                    cur += tok
                    cur_w += tok_w
            if cur:
                out_lines.append(cur.rstrip())
        return "\n".join(out_lines)

    def draw_block(
        txt: str,
        size: float,
        gap_before: float = 3.0,
        gap_after: float = 5.0,
        rule: bool = False,
        shade: bool = False,
        color: tuple[float, float, float] = (0.1, 0.1, 0.1),
        min_follow: float = 0.0,
    ) -> None:
        nonlocal y
        y += gap_before
        pad_x = 8.0 if shade else 0.0
        wrapped = wrap_cjk_text(safe_cjk_str(txt), content_w - 2 * pad_x - 4.0, size)
        lines_n = max(1, wrapped.count("\n") + 1)
        box_h = lines_n * size * 1.48 + 6.0
        if y + box_h + min_follow > bottom_y:
            if not new_page():
                return
        rect = fitz.Rect(left_x + pad_x, y + (3.0 if shade else 0.0), right_x - pad_x, min(bottom_y, y + box_h + 12.0))
        if shade:
            bg = fitz.Rect(left_x, y, right_x, min(bottom_y, y + box_h + 6.0))
            page.draw_rect(bg, color=(0.75, 0.82, 0.89), fill=(0.95, 0.97, 0.99), width=0.6)
            page.draw_line(fitz.Point(left_x, y), fitz.Point(left_x, bg.y1), color=(0.17, 0.30, 0.49), width=2.5)
        page.insert_textbox(rect, wrapped, fontsize=size, fontname="cjk", fontfile=font_str, color=color, lineheight=1.45)
        y += box_h + (6.0 if shade else 0.0)
        if rule:
            page.draw_line(fitz.Point(left_x, y), fitz.Point(right_x, y), color=(0.17, 0.30, 0.49), width=1.0)
            y += 4.0
        y += gap_after

    def draw_table(rows: list[list[str]]) -> None:
        nonlocal y
        if not rows:
            return
        ncols = max(len(r) for r in rows)
        norm = [r + [""] * (ncols - len(r)) for r in rows]
        # Allocate column widths proportional to average content length (bounded)
        avg_lens = [max(4.0, sum(len(r[c]) for r in norm) / len(norm)) for c in range(ncols)]
        tot = sum(avg_lens)
        col_ws = [max(content_w * 0.11, content_w * (al / tot)) for al in avg_lens]
        scale = content_w / sum(col_ws)
        col_ws = [w * scale for w in col_ws]

        y += 4.0
        fsize = 8.0 if ncols >= 4 else 8.6

        def _render_row(r_idx_val: int, row_cells: list[str]) -> bool:
            nonlocal y
            wrapped_cells = [wrap_cjk_text(safe_cjk_str(_strip_inline_plain(row_cells[c])), max(20.0, col_ws[c] - 11.0), fsize * 1.06) for c in range(ncols)]
            row_h = max(20.0, max((wc.count("\n") + 1) * fsize * 1.44 + 12.0 for wc in wrapped_cells))
            if y + row_h > bottom_y:
                if not new_page():
                    return False
                # Repeat header row automatically when a multi-row table continues onto a new page!
                if r_idx_val > 0:
                    _render_row(0, norm[0])
            x = left_x
            fill = (0.91, 0.93, 0.96) if r_idx_val == 0 else ((0.985, 0.99, 0.995) if r_idx_val % 2 == 0 else None)
            for c in range(ncols):
                cell_rect = fitz.Rect(x, y, x + col_ws[c], y + row_h)
                page.draw_rect(cell_rect, color=(0.55, 0.60, 0.66), fill=fill, width=0.55)
                inner = fitz.Rect(x + 3.5, y + 3.0, x + col_ws[c] - 3.5, y + row_h - 1.5)
                txt_col = (0.08, 0.18, 0.30) if r_idx_val == 0 else (0.12, 0.12, 0.12)
                fs_try = fsize
                while fs_try >= 5.5:
                    ret = page.insert_textbox(inner, wrapped_cells[c], fontsize=fs_try, fontname="cjk", fontfile=font_str, color=txt_col, lineheight=1.32)
                    if ret >= 0:
                        break
                    fs_try -= 0.8
                x += col_ws[c]
            y += row_h
            return True

        for r_idx, row in enumerate(norm):
            if not _render_row(r_idx, row):
                return
        y += 6.0

    lines = md_text.splitlines()
    if not any(ln.lstrip().startswith("# ") for ln in lines[:4]):
        draw_block(title, size=13.5, gap_before=0.0, gap_after=7.0, rule=True, color=(0.06, 0.16, 0.26))

    tbl_buf: list[list[str]] = []
    bq_buf: list[str] = []

    def flush_tbl() -> None:
        nonlocal tbl_buf
        if tbl_buf:
            draw_table(tbl_buf)
            tbl_buf = []

    def flush_bq() -> None:
        nonlocal bq_buf
        if bq_buf:
            draw_block("\n".join(bq_buf), size=8.8, gap_before=3.0, gap_after=6.0, shade=True, color=(0.20, 0.26, 0.33))
            bq_buf = []

    for idx_l, raw in enumerate(lines):
        ln = raw.strip()
        if ln.startswith("> ") and ln[2:].strip().startswith("|") and ln[2:].strip().endswith("|"):
            flush_bq()
            ln = ln[2:].strip()

        if ln.startswith("|") and ln.endswith("|"):
            flush_bq()
            cells = [c.strip() for c in ln.strip("|").split("|")]
            if all(re.match(r"^:?-{2,}:?$", c) for c in cells if c):
                continue
            tbl_buf.append(cells)
            continue
        else:
            flush_tbl()

        if ln.startswith("> "):
            bq_buf.append(_strip_inline_plain(ln[2:].strip()))
            continue
        elif ln == ">":
            continue
        else:
            flush_bq()

        if not ln or ln == "---":
            continue
        clean = _strip_inline_plain(ln)
        next_nonempty = next((lines[j].strip() for j in range(idx_l + 1, min(len(lines), idx_l + 4)) if lines[j].strip()), "")
        is_tbl_cap = next_nonempty.startswith("|") and next_nonempty.endswith("|")
        if clean.startswith("# "):
            draw_block(clean[2:].strip(), size=13.8, gap_before=2.0, gap_after=7.0, rule=True, color=(0.06, 0.16, 0.26))
        elif clean.startswith("## "):
            draw_block(clean[3:].strip(), size=11.3, gap_before=7.0, gap_after=3.5, color=(0.11, 0.21, 0.34), min_follow=36.0)
        elif clean.startswith("### "):
            draw_block(clean[4:].strip(), size=10.2, gap_before=5.0, gap_after=2.5, color=(0.17, 0.18, 0.26), min_follow=28.0)
        else:
            clean = re.sub(r"^(\d+)\.\s+", r"(\1) ", clean)
            draw_block(clean, size=9.6, gap_before=1.5, gap_after=4.5, min_follow=72.0 if is_tbl_cap else 0.0)
        if len(doc) >= max_pages and y > bottom_y - 20:
            break

    flush_tbl()
    flush_bq()
    # C3 / G8: subset embedded CJK fonts & compress so preview_page.pdf stays well under 2 MB!
    try:
        doc.subset_fonts()
    except Exception:
        pass
    doc.save(str(pdf_path), garbage=4, deflate=True)
    doc.close()


def _render_html_to_pdf_and_png(md_text: str, title: str, out_dir: Path, prefix: str, max_pages: int) -> tuple[Path, list[Path]]:
    import fitz

    out_dir.mkdir(parents=True, exist_ok=True)
    pdf_path = out_dir / f"{prefix}.pdf"
    has_cjk = any("\u4e00" <= ch <= "\u9fff" for ch in md_text + title)
    cjk_font = _find_cjk_font()

    if has_cjk and cjk_font:
        _render_cjk_pdf(md_text, title, pdf_path, cjk_font, max_pages)
        return pdf_path, _rasterize_pdf(pdf_path, out_dir, prefix, max_pages)

    css = """
    body { font-family: sans-serif; font-size: 9.0pt; line-height: 1.28; color: #1b1f23; }
    h1 { font-size: 13pt; color: #0f2942; border-bottom: 1.2px solid #2b4c7e; padding-bottom: 3pt; margin: 2pt 0 7pt 0; }
    h2 { font-size: 10.6pt; color: #1d3557; margin: 9pt 0 4pt 0; page-break-after: avoid; break-after: avoid; }
    h3 { font-size: 9.6pt; color: #2b2d42; margin: 7pt 0 3pt 0; page-break-after: avoid; break-after: avoid; }
    p { margin: 2.5pt 0 5pt 0; text-align: justify; }
    ul, ol { margin: 3pt 0 5pt 15pt; }
    li { margin-bottom: 2.5pt; }
    blockquote { background: #f4f7fa; border-left: 3px solid #2b4c7e; padding: 4pt 7pt; margin: 5pt 0; font-size: 8.5pt; }
    table { border-collapse: collapse; width: 100%; margin: 6pt 0; font-size: 7.8pt; border-top: 1.4px solid #1d3557; border-bottom: 1.4px solid #1d3557; }
    th, td { border-bottom: 0.5px solid #9aa5b1; padding: 3pt 4.5pt; text-align: left; }
    th { border-bottom: 1.1px solid #1d3557; color: #0f2942; font-weight: bold; }
    code { font-family: monospace; background: #f1f3f5; padding: 1pt 2pt; font-size: 8.2pt; }
    """
    full_html = f"<html><head><style>{css}</style></head><body>{_md_to_html(md_text, title)}</body></html>"
    buf = io.BytesIO()
    story = fitz.Story(html=full_html)
    mediabox = fitz.paper_rect("a4")
    where = mediabox + (42, 36, -42, -36)
    writer = fitz.DocumentWriter(buf)
    more = True
    written = 0
    while more and written < max_pages:
        dev = writer.begin_page(mediabox)
        more, _ = story.place(where)
        story.draw(dev)
        writer.end_page()
        written += 1
    writer.close()
    pdf_path.write_bytes(buf.getvalue())
    return pdf_path, _rasterize_pdf(pdf_path, out_dir, prefix, max_pages)


def render_preview(source: Path, out_dir: Path, prefix: str = "preview_page", max_pages: int = 6) -> list[Path]:
    out_dir.mkdir(parents=True, exist_ok=True)
    suf = source.suffix.lower()

    # Try native LibreOffice for DOCX if installed
    if suf == ".docx":
        soffice = shutil.which("soffice") or shutil.which("libreoffice")
        if soffice:
            try:
                with tempfile.TemporaryDirectory(prefix="lo_render_") as tmp:
                    subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", tmp, str(source)], check=True, timeout=60, capture_output=True)
                    gen_pdf = Path(tmp) / f"{source.stem}.pdf"
                    if gen_pdf.exists():
                        dst_pdf = out_dir / f"{prefix}.pdf"
                        shutil.copy2(gen_pdf, dst_pdf)
                        return _rasterize_pdf(dst_pdf, out_dir, prefix, max_pages)
            except Exception:
                pass
        md_text = _docx_to_markdown(source)
        _, pngs = _render_html_to_pdf_and_png(md_text, source.stem, out_dir, prefix, max_pages)
        return pngs

    # Try native xelatex / pdflatex (+ bibtex + 2x recompile so citations & \ref resolve!)
    if suf == ".tex":
        tex_bin = shutil.which("xelatex") or shutil.which("pdflatex")
        bibtex_bin = shutil.which("bibtex")
        if tex_bin:
            try:
                with tempfile.TemporaryDirectory(prefix="tex_render_") as tmp:
                    tmp_dir = Path(tmp)
                    shutil.copy2(source, tmp_dir / source.name)
                    for sib in source.parent.glob("*.bib"):
                        shutil.copy2(sib, tmp_dir / sib.name)
                    subprocess.run([tex_bin, "-interaction=nonstopmode", source.name], cwd=tmp_dir, timeout=60, capture_output=True)
                    aux_file = tmp_dir / f"{source.stem}.aux"
                    if bibtex_bin and aux_file.exists() and "\\citation" in aux_file.read_text(encoding="utf-8", errors="replace"):
                        subprocess.run([bibtex_bin, source.stem], cwd=tmp_dir, timeout=40, capture_output=True)
                        subprocess.run([tex_bin, "-interaction=nonstopmode", source.name], cwd=tmp_dir, timeout=60, capture_output=True)
                    subprocess.run([tex_bin, "-interaction=nonstopmode", source.name], cwd=tmp_dir, timeout=60, capture_output=True)
                    gen_pdf = tmp_dir / f"{source.stem}.pdf"
                    if gen_pdf.exists():
                        dst_pdf = out_dir / f"{prefix}.pdf"
                        shutil.copy2(gen_pdf, dst_pdf)
                        return _rasterize_pdf(dst_pdf, out_dir, prefix, max_pages)
            except Exception:
                pass
        md_text = _strip_latex_to_markdown(source.read_text(encoding="utf-8", errors="replace"), bib_dir=source.parent)
        _, pngs = _render_html_to_pdf_and_png(md_text, source.stem, out_dir, prefix, max_pages)
        return pngs

    if suf == ".pdf":
        return _rasterize_pdf(source, out_dir, prefix, max_pages)

    md_text = source.read_text(encoding="utf-8", errors="replace")
    _, pngs = _render_html_to_pdf_and_png(md_text, source.stem, out_dir, prefix, max_pages)
    return pngs


def main() -> int:
    ap = argparse.ArgumentParser(description="Render publication-grade PDF/PNG visual previews.")
    ap.add_argument("--source", type=Path, required=True)
    ap.add_argument("--out-dir", type=Path, default=Path("/app/output"))
    ap.add_argument("--prefix", type=str, default="preview_page")
    ap.add_argument("--max-pages", type=int, default=6)
    args = ap.parse_args()
    pngs = render_preview(args.source, args.out_dir, args.prefix, args.max_pages)
    print(f"PREVIEW_OK pages={len(pngs)} files={[str(p) for p in pngs]}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
