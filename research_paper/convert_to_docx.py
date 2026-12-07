#!/usr/bin/env python3
"""
convert_to_docx.py
==================
Converts nutri_eye_paper.tex to a professionally formatted Microsoft Word
DOCX file while preserving:
  - Document structure (title, author, sections, subsections)
  - Abstract and keywords
  - Ordered and unordered lists
  - Tables (booktabs-style)
  - Mathematical notation (inline and display)
  - Bold, italic, and monospace text formatting
  - Citations and bibliography
  - Special LaTeX characters and spacing

Usage
-----
    python3 convert_to_docx.py

Output
------
    nutri_eye_paper.docx  (written to the same directory as this script)
"""

import os
import re
import sys

try:
    from docx import Document
    from docx.shared import Pt, RGBColor, Inches
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
except ImportError:
    sys.exit(
        "python-docx is required. Install it with:  pip install python-docx"
    )

# ---------------------------------------------------------------------------
# Paths
# ---------------------------------------------------------------------------
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
INPUT_TEX = os.path.join(SCRIPT_DIR, "nutri_eye_paper.tex")
OUTPUT_DOCX = os.path.join(SCRIPT_DIR, "nutri_eye_paper.docx")


# ---------------------------------------------------------------------------
# LaTeX text-processing helpers
# ---------------------------------------------------------------------------

def _strip_comments(text: str) -> str:
    r"""Remove LaTeX % comments (but keep literal \% escaped percent signs)."""
    return re.sub(r"(?<!\\)%.*", "", text)


def _collapse_whitespace(text: str) -> str:
    """Collapse multiple blanks/newlines inside a paragraph into a single
    space, then strip leading/trailing whitespace."""
    text = re.sub(r"\n{2,}", "\n\n", text)   # keep paragraph breaks
    text = re.sub(r"[ \t]+", " ", text)
    return text.strip()


# Map of simple LaTeX commands to their Unicode / text equivalents.
_SIMPLE_REPLACEMENTS = [
    # Non-breaking space
    (r"~", "\u00a0"),
    # Em dash and en dash
    (r"---", "\u2014"),
    (r"--", "\u2013"),
    # Escaped percent
    (r"\\%", "%"),
    # Escaped ampersand
    (r"\\&", "&"),
    # Escaped underscore
    (r"\\_", "_"),
    # Escaped tilde
    (r"\\textasciitilde\b", "~"),
    # Escaped dollar
    (r"\\\\", "\n"),
    # Thin space
    (r"\\,", "\u202f"),
    # \cite{...}  ->  [key] or [key1, key2]
]


def _resolve_cite(match: re.Match) -> str:
    keys = [k.strip() for k in match.group(1).split(",")]
    return "[" + ", ".join(keys) + "]"


def _clean_math(math: str) -> str:
    """Very lightweight math-to-Unicode helper for common patterns."""
    replacements = [
        (r"\\times", "×"),
        (r"\\cdot", "·"),
        (r"\\leq", "≤"),
        (r"\\geq", "≥"),
        (r"\\neq", "≠"),
        (r"\\approx", "≈"),
        (r"\\pm", "±"),
        (r"\\rightarrow", "→"),
        (r"\\leftarrow", "←"),
        (r"\\Rightarrow", "⇒"),
        (r"\\alpha", "α"),
        (r"\\beta", "β"),
        (r"\\gamma", "γ"),
        (r"\\delta", "δ"),
        (r"\\epsilon", "ε"),
        (r"\\lambda", "λ"),
        (r"\\mu", "μ"),
        (r"\\sigma", "σ"),
        (r"\\tau", "τ"),
        (r"\\phi", "φ"),
        (r"\\pi", "π"),
        (r"\\infty", "∞"),
        (r"\\sum", "∑"),
        (r"\\prod", "∏"),
        (r"\^{([^}]+)}", lambda m: _superscript_str(m.group(1))),
        (r"\^([A-Za-z0-9])", lambda m: _superscript_str(m.group(1))),
        (r"_{([^}]+)}", lambda m: _subscript_str(m.group(1))),
        (r"_([A-Za-z0-9])", lambda m: _subscript_str(m.group(1))),
        (r"\\frac{([^}]+)}{([^}]+)}", r"(\1)/(\2)"),
        (r"\\mathbf{([^}]+)}", r"\1"),
        (r"\\mathrm{([^}]+)}", r"\1"),
        (r"\\text{([^}]+)}", r"\1"),
        (r"\\emph{([^}]+)}", r"\1"),
        (r"\\textbf{([^}]+)}", r"\1"),
        (r"[{}]", ""),
    ]
    for pat, repl in replacements:
        if callable(repl):
            math = re.sub(pat, repl, math)
        else:
            math = re.sub(pat, repl, math)
    return math


_SUPER = str.maketrans("0123456789+-=()", "⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼⁽⁾")
_SUB = str.maketrans("0123456789+-=()", "₀₁₂₃₄₅₆₇₈₉₊₋₌₍₎")


def _superscript_str(s: str) -> str:
    return s.translate(_SUPER)


def _subscript_str(s: str) -> str:
    return s.translate(_SUB)


def latex_to_plain(text: str) -> str:
    """Convert a snippet of LaTeX markup to a plain-text string suitable
    for writing into a DOCX paragraph without run-level formatting."""
    # Inline math: $...$
    text = re.sub(r"\$\$(.+?)\$\$", lambda m: _clean_math(m.group(1)), text, flags=re.DOTALL)
    text = re.sub(r"\$(.+?)\$", lambda m: _clean_math(m.group(1)), text, flags=re.DOTALL)
    # \cite{...}
    text = re.sub(r"\\cite\{([^}]+)\}", _resolve_cite, text)
    # \ref{...}
    text = re.sub(r"\\ref\{[^}]+\}", "", text)
    # \label{...}
    text = re.sub(r"\\label\{[^}]+\}", "", text)
    # \url{...}
    text = re.sub(r"\\url\{([^}]+)\}", r"\1", text)
    # \href{url}{text}
    text = re.sub(r"\\href\{[^}]+\}\{([^}]+)\}", r"\1", text)
    # Formatting commands (unwrap content only for plain text)
    text = re.sub(r"\\textbf\{([^}]+)\}", r"\1", text)
    text = re.sub(r"\\textit\{([^}]+)\}", r"\1", text)
    text = re.sub(r"\\emph\{([^}]+)\}", r"\1", text)
    text = re.sub(r"\\texttt\{([^}]+)\}", r"\1", text)
    text = re.sub(r"\\textsc\{([^}]+)\}", r"\1", text)
    text = re.sub(r"\\textrm\{([^}]+)\}", r"\1", text)
    text = re.sub(r"\\textsl\{([^}]+)\}", r"\1", text)
    text = re.sub(r"\\underline\{([^}]+)\}", r"\1", text)
    # \footnote{...} -> drop
    text = re.sub(r"\\footnote\{[^}]+\}", "", text)
    # \IEEEauthorblockN{...}, \IEEEauthorblockA{...}
    text = re.sub(r"\\IEEEauthorblock[NA]\{([^}]+)\}", r"\1", text)
    # \textit inside larger command
    text = re.sub(r"\\it\b", "", text)
    # Ligatures / special characters
    for pat, repl in _SIMPLE_REPLACEMENTS:
        if callable(repl):
            text = re.sub(pat, repl, text)
        else:
            text = re.sub(pat, repl, text)
    # Curly-brace groups: remove surrounding braces
    text = re.sub(r"\{([^{}]*)\}", r"\1", text)
    text = re.sub(r"\{([^{}]*)\}", r"\1", text)
    text = re.sub(r"[{}]", "", text)
    # Remaining backslash commands
    text = re.sub(r"\\[a-zA-Z]+\*?", " ", text)
    # Normalise spaces
    text = re.sub(r"[ \t]+", " ", text).strip()
    return text


# ---------------------------------------------------------------------------
# Run-level rich text (preserves bold / italic / monospace)
# ---------------------------------------------------------------------------

def _add_rich_runs(paragraph, latex_snippet: str) -> None:
    """Parse a LaTeX text snippet and add runs with appropriate formatting
    to *paragraph*.  Handles \\textbf, \\textit, \\emph, \\texttt, inline
    math, \\cite, \\url, \\ref, and plain text."""

    # We'll tokenise the snippet into a list of (text, bold, italic, mono)
    # tuples, then add them as separate runs.
    tokens: list[tuple[str, bool, bool, bool]] = []

    i = 0
    # Resolve non-formatting macros first (citation, url, ref, label)
    latex_snippet = re.sub(r"\\cite\{([^}]+)\}", _resolve_cite, latex_snippet)
    latex_snippet = re.sub(r"\\ref\{[^}]+\}", "", latex_snippet)
    latex_snippet = re.sub(r"\\label\{[^}]+\}", "", latex_snippet)
    latex_snippet = re.sub(r"\\url\{([^}]+)\}", r"\1", latex_snippet)
    latex_snippet = re.sub(r"\\href\{[^}]+\}\{([^}]+)\}", r"\1", latex_snippet)
    latex_snippet = re.sub(r"\\footnote\{[^}]+\}", "", latex_snippet)
    # Non-breaking space, dashes
    for pat, repl in _SIMPLE_REPLACEMENTS:
        if not callable(repl):
            latex_snippet = re.sub(pat, repl, latex_snippet)

    def _flush_text(text: str, bold: bool, italic: bool, mono: bool):
        if not text:
            return
        tokens.append((text, bold, italic, mono))

    def _parse(src: str, bold=False, italic=False, mono=False):
        """Recursively parse src, accumulating tokens."""
        while src:
            # Look for the next formatting command or math
            m_bf = re.search(r"\\textbf\{", src)
            m_it = re.search(r"\\(?:textit|emph|it)\{", src)
            m_tt = re.search(r"\\texttt\{", src)
            m_sc = re.search(r"\\textsc\{", src)
            m_rm = re.search(r"\\(?:textrm|textsl|underline)\{", src)
            m_math = re.search(r"\$\$?", src)
            m_cmd = re.search(r"\\[a-zA-Z]+\*?\{", src)

            candidates = []
            for m in [m_bf, m_it, m_tt, m_sc, m_rm, m_math, m_cmd]:
                if m:
                    candidates.append(m)
            if not candidates:
                # Plain text remainder
                _flush_text(_clean_latex_text(src), bold, italic, mono)
                break
            first = min(candidates, key=lambda x: x.start())
            # Text before the match
            before = src[: first.start()]
            if before:
                _flush_text(_clean_latex_text(before), bold, italic, mono)
            src = src[first.start():]

            if first in [m_math]:
                # Inline math
                if src.startswith("$$"):
                    end = src.find("$$", 2)
                    if end == -1:
                        _flush_text(src, bold, italic, mono)
                        break
                    math_body = src[2:end]
                    _flush_text(_clean_math(math_body), bold, italic, False)
                    src = src[end + 2:]
                else:
                    end = src.find("$", 1)
                    if end == -1:
                        _flush_text(src, bold, italic, mono)
                        break
                    math_body = src[1:end]
                    _flush_text(_clean_math(math_body), bold, italic, False)
                    src = src[end + 1:]
                continue

            # It's a command with {
            cmd_match = re.match(r"\\([a-zA-Z]+)\*?\{", src)
            if not cmd_match:
                # Unexpected; skip one char
                _flush_text(src[0], bold, italic, mono)
                src = src[1:]
                continue
            cmd = cmd_match.group(1)
            brace_start = cmd_match.end() - 1
            # Find matching closing brace
            depth = 0
            idx = brace_start
            while idx < len(src):
                if src[idx] == "{":
                    depth += 1
                elif src[idx] == "}":
                    depth -= 1
                    if depth == 0:
                        break
                idx += 1
            inner = src[brace_start + 1: idx]
            src = src[idx + 1:]
            new_bold = bold or cmd in ("textbf",)
            new_italic = italic or cmd in ("textit", "emph", "it", "textsl")
            new_mono = mono or cmd in ("texttt",)
            _parse(inner, new_bold, new_italic, new_mono)

    def _clean_latex_text(text: str) -> str:
        # Remove leftover braces and unknown commands
        text = re.sub(r"\{([^{}]*)\}", r"\1", text)
        text = re.sub(r"\{([^{}]*)\}", r"\1", text)
        text = re.sub(r"[{}]", "", text)
        text = re.sub(r"\\[a-zA-Z]+\*?", " ", text)
        text = re.sub(r"[ \t]+", " ", text)
        return text

    _parse(latex_snippet)

    for text, bold, italic, mono in tokens:
        if not text:
            continue
        run = paragraph.add_run(text)
        run.bold = bold
        run.italic = italic
        if mono:
            run.font.name = "Courier New"
            run.font.size = Pt(10)


# ---------------------------------------------------------------------------
# LaTeX document parser
# ---------------------------------------------------------------------------

class LatexParser:
    """Minimal state-machine parser for the specific structure of
    nutri_eye_paper.tex.  Produces a list of structured 'blocks' that the
    DOCX writer can consume."""

    def __init__(self, source: str):
        self.source = source
        self.blocks: list[dict] = []

    def parse(self) -> list[dict]:
        text = _strip_comments(self.source)

        # Extract document body (\begin{document} ... \end{document})
        body_match = re.search(
            r"\\begin\{document\}(.*?)\\end\{document\}", text, re.DOTALL
        )
        body = body_match.group(1) if body_match else text

        # Preamble: title and author — use brace-matching to handle nested braces
        def _extract_braced(src: str, cmd: str) -> str | None:
            """Return the content of the outermost braces after \\cmd."""
            m = re.search(r"\\" + re.escape(cmd) + r"\{", src)
            if not m:
                return None
            depth, idx = 0, m.end() - 1
            while idx < len(src):
                if src[idx] == "{":
                    depth += 1
                elif src[idx] == "}":
                    depth -= 1
                    if depth == 0:
                        return src[m.end(): idx]
                idx += 1
            return None

        title_raw = _extract_braced(text, "title")
        if title_raw:
            self.blocks.append({"type": "title", "content": title_raw.strip()})

        author_raw = _extract_braced(text, "author")
        if author_raw:
            raw = author_raw
            # Extract name and affiliation
            name_m = re.search(r"\\IEEEauthorblockN\{([^}]+)\}", raw)
            aff_raw = _extract_braced(raw, "IEEEauthorblockA")
            author_parts = []
            if name_m:
                author_parts.append(name_m.group(1).strip())
            if aff_raw:
                aff_text = re.sub(r"\\textit\{([^}]+)\}", r"\1", aff_raw)
                aff_text = re.sub(r"\\\\", "\n", aff_text)
                aff_text = re.sub(r"[{}\\]", "", aff_text).strip()
                author_parts.append(aff_text)
            self.blocks.append({"type": "author", "content": "\n".join(author_parts)})

        # \maketitle → ignored (title/author already captured)

        # Process body line by line / environment by environment
        self._parse_body(body)
        return self.blocks

    # ------------------------------------------------------------------
    def _parse_body(self, body: str) -> None:
        # We walk through the body extracting known constructs in order.
        pos = 0
        length = len(body)

        while pos < length:
            # Skip whitespace / blank lines
            ws = re.match(r"\s*", body[pos:])
            if ws:
                pos += ws.end()
            if pos >= length:
                break

            # \maketitle, \title{...}, \author{...} — skip (already extracted)
            m = re.match(r"\\maketitle\b", body[pos:])
            if m:
                pos += m.end()
                continue

            m = re.match(r"\\title\{", body[pos:])
            if m:
                depth, idx = 0, pos + m.start()
                while idx < length:
                    if body[idx] == "{":
                        depth += 1
                    elif body[idx] == "}":
                        depth -= 1
                        if depth == 0:
                            break
                    idx += 1
                pos = idx + 1
                continue

            m = re.match(r"\\author\{", body[pos:])
            if m:
                depth, idx = 0, pos + m.start()
                while idx < length:
                    if body[idx] == "{":
                        depth += 1
                    elif body[idx] == "}":
                        depth -= 1
                        if depth == 0:
                            break
                    idx += 1
                pos = idx + 1
                continue

            # \begin{abstract}
            m = re.match(r"\\begin\{abstract\}", body[pos:])
            if m:
                end_m = re.search(r"\\end\{abstract\}", body[pos:])
                if end_m:
                    inner = body[pos + m.end(): pos + end_m.start()]
                    self.blocks.append({"type": "abstract", "content": inner.strip()})
                    pos += end_m.end()
                else:
                    pos += m.end()
                continue

            # \begin{IEEEkeywords}
            m = re.match(r"\\begin\{IEEEkeywords\}", body[pos:])
            if m:
                end_m = re.search(r"\\end\{IEEEkeywords\}", body[pos:])
                if end_m:
                    inner = body[pos + m.end(): pos + end_m.start()]
                    self.blocks.append({"type": "keywords", "content": inner.strip()})
                    pos += end_m.end()
                else:
                    pos += m.end()
                continue

            # \section*{...} and \section{...}
            m = re.match(r"\\section\*?\{(.+?)\}", body[pos:])
            if m:
                self.blocks.append(
                    {"type": "section", "content": m.group(1).strip()}
                )
                pos += m.end()
                continue

            # \subsection{...}
            m = re.match(r"\\subsection\*?\{(.+?)\}", body[pos:])
            if m:
                self.blocks.append(
                    {"type": "subsection", "content": m.group(1).strip()}
                )
                pos += m.end()
                continue

            # \subsubsection{...}
            m = re.match(r"\\subsubsection\*?\{(.+?)\}", body[pos:])
            if m:
                self.blocks.append(
                    {"type": "subsubsection", "content": m.group(1).strip()}
                )
                pos += m.end()
                continue

            # \begin{table}
            m = re.match(r"\\begin\{table\}", body[pos:], re.IGNORECASE)
            if m:
                end_m = re.search(r"\\end\{table\}", body[pos:], re.IGNORECASE)
                if end_m:
                    inner = body[pos + m.end(): pos + end_m.start()]
                    self.blocks.append({"type": "table", "content": inner.strip()})
                    pos += end_m.end()
                else:
                    pos += m.end()
                continue

            # \begin{enumerate}
            m = re.match(r"\\begin\{enumerate\}", body[pos:])
            if m:
                end_m = re.search(r"\\end\{enumerate\}", body[pos:])
                if end_m:
                    inner = body[pos + m.end(): pos + end_m.start()]
                    items = re.split(r"\\item\b", inner)
                    items = [i.strip() for i in items if i.strip()]
                    self.blocks.append({"type": "enumerate", "items": items})
                    pos += end_m.end()
                else:
                    pos += m.end()
                continue

            # \begin{itemize}
            m = re.match(r"\\begin\{itemize\}", body[pos:])
            if m:
                end_m = re.search(r"\\end\{itemize\}", body[pos:])
                if end_m:
                    inner = body[pos + m.end(): pos + end_m.start()]
                    items = re.split(r"\\item\b", inner)
                    items = [i.strip() for i in items if i.strip()]
                    self.blocks.append({"type": "itemize", "items": items})
                    pos += end_m.end()
                else:
                    pos += m.end()
                continue

            # \begin{equation}
            m = re.match(r"\\begin\{equation\*?\}", body[pos:])
            if m:
                end_m = re.search(r"\\end\{equation\*?\}", body[pos:])
                if end_m:
                    eq = body[pos + m.end(): pos + end_m.start()].strip()
                    self.blocks.append({"type": "equation", "content": eq})
                    pos += end_m.end()
                else:
                    pos += m.end()
                continue

            # \begin{align}
            m = re.match(r"\\begin\{align\*?\}", body[pos:])
            if m:
                end_m = re.search(r"\\end\{align\*?\}", body[pos:])
                if end_m:
                    eq = body[pos + m.end(): pos + end_m.start()].strip()
                    self.blocks.append({"type": "equation", "content": eq})
                    pos += end_m.end()
                else:
                    pos += m.end()
                continue

            # \begin{thebibliography}
            m = re.match(r"\\begin\{thebibliography\}\{[^}]*\}", body[pos:])
            if m:
                end_m = re.search(r"\\end\{thebibliography\}", body[pos:])
                if end_m:
                    inner = body[pos + m.end(): pos + end_m.start()]
                    self.blocks.append(
                        {"type": "bibliography", "content": inner.strip()}
                    )
                    pos += end_m.end()
                else:
                    pos += m.end()
                continue

            # Any other \begin{...} environment: skip gracefully
            m = re.match(r"\\begin\{([^}]+)\}", body[pos:])
            if m:
                env = m.group(1)
                end_m = re.search(r"\\end\{" + re.escape(env) + r"\}", body[pos:])
                if end_m:
                    pos += end_m.end()
                else:
                    pos += m.end()
                continue

            # Paragraph: read until a blank line or the next command block
            par_end = re.search(
                r"\n\s*\n|(?=\\(?:section|subsection|subsubsection|begin|end|maketitle)\b)",
                body[pos:],
            )
            if par_end:
                chunk = body[pos: pos + par_end.start()].strip()
                pos += par_end.end()
            else:
                chunk = body[pos:].strip()
                pos = length

            if chunk:
                # Skip pure command lines
                if re.match(r"^\\[a-zA-Z]+(\[.*?\])?\{.*?\}\s*$", chunk):
                    continue
                self.blocks.append({"type": "paragraph", "content": chunk})


# ---------------------------------------------------------------------------
# Table parser
# ---------------------------------------------------------------------------

def parse_table(latex_table: str) -> dict:
    """Extract caption and tabular data from a LaTeX table environment."""
    caption_m = re.search(r"\\caption\{(.+?)\}", latex_table, re.DOTALL)
    caption = caption_m.group(1).strip() if caption_m else ""

    tab_m = re.search(
        r"\\begin\{tabular\}\{([^}]+)\}(.*?)\\end\{tabular\}",
        latex_table,
        re.DOTALL,
    )
    rows: list[list[str]] = []
    col_spec = ""
    if tab_m:
        col_spec = tab_m.group(1)
        tab_body = tab_m.group(2)
        # Remove toprule/midrule/bottomrule/hline
        tab_body = re.sub(r"\\(?:toprule|midrule|bottomrule|hline)\s*", "", tab_body)
        # Remove \renewcommand etc.
        tab_body = re.sub(r"\\renewcommand\{[^}]+\}\{[^}]+\}\s*", "", tab_body)
        for raw_row in tab_body.split(r"\\"):
            raw_row = raw_row.strip()
            if not raw_row:
                continue
            cells = [latex_to_plain(c.strip()) for c in raw_row.split("&")]
            if any(c for c in cells):
                rows.append(cells)

    # Number of columns from col_spec
    num_cols = len(re.findall(r"[lcr]", col_spec)) if col_spec else (len(rows[0]) if rows else 1)

    return {
        "caption": latex_to_plain(caption),
        "rows": rows,
        "num_cols": num_cols,
    }


# ---------------------------------------------------------------------------
# Bibliography parser
# ---------------------------------------------------------------------------

def parse_bibliography(bib_text: str) -> list[dict]:
    entries = []
    for m in re.finditer(
        r"\\bibitem\{([^}]+)\}(.*?)(?=\\bibitem\{|$)", bib_text, re.DOTALL
    ):
        key = m.group(1).strip()
        body = m.group(2).strip()
        body = latex_to_plain(body)
        body = re.sub(r"\s+", " ", body).strip()
        entries.append({"key": key, "text": body})
    return entries


# ---------------------------------------------------------------------------
# DOCX writer
# ---------------------------------------------------------------------------

def _set_paragraph_spacing(para, space_before=0, space_after=6):
    para.paragraph_format.space_before = Pt(space_before)
    para.paragraph_format.space_after = Pt(space_after)


def _add_table_border(table):
    """Add simple black borders to a table."""
    tbl = table._tbl
    tblPr = tbl.tblPr
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        tbl.insert(0, tblPr)
    tblBorders = OxmlElement("w:tblBorders")
    for border_name in ("top", "left", "bottom", "right", "insideH", "insideV"):
        border = OxmlElement(f"w:{border_name}")
        border.set(qn("w:val"), "single")
        border.set(qn("w:sz"), "4")
        border.set(qn("w:space"), "0")
        border.set(qn("w:color"), "000000")
        tblBorders.append(border)
    tblPr.append(tblBorders)


def build_docx(blocks: list[dict]) -> Document:
    doc = Document()

    # --- Page margins ---
    from docx.shared import Inches as _Inches
    for section in doc.sections:
        section.top_margin = _Inches(1)
        section.bottom_margin = _Inches(1)
        section.left_margin = _Inches(1.25)
        section.right_margin = _Inches(1.25)

    # --- Styles ---
    styles = doc.styles

    def _style_exists(name):
        try:
            styles[name]
            return True
        except KeyError:
            return False

    # Adjust built-in heading styles
    for heading_name, font_size, bold in [
        ("Heading 1", 14, True),
        ("Heading 2", 12, True),
        ("Heading 3", 11, True),
    ]:
        if _style_exists(heading_name):
            h = styles[heading_name]
            h.font.size = Pt(font_size)
            h.font.bold = bold
            h.font.color.rgb = RGBColor(0, 0, 0)

    # Normal style
    if _style_exists("Normal"):
        styles["Normal"].font.name = "Times New Roman"
        styles["Normal"].font.size = Pt(11)

    bib_counter = [0]  # mutable counter for bibliography numbering

    for block in blocks:
        btype = block["type"]

        # ---- Title ----
        if btype == "title":
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run(latex_to_plain(block["content"]))
            run.bold = True
            run.font.size = Pt(16)
            run.font.name = "Times New Roman"
            _set_paragraph_spacing(p, 12, 6)

        # ---- Author ----
        elif btype == "author":
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run(block["content"])
            run.font.size = Pt(11)
            run.font.name = "Times New Roman"
            _set_paragraph_spacing(p, 0, 12)

        # ---- Abstract ----
        elif btype == "abstract":
            h = doc.add_heading("Abstract", level=1)
            _set_paragraph_spacing(h, 12, 4)
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            _add_rich_runs(p, block["content"])
            _set_paragraph_spacing(p, 0, 6)

        # ---- Keywords ----
        elif btype == "keywords":
            p = doc.add_paragraph()
            run = p.add_run("Keywords: ")
            run.bold = True
            run.font.name = "Times New Roman"
            run2 = p.add_run(latex_to_plain(block["content"]))
            run2.italic = True
            run2.font.name = "Times New Roman"
            _set_paragraph_spacing(p, 0, 12)

        # ---- Section ----
        elif btype == "section":
            h = doc.add_heading(latex_to_plain(block["content"]), level=1)
            _set_paragraph_spacing(h, 12, 4)

        # ---- Subsection ----
        elif btype == "subsection":
            h = doc.add_heading(latex_to_plain(block["content"]), level=2)
            _set_paragraph_spacing(h, 8, 2)

        # ---- Subsubsection ----
        elif btype == "subsubsection":
            h = doc.add_heading(latex_to_plain(block["content"]), level=3)
            _set_paragraph_spacing(h, 6, 2)

        # ---- Paragraph ----
        elif btype == "paragraph":
            content = block["content"]
            if not content.strip():
                continue
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            _add_rich_runs(p, content)
            _set_paragraph_spacing(p, 0, 6)

        # ---- Enumerate ----
        elif btype == "enumerate":
            for idx, item in enumerate(block["items"], 1):
                p = doc.add_paragraph(style="List Number")
                _add_rich_runs(p, item)
                _set_paragraph_spacing(p, 0, 3)

        # ---- Itemize ----
        elif btype == "itemize":
            for item in block["items"]:
                p = doc.add_paragraph(style="List Bullet")
                _add_rich_runs(p, item)
                _set_paragraph_spacing(p, 0, 3)

        # ---- Equation ----
        elif btype == "equation":
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run(_clean_math(block["content"]))
            run.italic = True
            run.font.name = "Cambria Math"
            _set_paragraph_spacing(p, 6, 6)

        # ---- Table ----
        elif btype == "table":
            tdata = parse_table(block["content"])
            if tdata["caption"]:
                cap_p = doc.add_paragraph()
                _set_paragraph_spacing(cap_p, 8, 2)
                run = cap_p.add_run("Table: " + tdata["caption"])
                run.bold = True
                run.font.name = "Times New Roman"
                run.font.size = Pt(10)
                cap_p.alignment = WD_ALIGN_PARAGRAPH.CENTER

            rows = tdata["rows"]
            if rows:
                num_cols = max(len(r) for r in rows)
                table = doc.add_table(rows=len(rows), cols=num_cols)
                table.style = "Table Grid"
                _add_table_border(table)
                for r_idx, row_cells in enumerate(rows):
                    tr = table.rows[r_idx]
                    for c_idx, cell_text in enumerate(row_cells):
                        if c_idx < num_cols:
                            cell = tr.cells[c_idx]
                            cell.text = cell_text
                            # Bold first row (header)
                            if r_idx == 0:
                                for run in cell.paragraphs[0].runs:
                                    run.bold = True
                            cell.paragraphs[0].paragraph_format.space_after = Pt(2)
                doc.add_paragraph()  # spacing after table

        # ---- Bibliography ----
        elif btype == "bibliography":
            h = doc.add_heading("References", level=1)
            _set_paragraph_spacing(h, 12, 4)
            entries = parse_bibliography(block["content"])
            for entry in entries:
                bib_counter[0] += 1
                p = doc.add_paragraph()
                run_num = p.add_run(f"[{bib_counter[0]}]\t")
                run_num.bold = True
                run_num.font.name = "Times New Roman"
                run_text = p.add_run(entry["text"])
                run_text.font.name = "Times New Roman"
                p.paragraph_format.left_indent = Pt(24)
                p.paragraph_format.first_line_indent = Pt(-24)
                _set_paragraph_spacing(p, 0, 3)

    return doc


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

def main():
    if not os.path.isfile(INPUT_TEX):
        sys.exit(f"Input file not found: {INPUT_TEX}")

    print(f"Reading  {INPUT_TEX}")
    with open(INPUT_TEX, encoding="utf-8") as fh:
        source = fh.read()

    print("Parsing LaTeX …")
    parser = LatexParser(source)
    blocks = parser.parse()
    print(f"  Found {len(blocks)} blocks")

    print("Building DOCX …")
    doc = build_docx(blocks)

    doc.save(OUTPUT_DOCX)
    print(f"Saved   {OUTPUT_DOCX}")


if __name__ == "__main__":
    main()
