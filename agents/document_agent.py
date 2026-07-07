"""
Document Agent
--------------
Job: Take the final article (title + Markdown-ish body) and export it
as a DOCX and/or PDF file, saved to an output folder, and return the
file path(s) that the user can download.
"""

import os
import re
from datetime import datetime

from docx import Document
from docx.shared import Pt
from fpdf import FPDF


def _slugify(text: str) -> str:
    text = re.sub(r"[^a-zA-Z0-9\s-]", "", text).strip().lower()
    text = re.sub(r"[\s_-]+", "_", text)
    return text[:60] if text else "article"


def _parse_sections(body: str):
    """
    Small Markdown parser: splits body into a list of blocks:
      {"type": "heading", "level": 1|2|3, "text": str}
      {"type": "bullet",  "text": str}
      {"type": "paragraph", "text": str}

    "text" may still contain inline **bold** / *italic* markers, which
    the renderers (DOCX/PDF) turn into real bold/italic runs.
    """
    blocks = []
    for raw_line in body.split("\n"):
        line = raw_line.strip()
        if not line:
            continue

        if line.startswith("### "):
            blocks.append({"type": "heading", "level": 3, "text": line[4:].strip()})
        elif line.startswith("## "):
            blocks.append({"type": "heading", "level": 2, "text": line[3:].strip()})
        elif line.startswith("# "):
            blocks.append({"type": "heading", "level": 1, "text": line[2:].strip()})
        elif line.startswith(("* ", "- ")) or re.match(r"^\d+\.\s", line):
            # bullet or numbered list item -> strip the marker, keep inline markup
            text = re.sub(r"^(\*|-)\s+", "", line)
            text = re.sub(r"^\d+\.\s+", "", text)
            blocks.append({"type": "bullet", "text": text.strip()})
        else:
            blocks.append({"type": "paragraph", "text": line})
    return blocks


def _split_inline_runs(text: str):
    """
    Splits a line into (text, bold, italic) run tuples based on
    **bold**, *italic*, and ***bold italic*** Markdown markers, so
    renderers can apply real formatting instead of printing '**' literally.
    """
    runs = []
    pattern = re.compile(r"(\*\*\*.+?\*\*\*|\*\*.+?\*\*|\*.+?\*)")
    pos = 0
    for match in pattern.finditer(text):
        if match.start() > pos:
            runs.append((text[pos:match.start()], False, False))
        chunk = match.group(0)
        if chunk.startswith("***") and chunk.endswith("***"):
            runs.append((chunk[3:-3], True, True))
        elif chunk.startswith("**") and chunk.endswith("**"):
            runs.append((chunk[2:-2], True, False))
        else:
            runs.append((chunk[1:-1], False, True))
        pos = match.end()
    if pos < len(text):
        runs.append((text[pos:], False, False))
    return runs or [(text, False, False)]


_PDF_SAFE_REPLACEMENTS = {
    "\u2013": "-",   # en dash
    "\u2014": "-",   # em dash
    "\u2018": "'",   # left single quote
    "\u2019": "'",   # right single quote / apostrophe
    "\u201c": '"',   # left double quote
    "\u201d": '"',   # right double quote
    "\u2026": "...", # ellipsis
    "\u2022": "-",   # bullet
    "\u00a0": " ",   # non-breaking space
    "\u2212": "-",   # minus sign
}


def _pdf_safe(text: str) -> str:
    """
    The core PDF 'Helvetica' font only supports Latin-1. LLM output often
    contains smart quotes/dashes (from Markdown or natural writing) that
    fall outside that range and crash fpdf2. Normalize those to plain
    ASCII equivalents, then drop anything else that's still unencodable
    so PDF generation never crashes on unexpected characters.
    """
    for src, replacement in _PDF_SAFE_REPLACEMENTS.items():
        text = text.replace(src, replacement)
    return text.encode("latin-1", "replace").decode("latin-1")


class DocumentAgent:
    def __init__(self, output_dir: str = "output"):
        self.output_dir = output_dir
        os.makedirs(self.output_dir, exist_ok=True)

    def _base_filename(self, title: str) -> str:
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        return f"{_slugify(title)}_{stamp}"

    def generate_docx(self, title: str, body: str) -> str:
        print("[DocumentAgent] Generating DOCX...")
        doc = Document()

        doc.add_heading(title, level=0)

        for block in _parse_sections(body):
            if block["type"] == "heading":
                doc.add_heading(block["text"], level=block.get("level", 1))
            elif block["type"] == "bullet":
                p = doc.add_paragraph(style="List Bullet")
                for text, bold, italic in _split_inline_runs(block["text"]):
                    run = p.add_run(text)
                    run.bold = bold
                    run.italic = italic
                    run.font.size = Pt(11)
            else:
                p = doc.add_paragraph()
                for text, bold, italic in _split_inline_runs(block["text"]):
                    run = p.add_run(text)
                    run.bold = bold
                    run.italic = italic
                    run.font.size = Pt(11)

        filename = self._base_filename(title) + ".docx"
        filepath = os.path.join(self.output_dir, filename)
        doc.save(filepath)
        return filepath

    def _write_runs(self, pdf, text: str, base_size: int, line_h: float, indent: int = 0):
        """Write a line's inline bold/italic runs, wrapping like normal text."""
        if indent:
            pdf.set_x(pdf.l_margin + indent)
        for chunk, bold, italic in _split_inline_runs(text):
            style = ("B" if bold else "") + ("I" if italic else "")
            pdf.set_font("Helvetica", style, base_size)
            pdf.write(line_h, _pdf_safe(chunk))
        pdf.ln(line_h)

    def generate_pdf(self, title: str, body: str) -> str:
        print("[DocumentAgent] Generating PDF...")
        pdf = FPDF()
        pdf.set_auto_page_break(auto=True, margin=15)
        pdf.add_page()

        pdf.set_font("Helvetica", "B", 18)
        pdf.multi_cell(0, 10, _pdf_safe(title))
        pdf.ln(4)

        heading_sizes = {1: 16, 2: 14, 3: 12}

        for block in _parse_sections(body):
            if block["type"] == "heading":
                size = heading_sizes.get(block.get("level", 1), 14)
                pdf.ln(3)
                pdf.set_font("Helvetica", "B", size)
                pdf.multi_cell(0, 8, _pdf_safe(block["text"]))
                pdf.ln(1)
            elif block["type"] == "bullet":
                pdf.set_font("Helvetica", "", 11)
                pdf.write(7, "  -  ")
                self._write_runs(pdf, block["text"], 11, 7)
                pdf.ln(1)
            else:
                self._write_runs(pdf, block["text"], 11, 7)
                pdf.ln(2)

        filename = self._base_filename(title) + ".pdf"
        filepath = os.path.join(self.output_dir, filename)
        pdf.output(filepath)
        return filepath

    def run(self, title: str, body: str, formats: list[str]) -> dict:
        """
        formats: list containing "docx" and/or "pdf"
        Returns dict of {"docx": path_or_None, "pdf": path_or_None}
        """
        results = {"docx": None, "pdf": None}
        if "docx" in formats:
            results["docx"] = self.generate_docx(title, body)
        if "pdf" in formats:
            results["pdf"] = self.generate_pdf(title, body)
        return results