"""
engine.py - core logic of the Document Generator (no UI code in here).

Responsibilities
----------------
* read data from an .xlsx file
* read a .docx template and give a text preview of it
* replace chosen template text with Excel values (formatting is preserved)
* produce .docx or .pdf output, as one combined file or as separate files
"""
from __future__ import annotations

import os
import re
import shutil
import subprocess
import sys
import tempfile
from datetime import date, datetime
from pathlib import Path
from typing import Callable, Dict, Iterator, List, Optional, Tuple

import pandas as pd
from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph
from docxcompose.composer import Composer

ProgressCb = Optional[Callable[[int, int, str], None]]

# --------------------------------------------------------------------------
# Excel
# --------------------------------------------------------------------------

def list_sheets(xlsx_path: str) -> List[str]:
    with pd.ExcelFile(xlsx_path, engine="openpyxl") as xl:
        return list(xl.sheet_names)


def format_value(value) -> str:
    """Convert any Excel cell value into clean text for the document."""
    if value is None or (not isinstance(value, str) and pd.isna(value)):
        return ""
    if isinstance(value, (pd.Timestamp, datetime)):
        if value.hour == 0 and value.minute == 0 and value.second == 0:
            return value.strftime("%d-%m-%Y")
        return value.strftime("%d-%m-%Y %H:%M")
    if isinstance(value, date):
        return value.strftime("%d-%m-%Y")
    if isinstance(value, float):
        return str(int(value)) if value.is_integer() else f"{value:.10g}"
    return str(value).strip()


def load_excel(xlsx_path: str, sheet: Optional[str] = None) -> pd.DataFrame:
    """First row of the sheet = column names. Returns a DataFrame of objects."""
    df = pd.read_excel(xlsx_path, sheet_name=sheet or 0, engine="openpyxl", dtype=object)
    df = df.dropna(how="all")                       # ignore fully empty rows
    df.columns = [str(c).strip() for c in df.columns]
    df = df.loc[:, [not c.startswith("Unnamed:") for c in df.columns]]
    df = df.reset_index(drop=True)
    if df.empty:
        raise ValueError("The selected sheet has no data rows.")
    return df


# --------------------------------------------------------------------------
# Template reading
# --------------------------------------------------------------------------

def _para_text(p: Paragraph) -> str:
    # Same definition of "text" that the replacer uses (direct runs only).
    return "".join(r.text for r in p.runs)


def iter_block_paragraphs(parent) -> Iterator[Paragraph]:
    """All paragraphs below `parent` (Document / _Cell), including nested tables."""
    element = getattr(parent, "element", None)
    body = element.body if element is not None and hasattr(element, "body") else parent._element
    for child in body.iterchildren():
        tag = child.tag.rsplit("}", 1)[-1]
        if tag == "p":
            yield Paragraph(child, parent)
        elif tag == "tbl":
            for row in Table(child, parent).rows:
                seen = set()
                for cell in row.cells:
                    if id(cell._tc) in seen:       # merged cells repeat
                        continue
                    seen.add(id(cell._tc))
                    yield from iter_block_paragraphs(cell)


def iter_all_paragraphs(doc) -> Iterator[Paragraph]:
    """Body + tables + headers + footers."""
    yield from iter_block_paragraphs(doc)
    for section in doc.sections:
        for part in (section.header, section.first_page_header, section.even_page_header,
                     section.footer, section.first_page_footer, section.even_page_footer):
            if part is not None and not part.is_linked_to_previous:
                yield from iter_block_paragraphs(part)


def template_preview(template_path: str) -> List[str]:
    """Plain-text lines shown in the popup. Table rows are shown as 'cell | cell'."""
    doc = Document(template_path)
    lines: List[str] = []
    for child in doc.element.body.iterchildren():
        tag = child.tag.rsplit("}", 1)[-1]
        if tag == "p":
            lines.append(_para_text(Paragraph(child, doc)))
        elif tag == "tbl":
            lines.append("┌─ table ─")
            for row in Table(child, doc).rows:
                cells, seen = [], set()
                for cell in row.cells:
                    if id(cell._tc) in seen:
                        continue
                    seen.add(id(cell._tc))
                    cells.append(" ".join(_para_text(p) for p in cell.paragraphs).strip())
                lines.append("│ " + "  |  ".join(cells))
            lines.append("└──────────")
    return lines


PLACEHOLDER_REGEX = re.compile(
    r"\{\{[^{}]+\}\}"          # {{Name}}
    r"|\$\{[^{}]+\}"           # ${Name}
    r"|\{[^{}\s][^{}]*\}"      # {Name}
    r"|<<[^<>]+>>"             # <<Name>>
    r"|«[^«»]+»"               # «Name»
    r"|\[\[[^\[\]]+\]\]"       # [[Name]]
)


def detect_placeholders(lines: List[str]) -> List[str]:
    """Unique placeholder-looking strings, in order of appearance."""
    found: List[str] = []
    for line in lines:
        for m in PLACEHOLDER_REGEX.finditer(line):
            if m.group(0) not in found:
                found.append(m.group(0))
    return found


def guess_column(placeholder: str, columns: List[str]) -> Optional[str]:
    """Match '{{ Student Name }}' to a column called 'student_name' / 'Student Name'."""
    def norm(s: str) -> str:
        return re.sub(r"[^a-z0-9]", "", s.lower())
    inner = re.sub(r"^[\{\<«\[\$]+|[\}\>»\]]+$", "", placeholder)
    key = norm(inner)
    for c in columns:
        if norm(c) == key:
            return c
    return None


# --------------------------------------------------------------------------
# Replacing text (keeps fonts / bold / etc.)
# --------------------------------------------------------------------------

def _replace_in_paragraph(p: Paragraph, pattern: re.Pattern, lookup: Dict[str, str]) -> None:
    runs = p.runs
    if not runs:
        return
    full = "".join(r.text for r in runs)
    matches = list(pattern.finditer(full))
    if not matches:
        return

    # work from the end so earlier positions stay valid
    for m in reversed(matches):
        start, end = m.start(), m.end()
        value = lookup[m.group(0)]
        runs = p.runs
        pos, first_done = 0, False
        for r in runs:
            t = r.text
            r_start, r_end = pos, pos + len(t)
            pos = r_end
            if r_end <= start or r_start >= end:
                continue                               # run not touched
            s = max(start, r_start) - r_start
            e = min(end, r_end) - r_start
            if not first_done:
                r.text = t[:s] + value + t[e:]
                first_done = True
            else:
                r.text = t[:s] + t[e:]


def render_docx(template_path: str, row: pd.Series, mappings: Dict[str, str]) -> Document:
    """mappings = {text_in_template: excel_column_name}"""
    doc = Document(template_path)
    if not mappings:
        return doc
    lookup = {k: format_value(row.get(col)) for k, col in mappings.items()}
    pattern = re.compile("|".join(re.escape(k) for k in sorted(lookup, key=len, reverse=True)))
    for p in iter_all_paragraphs(doc):
        _replace_in_paragraph(p, pattern, lookup)
    return doc


def used_in_header_footer(template_path: str, keys: List[str]) -> bool:
    """True if any mapped text sits in a header/footer (matters for combined .docx)."""
    doc = Document(template_path)
    for section in doc.sections:
        for part in (section.header, section.first_page_header, section.even_page_header,
                     section.footer, section.first_page_footer, section.even_page_footer):
            if part is None or part.is_linked_to_previous:
                continue
            text = "\n".join(_para_text(p) for p in iter_block_paragraphs(part))
            if any(k in text for k in keys):
                return True
    return False


# --------------------------------------------------------------------------
# PDF conversion
# --------------------------------------------------------------------------

def find_soffice() -> Optional[str]:
    for name in ("soffice", "libreoffice"):
        p = shutil.which(name)
        if p:
            return p
    candidates = [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    ]
    return next((c for c in candidates if os.path.exists(c)), None)


def docx_to_pdf(docx_files: List[str], out_dir: str) -> List[str]:
    """Convert .docx files to PDF. LibreOffice first, MS Word (docx2pdf) as fallback."""
    out_dir = str(out_dir)
    os.makedirs(out_dir, exist_ok=True)
    soffice = find_soffice()
    if soffice:
        with tempfile.TemporaryDirectory() as profile:     # private profile = no lock clashes
            profile_url = Path(profile).resolve().as_uri()
            cmd = [soffice, f"-env:UserInstallation={profile_url}", "--headless",
                   "--convert-to", "pdf", "--outdir", out_dir, *docx_files]
            res = subprocess.run(cmd, capture_output=True, text=True, timeout=1800)
        pdfs = [os.path.join(out_dir, Path(f).stem + ".pdf") for f in docx_files]
        if all(os.path.exists(p) for p in pdfs):
            return pdfs
        raise RuntimeError(f"LibreOffice could not create the PDF.\n{res.stderr or res.stdout}")
    try:
        from docx2pdf import convert                       # needs Microsoft Word
    except ImportError:
        raise RuntimeError(
            "PDF output needs LibreOffice (free, https://www.libreoffice.org) "
            "or Microsoft Word + 'pip install docx2pdf'. Neither was found.")
    pdfs = []
    for f in docx_files:
        target = os.path.join(out_dir, Path(f).stem + ".pdf")
        convert(f, target)
        pdfs.append(target)
    return pdfs


# --------------------------------------------------------------------------
# Main entry point
# --------------------------------------------------------------------------

def _safe_name(text: str, fallback: str) -> str:
    text = re.sub(r'[\\/:*?"<>|\r\n\t]+', "_", text).strip(" ._")
    return text[:80] or fallback


def generate(template_path: str,
             df: pd.DataFrame,
             mappings: Dict[str, str],
             out_type: str,                 # "docx" | "pdf"
             mode: str,                     # "single" | "separate"
             out_dir: str,
             name_column: Optional[str] = None,
             base_name: str = "output",
             progress: ProgressCb = None) -> List[str]:
    """Create the documents and return the list of created file paths."""
    assert out_type in ("docx", "pdf") and mode in ("single", "separate")
    os.makedirs(out_dir, exist_ok=True)
    total = len(df)
    report = progress or (lambda *_: None)

    with tempfile.TemporaryDirectory() as tmp:
        # ---------------- single combined document ----------------
        if mode == "single" and out_type == "pdf":
            # one PDF per record, then merged -> headers/footers stay correct per record
            parts = []
            for i, (_, row) in enumerate(df.iterrows(), start=1):
                path = os.path.join(tmp, f"rec_{i:05d}.docx")
                render_docx(template_path, row, mappings).save(path)
                parts.append(path)
                report(i, total + 2, f"Filling record {i} of {total}")
            report(total, total + 2, "Converting to PDF…")
            pdf_dir = os.path.join(tmp, "pdf")
            pdfs = docx_to_pdf(parts, pdf_dir)
            report(total + 1, total + 2, "Merging PDFs…")
            from pypdf import PdfWriter
            writer = PdfWriter()
            for pdf in pdfs:
                writer.append(pdf)
            final = os.path.join(out_dir, f"{base_name}.pdf")
            with open(final, "wb") as fh:
                writer.write(fh)
            report(total + 2, total + 2, "Done")
            return [final]

        if mode == "single":                                  # combined Word file
            composer = None
            for i, (_, row) in enumerate(df.iterrows(), start=1):
                doc = render_docx(template_path, row, mappings)
                if composer is None:
                    master = doc
                    composer = Composer(master)
                else:
                    master.add_page_break()                 # new page between records
                    composer.append(doc)
                report(i, total + 1, f"Filling record {i} of {total}")
            final = os.path.join(out_dir, f"{base_name}.docx")
            composer.save(final)
            report(total + 1, total + 1, "Done")
            return [final]

        # ---------------- separate documents ----------------
        used, docx_files = set(), []
        for i, (_, row) in enumerate(df.iterrows(), start=1):
            raw = format_value(row.get(name_column)) if name_column else ""
            name = _safe_name(raw, f"{base_name}_{i:03d}")
            unique, n = name, 2
            while unique.lower() in used:
                unique, n = f"{name}_{n}", n + 1
            used.add(unique.lower())
            path = os.path.join(tmp if out_type == "pdf" else out_dir, unique + ".docx")
            render_docx(template_path, row, mappings).save(path)
            docx_files.append(path)
            report(i, total + 1, f"Filling record {i} of {total}")

        if out_type == "docx":
            report(total + 1, total + 1, "Done")
            return docx_files
        report(total, total + 1, "Converting to PDF…")
        pdfs = docx_to_pdf(docx_files, out_dir)
        report(total + 1, total + 1, "Done")
        return pdfs
