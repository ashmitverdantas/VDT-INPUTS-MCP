"""
processors/extractors.py
────────────────────────
Per-format text extractors.  Each function accepts raw bytes and returns a
plain-text string.  The public entry point is extract_text_from_bytes().
"""

from __future__ import annotations

import io
import logging
import re
import zipfile
from typing import Callable

logger = logging.getLogger(__name__)


# ── PDF ────────────────────────────────────────────────────────────────────────

def extract_pdf(data: bytes) -> str:
    """Extract text from a PDF using pypdf (fast, no external dependency)."""
    from pypdf import PdfReader

    reader = PdfReader(io.BytesIO(data))
    pages  = []
    for i, page in enumerate(reader.pages, 1):
        text = page.extract_text() or ""
        pages.append(f"--- Page {i} ---\n{text.strip()}")
    return "\n\n".join(pages)


# ── DOCX ───────────────────────────────────────────────────────────────────────

def extract_docx(data: bytes) -> str:
    """
    Extract text from a .docx file.

    Strategy:
    1. python-docx paragraphs + tables
    2. If empty, scan for altChunk (embedded HTML/XHTML) in the ZIP
    """
    from docx import Document

    doc   = Document(io.BytesIO(data))
    parts: list[str] = []

    for para in doc.paragraphs:
        if para.text.strip():
            parts.append(para.text.strip())

    for i, table in enumerate(doc.tables, 1):
        parts.append(f"[Table {i}]")
        for row in table.rows:
            parts.append("\t".join(cell.text.strip() for cell in row.cells))

    if not parts:
        # altChunk fallback — some generated .docx files embed HTML
        logger.info("No standard DOCX content found, checking altChunk…")
        with zipfile.ZipFile(io.BytesIO(data)) as zf:
            for name in zf.namelist():
                if "afchunk" in name.lower() or "altchunk" in name.lower():
                    try:
                        html = zf.read(name).decode("utf-8", errors="ignore")
                        text = re.sub(r"<[^>]+>", "", html)
                        text = re.sub(r"\s+", " ", text).strip()
                        if text:
                            parts.append(text)
                    except Exception as exc:
                        logger.warning("altChunk extraction failed (%s): %s", name, exc)

    return "\n".join(parts)


# ── DOC (legacy) ───────────────────────────────────────────────────────────────

def extract_doc(data: bytes) -> str:
    """Try antiword; fall back to latin-1 printable-character extraction."""
    import subprocess
    import tempfile
    import os

    with tempfile.NamedTemporaryFile(suffix=".doc", delete=False) as tmp:
        tmp.write(data)
        tmp_path = tmp.name

    try:
        result = subprocess.run(
            ["antiword", tmp_path],
            capture_output=True, text=True, timeout=30, check=False,
        )
        if result.returncode == 0:
            return result.stdout
        logger.warning("antiword returned %s — using raw fallback", result.returncode)
    except FileNotFoundError:
        logger.warning("antiword not installed — using raw fallback")
    finally:
        os.unlink(tmp_path)

    text      = data.decode("latin-1", errors="ignore")
    printable = "".join(c if c.isprintable() or c in "\n\r\t" else " " for c in text)
    return " ".join(printable.split())


# ── XLSX ───────────────────────────────────────────────────────────────────────

def extract_xlsx(data: bytes) -> str:
    """Extract text from all sheets of an .xlsx workbook."""
    import openpyxl

    wb     = openpyxl.load_workbook(io.BytesIO(data), data_only=True, read_only=True)
    sheets = []
    for sheet_name in wb.sheetnames:
        ws   = wb[sheet_name]
        rows = []
        for row in ws.iter_rows(values_only=True):
            if any(v is not None for v in row):
                rows.append("\t".join("" if v is None else str(v) for v in row))
        if rows:
            sheets.append(f"=== Sheet: {sheet_name} ===\n" + "\n".join(rows))
    wb.close()
    return "\n\n".join(sheets)


# ── XLS (legacy) ───────────────────────────────────────────────────────────────

def extract_xls(data: bytes) -> str:
    """Extract text from a legacy .xls workbook."""
    import xlrd

    wb     = xlrd.open_workbook(file_contents=data)
    sheets = []
    for name in wb.sheet_names():
        ws   = wb.sheet_by_name(name)
        rows = [
            "\t".join(str(cell.value) for cell in ws.row(rx))
            for rx in range(ws.nrows)
        ]
        if rows:
            sheets.append(f"=== Sheet: {name} ===\n" + "\n".join(rows))
    return "\n\n".join(sheets)


# ── Images (OCR) ───────────────────────────────────────────────────────────────

def extract_image(data: bytes) -> str:
    """Run Tesseract OCR on an image file."""
    try:
        import pytesseract
        from PIL import Image

        img  = Image.open(io.BytesIO(data))
        text = pytesseract.image_to_string(img).strip()
        return text or "[No readable text detected in image]"
    except ImportError:
        return "[OCR unavailable: install pytesseract + Tesseract-OCR]"
    except Exception as exc:
        return f"[OCR failed: {exc}]"


# ── Plain text ─────────────────────────────────────────────────────────────────

def extract_text(data: bytes) -> str:
    """Decode plain-text bytes, auto-detecting encoding when chardet is available."""
    try:
        import chardet
        enc = (chardet.detect(data).get("encoding") or "utf-8")
    except ImportError:
        enc = "utf-8"

    try:
        return data.decode(enc)
    except (UnicodeDecodeError, LookupError):
        return data.decode("utf-8", errors="replace")


# ── CSV ────────────────────────────────────────────────────────────────────────

def extract_csv(data: bytes) -> str:
    """Parse a CSV and return rows as tab-separated lines."""
    import csv

    text   = extract_text(data)
    reader = csv.reader(io.StringIO(text))
    return "\n".join("\t".join(row) for row in reader)


# ── Verdantas letter fields ────────────────────────────────────────────────────

def extract_verdantas_fields(data: bytes) -> dict:
    """
    Extract the Verdantas branded letter template fields into a JSON-ready dict.

    Field map (matches Verdantas_Template_WithControls.docx exactly)
    ────────────────────────────────────────────────────────────────
    Content-control tags  →  output key
    ─────────────────────────────────────────────────────────────────────────────
    ClientName            → client_name          "{Client Name}. {Designation}"
    ClientCompany         → company_name         "{Company Name}"
    ClientAddress         → address              multi-line: street / city-state-zip / phone
    (bare hyperlink para) → email                "{name@email.com}"
    SubjectLine           → subject_line         "{Subject Line}, {Project Number}"
                         → project_number        parsed from SubjectLine value
    Salutation            → letter_recipient     "Dear {Letter Recipient}:"
    CoverLetterBody       → cover_letter_body    multi-paragraph body text
    SignatoryNames        → name_surname         "{Name Surname}"
    SignatoryTitles       → job_title            "{Job Title}"
    SignatoryContacts     → contact_information  "{Contact Information}"
    (letter date control) → letter_date          date picker (first sdt)

    Attachment fields (proposal fly-pages)
    ───────────────────────────────────────
    Attachment1Title      → attachment_1_title
    Attachment1Content    → attachment_1_content
    Attachment2Title      → attachment_2_title
    Attachment2Content    → attachment_2_content
    Section3Content       → attachment_3_content   (Management Plan)
    Section4Content       → attachment_4_content   (Team Qualifications)
    Section5Content       → attachment_5_content   (Schedule)
    Section6Content       → attachment_6_content   (Compliance Matrix)
    Section7Content       → attachment_7_content   (Budget Approach)
    Section8Content       → attachment_8_content   (Appendices)

    cc block (bare paragraphs, not content controls)
    ──────────────────────────────────────────────────
    cc_recipients         → list of "{Name Surname}, {email}" strings
    attachments_list      → "{Attachments}" label text
    attachment_refs       → list of "{Attachment N: Title}" reference lines

    Strategy
    ────────
    Pass 1 — w:sdt content controls:  precise tag-to-key mapping, preserves
             multi-paragraph blocks (address, body, contacts).
    Pass 2 — bare paragraph heuristics: captures email hyperlink, letter date,
             subject-line project number split, cc block, and attachment refs
             that live outside content controls in the XML.
    """
    from docx import Document
    from docx.oxml.ns import qn

    doc = Document(io.BytesIO(data))

    FIELDS: dict = {
        # ── Letter header ──────────────────────────────────────────────────────
        "letter_date":          None,
        "client_name":          None,   # includes designation suffix
        "company_name":         None,
        "address":              None,   # street + city/state/zip + phone (3 lines)
        "email":                None,
        # ── Subject & greeting ─────────────────────────────────────────────────
        "subject_line":         None,
        "project_number":       None,   # parsed from subject line value
        "letter_recipient":     None,   # text after "Dear " and before ":"
        # ── Body ──────────────────────────────────────────────────────────────
        "cover_letter_body":    None,
        # ── Signature block ───────────────────────────────────────────────────
        "name_surname":         None,
        "job_title":            None,
        "contact_information":  None,
        # ── cc / attachments block ────────────────────────────────────────────
        "cc_recipients":        [],
        "attachments_list":     None,
        "attachment_refs":      [],
        # ── Fly-page attachment sections ──────────────────────────────────────
        "attachment_1_title":   None,
        "attachment_1_content": None,
        "attachment_2_title":   None,
        "attachment_2_content": None,
        "attachment_3_content": None,
        "attachment_4_content": None,
        "attachment_5_content": None,
        "attachment_6_content": None,
        "attachment_7_content": None,
        "attachment_8_content": None,
    }

    # ── Tag → field key (matches w:alias / w:tag in the template XML) ──────────
    TAG_MAP: dict[str, str] = {
        # letter header
        "ClientName":         "client_name",
        "ClientCompany":      "company_name",
        "ClientAddress":      "address",
        # subject & greeting
        "SubjectLine":        "subject_line",
        "Salutation":         "letter_recipient",
        # body
        "CoverLetterBody":    "cover_letter_body",
        # signature
        "SignatoryNames":     "name_surname",
        "SignatoryTitles":    "job_title",
        "SignatoryContacts":  "contact_information",
        # fly-page attachments
        "Attachment1Title":   "attachment_1_title",
        "Attachment1Content": "attachment_1_content",
        "Attachment2Title":   "attachment_2_title",
        "Attachment2Content": "attachment_2_content",
        "Section3Content":    "attachment_3_content",
        "Section4Content":    "attachment_4_content",
        "Section5Content":    "attachment_5_content",
        "Section6Content":    "attachment_6_content",
        "Section7Content":    "attachment_7_content",
        "Section8Content":    "attachment_8_content",
    }

    def _sdt_text(sdt_el) -> str:
        """Collect all w:t text from a w:sdtContent, preserving paragraph breaks."""
        content = sdt_el.find(qn("w:sdtContent"))
        if content is None:
            return ""
        paragraphs = content.findall(f".//{qn('w:p')}")
        if paragraphs:
            lines = []
            for p in paragraphs:
                line = "".join(t.text for t in p.iter(qn("w:t")) if t.text).strip()
                if line:
                    lines.append(line)
            return "\n".join(lines)
        # Inline sdt (no w:p children) — concatenate w:t directly
        return "".join(t.text for t in content.iter(qn("w:t")) if t.text).strip()

    # ── Pass 1: w:sdt content controls ────────────────────────────────────────
    first_sdt = True
    for sdt in doc.element.body.iter(qn("w:sdt")):
        pr    = sdt.find(qn("w:sdtPr")) or _empty()
        alias = (pr.find(qn("w:alias")) or _empty()).get(qn("w:val"), "")
        tag   = (pr.find(qn("w:tag"))   or _empty()).get(qn("w:val"), "")

        # The very first sdt (no alias/tag) is the date picker
        if first_sdt and not alias and not tag:
            first_sdt = False
            text = _sdt_text(sdt)
            if text and FIELDS["letter_date"] is None:
                FIELDS["letter_date"] = text
            continue
        first_sdt = False

        key = TAG_MAP.get(alias) or TAG_MAP.get(tag)
        if not key:
            continue

        text = _sdt_text(sdt)
        if not text:
            continue

        if key == "letter_recipient":
            # Strip "Dear " prefix and trailing ":"
            m = re.match(r"Dear\s+(.+?)\s*:?\s*$", text, re.I)
            FIELDS[key] = m.group(1).strip() if m else text

        elif key == "subject_line":
            # Template value: "{Subject Line}, {Project Number}"
            # Split on the comma to separate subject from project number
            m = re.match(r"(.+?),\s*(.+)$", text)
            if m:
                FIELDS["subject_line"]  = m.group(1).strip()
                FIELDS["project_number"] = m.group(2).strip()
            else:
                FIELDS["subject_line"] = text

        elif FIELDS.get(key) is None or FIELDS[key] == []:
            FIELDS[key] = text

    # ── Pass 2: bare paragraph heuristics ─────────────────────────────────────
    all_paras = doc.paragraphs
    stripped  = [p.text.strip() for p in all_paras]

    # Email — lives in a bare hyperlink paragraph just before the confidentiality line
    # Template: {name@email.com}  (entire para is a hyperlink)
    conf_idx = next(
        (i for i, p in enumerate(stripped) if "Privileged and Confidential" in p), None
    )
    if FIELDS["email"] is None and conf_idx:
        # Scan backwards from confidentiality notice looking for an email address
        for p in reversed(stripped[:conf_idx]):
            m = re.search(r"[\w.+\-]+@[\w.\-]+\.\w+", p)
            if m:
                FIELDS["email"] = m.group(0)
                break

    # Project number fallback — try to split from subject_line value if not yet set
    if FIELDS["project_number"] is None and FIELDS["subject_line"]:
        m = re.search(
            r",\s*(?:Project\s*(?:Number|#|No\.?)?\s*:?\s*)?(.+)$",
            FIELDS["subject_line"], re.I,
        )
        if m:
            FIELDS["project_number"] = m.group(1).strip()
            FIELDS["subject_line"]   = FIELDS["subject_line"][:FIELDS["subject_line"].rfind(",")].strip()

    # cc block — bare paragraphs in the LetterheadSignatureDetails / Carboncopyforsignature
    # section after the signature.  Format: "{Name Surname}, {email}"
    cc_started = False
    for p in stripped:
        if re.match(r"cc\s*:", p, re.I):
            cc_started = True
            continue
        if cc_started:
            if re.match(r"\{Attachments\}", p, re.I) or p.lower().startswith("{attachment"):
                break
            if p and not re.match(r"WARNING:|DO NOT DELETE", p, re.I):
                FIELDS["cc_recipients"].append(p)

    # Attachments label and numbered refs (bare paragraphs, not content controls)
    att_ref_re = re.compile(r"\{Attachment\s*\d+\s*:", re.I)
    for p in stripped:
        if re.match(r"\{Attachments\}", p, re.I):
            FIELDS["attachments_list"] = p
        elif att_ref_re.match(p):
            FIELDS["attachment_refs"].append(p)

    return FIELDS


class _empty:
    """Null-object to avoid repeated None checks on XML elements."""
    def get(self, *_): return ""
    def find(self, *_): return None
    def iter(self, *_): return iter([])


# ── Router ─────────────────────────────────────────────────────────────────────

_ROUTER: dict[str, Callable[[bytes], str]] = {
    "pdf":  extract_pdf,
    "docx": extract_docx,
    "doc":  extract_doc,
    "xlsx": extract_xlsx,
    "xls":  extract_xls,
    "jpg":  extract_image,
    "png":  extract_image,
    "gif":  extract_image,
    "tiff": extract_image,
    "bmp":  extract_image,
    "txt":  extract_text,
    "csv":  extract_csv,
}


def extract_text_from_bytes(fmt: str, data: bytes) -> str:
    """
    Dispatch to the correct extractor by format string.
    Returns extracted text or a bracketed error message.
    """
    fn = _ROUTER.get(fmt)
    if fn is None:
        return f"[Unsupported format: {fmt}]"
    try:
        return fn(data)
    except Exception as exc:
        logger.error("Extraction failed for format '%s': %s", fmt, exc, exc_info=True)
        return f"[Extraction error ({fmt}): {exc}]"
