"""
fill_letter_template.py
────────────────────────
MCP Tool: fillLetterTemplate

Downloads the Verdantas letter template (.docx) from SharePoint,
replaces all placeholder fields with supplied values, and returns
the filled document as base64-encoded bytes ready for upload/download.

Field → sdt tag mapping (from Verdantas_Template_WithControls.docx)
────────────────────────────────────────────────────────────────────
Input key            sdt alias/tag        Placeholder in template
───────────────────  ───────────────────  ───────────────────────────────────
letter_date          (date picker sdt)    "Click or tap to enter a date."
client_name          ClientName           {Client Name}. {Designation}  ← single field replaces whole run
company_name         ClientCompany        {Company Name}
address              ClientAddress        {Street Name\nCity, ST Zip Code\n000.000.0000}
email                (bare hyperlink §)   {name@email.com}
subject_line         SubjectLine          {Subject Line}, {Project Number}
project_number       SubjectLine          parsed from subject_line sdt
letter_recipient     Salutation           Dear {Letter Recipient}:
cover_letter_body    CoverLetterBody      (boilerplate body text)
name_surname         SignatoryNames       {Name Surname}
job_title            SignatoryTitles      {Job Title}
contact_information  SignatoryContacts    {Contact Information}
attachment_1_title   Attachment1Title     Attachment 1: {Attachment 1 Title}
attachment_1_content Attachment1Content   (empty)
attachment_2_title   Attachment2Title     Attachment 2: {Attachment 2 Title}
attachment_2_content Attachment2Content   (empty)
attachment_3_content Section3Content      {Attachment 3: Management Plan Content}
attachment_4_content Section4Content      {Attachment 4: Team Qualifications Content}
attachment_5_content Section5Content      {Attachment 5: Schedule Content}
attachment_6_content Section6Content      {Attachment 6: Compliance Matrix Content}
attachment_7_content Section7Content      {Attachment 7: Budget Approach Content}
attachment_8_content Section8Content      {Attachment 8: Appendices Content}
"""

from __future__ import annotations

import base64
import io
import logging
import re
from copy import deepcopy
from datetime import datetime, timezone
from typing import Any

from sharepoint import download_file
from format_detection import detect_format

logger = logging.getLogger(__name__)

DEFAULT_TEMPLATE_URL = (
    "https://hullinc.sharepoint.com/:w:/r/sites/ProjectsWorkspace/"
    "Proposal%20Generation/Example%20RFPs%20%26%20Proposals/Template/"
    "Verdantas_Template_WithControls.docx"
    "?d=w745235e8df024f928da48f67e9b01703&csf=1&web=1&e=s74oJ1"
)

FILL_LETTER_TEMPLATE_SCHEMA = {
    "name": "fillLetterTemplate",
    "description": (
        "Download the Verdantas letter template (.docx) from SharePoint, "
        "replace all placeholder fields with the supplied values, and return "
        "the completed document as a base64-encoded .docx.\n\n"
        "Supply only the fields you want to fill — any omitted field is left "
        "as its original placeholder text."
    ),
    "inputSchema": {
        "type": "object",
        "properties": {
            "documentUrl": {
                "type": "string",
                "description": "SharePoint URL of the template. Defaults to the standard Verdantas template.",
            },
            "fields": {
                "type": "object",
                "description": "Key/value pairs of fields to fill.",
                "properties": {
                    "letter_date":          {"type": "string", "description": "e.g. 'May 25, 2026'"},
                    "client_name":          {"type": "string", "description": "Full name and designation, e.g. 'Jane Smith, PE'"},
                    "company_name":         {"type": "string"},
                    "address":              {"type": "string", "description": "Street, city/state/zip, and phone on separate lines"},
                    "email":                {"type": "string"},
                    "subject_line":         {"type": "string"},
                    "project_number":       {"type": "string"},
                    "letter_recipient":     {"type": "string", "description": "Name after 'Dear', e.g. 'Ms. Smith'"},
                    "cover_letter_body":    {"type": "string", "description": "Full body text; use \\n\\n for paragraph breaks"},
                    "name_surname":         {"type": "string"},
                    "job_title":            {"type": "string"},
                    "contact_information":  {"type": "string"},
                    "attachment_1_title":   {"type": "string"},
                    "attachment_1_content": {"type": "string"},
                    "attachment_2_title":   {"type": "string"},
                    "attachment_2_content": {"type": "string"},
                    "attachment_3_content": {"type": "string"},
                    "attachment_4_content": {"type": "string"},
                    "attachment_5_content": {"type": "string"},
                    "attachment_6_content": {"type": "string"},
                    "attachment_7_content": {"type": "string"},
                    "attachment_8_content": {"type": "string"},
                },
            },
        },
    },
}


# ── sdt tag → fill function ────────────────────────────────────────────────────

def _set_sdt_text(sdt_el, text: str, ns: str) -> None:
    """
    Replace all w:t content inside a w:sdtContent with a single plain-text value.
    Clears existing runs, inserts one clean run with the new text.
    Preserves the first w:p and its w:pPr (paragraph style).
    """
    from lxml import etree
    W = lambda tag: f"{{{ns}}}{tag}"

    content = sdt_el.find(W("sdtContent"))
    if content is None:
        return

    # Find or create the first paragraph
    first_p = content.find(W("p"))
    if first_p is None:
        first_p = etree.SubElement(content, W("p"))

    # Preserve pPr, drop all runs
    pPr = first_p.find(W("pPr"))
    for child in list(first_p):
        if child.tag != W("pPr"):
            first_p.remove(child)

    # Remove extra paragraphs
    for extra_p in list(content)[1:]:
        content.remove(extra_p)

    # For multi-line values, create one paragraph per line
    lines = text.split("\n")
    for i, line in enumerate(lines):
        if i == 0:
            p = first_p
        else:
            p = etree.SubElement(content, W("p"))
            if pPr is not None:
                p.insert(0, deepcopy(pPr))

        r = etree.SubElement(p, W("r"))
        t = etree.SubElement(r, W("t"))
        t.text = line
        if line != line.strip():
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")

    # Remove showingPlcHdr so Word stops treating it as placeholder
    pr = sdt_el.find(W("sdtPr"))
    if pr is not None:
        ph = pr.find(W("showingPlcHdr"))
        if ph is not None:
            pr.remove(ph)


def _set_date_sdt(sdt_el, date_str: str, ns: str) -> None:
    """Fill the date-picker sdt (the first sdt, which has no alias/tag)."""
    from lxml import etree
    W = lambda tag: f"{{{ns}}}{tag}"

    content = sdt_el.find(W("sdtContent"))
    if content is None:
        return
    for t in content.iter(W("t")):
        t.text = date_str
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")

    pr = sdt_el.find(W("sdtPr"))
    if pr is not None:
        ph = pr.find(W("showingPlcHdr"))
        if ph is not None:
            pr.remove(ph)


def _fill_email_paragraph(body, email: str, ns: str) -> None:
    """
    The email address lives in a bare paragraph (a hyperlink run) outside any sdt,
    just before the "Privileged and Confidential" paragraph.
    Replace the text of that hyperlink run with the supplied email.
    """
    W = lambda tag: f"{{{ns}}}{tag}"
    conf_seen = False
    paragraphs = list(body.iter(W("p")))
    # Locate the confidentiality paragraph index
    conf_idx = None
    for i, p in enumerate(paragraphs):
        text = "".join(t.text for t in p.iter(W("t")) if t.text)
        if "Privileged and Confidential" in text:
            conf_idx = i
            break

    if conf_idx is None:
        return

    # Scan backwards for a paragraph containing an email-like pattern or hyperlink
    for p in reversed(paragraphs[:conf_idx]):
        texts = [t for t in p.iter(W("t")) if t.text]
        combined = "".join(t.text for t in texts)
        if "@" in combined or "email" in combined.lower() or "name@" in combined.lower():
            for t in texts:
                t.text = email
                if email != email.strip():
                    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            # Only replace the first matching paragraph
            break


# ── Main handler ───────────────────────────────────────────────────────────────

async def handle_fill_letter_template(args: dict) -> dict[str, Any]:
    from lxml import etree
    import zipfile

    url: str    = args.get("documentUrl", "").strip() or DEFAULT_TEMPLATE_URL
    fields: dict = args.get("fields", {})

    if not fields:
        return {
            "schema_version": "1.0",
            "tool":           "fillLetterTemplate",
            "filled_at":      datetime.now(timezone.utc).isoformat(),
            "url":            url,
            "error":          "No fields provided. Supply at least one field to fill.",
        }

    try:
        data = await download_file(url)
        fmt  = detect_format(url, data)
        if fmt not in ("docx", "doc"):
            return {
                "schema_version": "1.0",
                "tool":           "fillLetterTemplate",
                "filled_at":      datetime.now(timezone.utc).isoformat(),
                "url":            url,
                "error":          f"Expected .docx but detected '{fmt}'",
            }

        NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        W  = lambda tag: f"{{{NS}}}{tag}"

        # ── Read and parse document.xml from the zip ───────────────────────────
        buf = io.BytesIO(data)
        with zipfile.ZipFile(buf, "r") as zin:
            names      = zin.namelist()
            doc_xml    = zin.read("word/document.xml")
            other_files = {n: zin.read(n) for n in names if n != "word/document.xml"}

        tree = etree.fromstring(doc_xml)
        body = tree.find(W("body"))

        # ── sdt alias/tag → field key map ──────────────────────────────────────
        SDT_TAG_MAP: dict[str, str] = {
            "ClientName":         "client_name",
            "ClientCompany":      "company_name",
            "ClientAddress":      "address",
            "SubjectLine":        "_subject_combined",  # handled specially
            "Salutation":         "_salutation",         # handled specially
            "CoverLetterBody":    "cover_letter_body",
            "SignatoryNames":     "name_surname",
            "SignatoryTitles":    "job_title",
            "SignatoryContacts":  "contact_information",
            "Attachment1Title":   "_attachment_1_title_combined",
            "Attachment1Content": "attachment_1_content",
            "Attachment2Title":   "_attachment_2_title_combined",
            "Attachment2Content": "attachment_2_content",
            "Section3Content":    "attachment_3_content",
            "Section4Content":    "attachment_4_content",
            "Section5Content":    "attachment_5_content",
            "Section6Content":    "attachment_6_content",
            "Section7Content":    "attachment_7_content",
            "Section8Content":    "attachment_8_content",
        }

        first_sdt = True
        filled    = []

        for sdt in body.iter(W("sdt")):
            pr    = sdt.find(W("sdtPr"))
            alias = ""
            tag   = ""
            if pr is not None:
                a = pr.find(W("alias"))
                t = pr.find(W("tag"))
                alias = a.get(W("val"), "") if a is not None else ""
                tag   = t.get(W("val"), "") if t is not None else ""

            # ── Date picker (first sdt, no alias/tag) ──────────────────────────
            if first_sdt and not alias and not tag:
                first_sdt = False
                if "letter_date" in fields and fields["letter_date"]:
                    _set_date_sdt(sdt, fields["letter_date"], NS)
                    filled.append("letter_date")
                continue
            first_sdt = False

            mapped = SDT_TAG_MAP.get(alias) or SDT_TAG_MAP.get(tag)
            if not mapped:
                continue

            # ── Subject line: combine subject + project number ─────────────────
            if mapped == "_subject_combined":
                subject = fields.get("subject_line", "")
                proj    = fields.get("project_number", "")
                if subject or proj:
                    parts = [p for p in [subject, proj] if p]
                    _set_sdt_text(sdt, ", ".join(parts), NS)
                    filled.extend(k for k in ["subject_line", "project_number"] if fields.get(k))
                continue

            # ── Salutation: wrap in "Dear ... :" ──────────────────────────────
            if mapped == "_salutation":
                recipient = fields.get("letter_recipient", "")
                if recipient:
                    _set_sdt_text(sdt, f"Dear {recipient}:", NS)
                    filled.append("letter_recipient")
                continue

            # ── Attachment title sdts: prefix "Attachment N: " ────────────────
            if mapped in ("_attachment_1_title_combined", "_attachment_2_title_combined"):
                n       = "1" if "1" in mapped else "2"
                key     = f"attachment_{n}_title"
                val     = fields.get(key, "")
                if val:
                    _set_sdt_text(sdt, f"Attachment {n}:\n{val}", NS)
                    filled.append(key)
                continue

            # ── Generic sdt fill ───────────────────────────────────────────────
            val = fields.get(mapped, "")
            if val:
                _set_sdt_text(sdt, val, NS)
                filled.append(mapped)

        # ── Email (bare hyperlink paragraph outside sdt) ───────────────────────
        if fields.get("email"):
            _fill_email_paragraph(body, fields["email"], NS)
            filled.append("email")

        # ── Serialise back to zip ──────────────────────────────────────────────
        new_doc_xml = etree.tostring(tree, xml_declaration=True, encoding="UTF-8", standalone=True)

        out_buf = io.BytesIO()
        with zipfile.ZipFile(buf, "r") as zin, zipfile.ZipFile(out_buf, "w", zipfile.ZIP_DEFLATED) as zout:
            for name in zin.namelist():
                if name == "word/document.xml":
                    zout.writestr(name, new_doc_xml)
                else:
                    zout.writestr(name, zin.read(name))

        filled_bytes  = out_buf.getvalue()
        filled_b64    = base64.b64encode(filled_bytes).decode()

        return {
            "schema_version":    "1.0",
            "tool":              "fillLetterTemplate",
            "filled_at":         datetime.now(timezone.utc).isoformat(),
            "url":               url,
            "format":            "docx",
            "file_size_bytes":   len(filled_bytes),
            "fields_filled":     filled,
            "fields_requested":  list(fields.keys()),
            "document_base64":   filled_b64,
        }

    except Exception as exc:
        logger.error("fillLetterTemplate failed for %s: %s", url, exc, exc_info=True)
        return {
            "schema_version": "1.0",
            "tool":           "fillLetterTemplate",
            "filled_at":      datetime.now(timezone.utc).isoformat(),
            "url":            url,
            "error":          str(exc),
        }
