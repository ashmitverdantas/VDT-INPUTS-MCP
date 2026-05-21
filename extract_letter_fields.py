"""
tools/extract_letter_fields.py
──────────────────────────────
MCP Tool: extractLetterFields

Downloads a Verdantas branded letter template from SharePoint and extracts
its named input fields into structured JSON.

Supported fields
────────────────
client_name · company_name · address · email
subject_line · project_number · letter_recipient
cover_letter_body · name_surname · job_title · contact_information
"""

from __future__ import annotations

import logging
from datetime import datetime, timezone
from typing import Any

from sharepoint import download_file
from extractors import extract_verdantas_fields
from format_detection import detect_format

logger = logging.getLogger(__name__)

# Default SharePoint URL for the Verdantas controlled template
DEFAULT_TEMPLATE_URL = (
    "https://hullinc.sharepoint.com/:w:/r/sites/ProjectsWorkspace/"
    "Proposal%20Generation/Example%20RFPs%20%26%20Proposals/Template/"
    "Verdantas_Template_WithControls.docx"
    "?d=w745235e8df024f928da48f67e9b01703&csf=1&web=1&e=s74oJ1"
)

EXTRACT_LETTER_FIELDS_SCHEMA = {
    "name": "extractLetterFields",
    "description": (
        "Download a Verdantas letter template (.docx) from SharePoint and extract "
        "ALL named input fields as structured JSON.\n\n"
        "Letter header fields: letter_date, client_name (with designation), company_name, "
        "address (street / city-state-zip / phone), email.\n"
        "Subject & greeting: subject_line, project_number, letter_recipient.\n"
        "Body: cover_letter_body.\n"
        "Signature block: name_surname, job_title, contact_information.\n"
        "cc / attachments: cc_recipients (list), attachments_list, attachment_refs (list).\n"
        "Fly-page attachment sections: attachment_1_title, attachment_1_content, "
        "attachment_2_title, attachment_2_content, attachment_3_content through "
        "attachment_8_content (Management Plan, Team Qualifications, Schedule, "
        "Compliance Matrix, Budget Approach, Appendices).\n\n"
        "Works with both the tagged WithControls template and the plain branded template."
    ),
    "inputSchema": {
        "type": "object",
        "properties": {
            "documentUrl": {
                "type": "string",
                "description": (
                    "SharePoint URL of the .docx letter template. "
                    f"Defaults to the standard Verdantas template if omitted."
                ),
            },
        },
    },
}


async def handle_extract_letter_fields(args: dict) -> dict[str, Any]:
    url: str = args.get("documentUrl", "").strip() or DEFAULT_TEMPLATE_URL

    try:
        data   = await download_file(url)
        fmt    = detect_format(url, data)

        if fmt not in ("docx", "doc"):
            return {
                "schema_version": "1.0",
                "tool":           "extractLetterFields",
                "extracted_at":   datetime.now(timezone.utc).isoformat(),
                "url":            url,
                "error":          f"Expected a Word document (.docx) but detected format: '{fmt}'",
            }

        fields = extract_verdantas_fields(data)
        return {
            "schema_version": "1.0",
            "tool":           "extractLetterFields",
            "extracted_at":   datetime.now(timezone.utc).isoformat(),
            "url":            url,
            "format":         fmt,
            "file_size_bytes": len(data),
            "fields":         fields,
        }

    except Exception as exc:
        logger.error("extractLetterFields failed for %s: %s", url, exc, exc_info=True)
        return {
            "schema_version": "1.0",
            "tool":           "extractLetterFields",
            "extracted_at":   datetime.now(timezone.utc).isoformat(),
            "url":            url,
            "error":          str(exc),
        }
