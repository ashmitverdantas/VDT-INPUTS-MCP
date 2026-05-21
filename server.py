"""
server.py — Verdantas MCP Server
─────────────────────────────────
Entry point.  Registers all tools, configures transport, and starts the server.

Transports
──────────
  stdio   python server.py                        (Claude Desktop / local clients)
  SSE     python server.py --transport sse         (remote agents / HTTP)
  SSE     python server.py --transport sse --port 8080

Tools registered
────────────────
  extractLetterFields     Extract Verdantas letter template fields → JSON
  analyzeDocuments        Bulk text extraction from 1–10 SharePoint files
  listSharePointFiles     List files in a SharePoint document library
  getDocumentMetadata     Lightweight metadata inspection (no text extraction)
  listSupportedFormats    Enumerate supported file formats
"""

from __future__ import annotations

import argparse
import json
import logging
import os

import uvicorn
from dotenv import load_dotenv
from fastmcp import FastMCP
from starlette.requests import Request
from starlette.responses import JSONResponse

load_dotenv()

# ── Logging ────────────────────────────────────────────────────────────────────
logging.basicConfig(
    level=os.getenv("LOG_LEVEL", "INFO"),
    format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
)
logger = logging.getLogger("verdantas-mcp")

# ── Tool handlers (imported after logging is set up) ───────────────────────────
from extract_letter_fields  import handle_extract_letter_fields,  EXTRACT_LETTER_FIELDS_SCHEMA
from get_document_metadata  import handle_get_document_metadata,   GET_METADATA_SCHEMA

# ── FastMCP instance ───────────────────────────────────────────────────────────
mcp = FastMCP("verdantas-mcp-server")

# ── Tool: extractLetterFields ──────────────────────────────────────────────────

@mcp.tool()
async def extractLetterFields(documentUrl: str = "") -> dict:
    """
    Download a Verdantas letter template (.docx) from SharePoint and extract
    its named input fields as structured JSON.

    Fields returned: client_name, company_name, address, email, subject_line,
    project_number, letter_recipient, cover_letter_body, name_surname,
    job_title, contact_information.

    Args:
        documentUrl: SharePoint URL of the .docx template.
                     Defaults to the standard Verdantas WithControls template.
    """
    return await handle_extract_letter_fields({"documentUrl": documentUrl})




# ── Tool: getDocumentMetadata ──────────────────────────────────────────────────

@mcp.tool()
async def getDocumentMetadata(documentUrl: str) -> dict:
    """
    Fetch lightweight metadata for a SharePoint document: format, size, SHA-256 hash,
    and whether text extraction is supported.  Does NOT return document text.

    Args:
        documentUrl: SharePoint URL of the document to inspect.
    """
    return await handle_get_document_metadata({"documentUrl": documentUrl})


# ── Tool: listSupportedFormats ─────────────────────────────────────────────────

@mcp.tool()
async def listSupportedFormats() -> list:
    """List all file formats supported for text extraction."""
    return [
        {"extension": ".pdf",  "description": "PDF documents (text-based)"},
        {"extension": ".docx", "description": "Microsoft Word (.docx)"},
        {"extension": ".doc",  "description": "Legacy Word (.doc) — requires antiword"},
        {"extension": ".xlsx", "description": "Excel workbook (.xlsx)"},
        {"extension": ".xls",  "description": "Legacy Excel (.xls)"},
        {"extension": ".jpg",  "description": "JPEG image — OCR (requires pytesseract)"},
        {"extension": ".png",  "description": "PNG image  — OCR (requires pytesseract)"},
        {"extension": ".gif",  "description": "GIF image  — OCR (requires pytesseract)"},
        {"extension": ".tiff", "description": "TIFF image — OCR (requires pytesseract)"},
        {"extension": ".txt",  "description": "Plain text"},
        {"extension": ".csv",  "description": "CSV (returned as tab-separated rows)"},
    ]


# ── Health check endpoint ──────────────────────────────────────────────────────

@mcp.custom_route("/health", methods=["GET"])
async def health_check(request: Request) -> JSONResponse:
    """Liveness probe — returns 200 if the server is running."""
    return JSONResponse({
        "status":  "healthy",
        "service": "verdantas-mcp-server",
        "tools": [
            "extractLetterFields",
            "analyzeDocuments",
            "listSharePointFiles",
            "getDocumentMetadata",
            "listSupportedFormats",
        ],
        "env_check": {
            "tenant_id_set":     bool(os.getenv("SHAREPOINT_TENANT_ID")),
            "client_id_set":     bool(os.getenv("SHAREPOINT_CLIENT_ID")),
            "client_secret_set": bool(os.getenv("SHAREPOINT_CLIENT_SECRET")),
        },
    })


# ── ASGI app (SSE transport) ───────────────────────────────────────────────────
# IMPORTANT: must be created AFTER all @mcp.tool() and @mcp.custom_route() decorators
app = mcp.http_app()


# ── stdio transport ────────────────────────────────────────────────────────────

async def run_stdio() -> None:
    """Run the server over stdio for local MCP clients (Claude Desktop, etc.)."""
    import asyncio
    from mcp.server.stdio import stdio_server

    # FastMCP exposes the underlying mcp.server.Server as mcp._mcp_server
    server = mcp._mcp_server
    async with stdio_server() as (read_stream, write_stream):
        logger.info("Verdantas MCP Server running on stdio")
        await server.run(read_stream, write_stream, server.create_initialization_options())


# ── CLI ────────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    import asyncio

    parser = argparse.ArgumentParser(description="Verdantas MCP Server")
    parser.add_argument(
        "--transport",
        choices=["stdio", "sse"],
        default="stdio",
        help="Transport mode (default: stdio)",
    )
    parser.add_argument("--host", default="0.0.0.0", help="SSE bind host (default 0.0.0.0)")
    parser.add_argument(
        "--port",
        type=int,
        default=int(os.getenv("WEBSITES_PORT", os.getenv("PORT", "8000"))),
        help="SSE port (default 8000 or $PORT)",
    )
    args = parser.parse_args()

    if args.transport == "sse":
        logger.info("Verdantas MCP Server — SSE at http://%s:%s/sse", args.host, args.port)
        uvicorn.run(app, host=args.host, port=args.port, log_level="info")
    else:
        asyncio.run(run_stdio())
