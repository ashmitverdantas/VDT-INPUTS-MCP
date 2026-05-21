# Verdantas MCP Server — SharePoint Document Extractor

A **Model Context Protocol (MCP) server** that connects to SharePoint via Microsoft Graph,
extracts text from any document format, and surfaces Verdantas letter template fields as
structured JSON.  Compatible with Claude Desktop, Copilot Studio, LangChain, and any
MCP-capable AI client.

---

## Tools

| Tool | What it does |
|---|---|
| **`extractLetterFields`** ⭐ | Downloads a Verdantas `.docx` letter template and returns all input fields as JSON |
| **`analyzeDocuments`** | Bulk text extraction from 1–10 SharePoint files (concurrent) |
| **`listSharePointFiles`** | Lists files in a document library folder |
| **`getDocumentMetadata`** | Lightweight inspection: format, size, hash — no text extraction |
| **`listSupportedFormats`** | Enumerates all supported file formats |

---

## `extractLetterFields` — JSON output

```json
{
  "schema_version": "1.0",
  "tool": "extractLetterFields",
  "extracted_at": "2026-05-21T10:00:00Z",
  "url": "https://hullinc.sharepoint.com/...",
  "format": "docx",
  "file_size_bytes": 204800,
  "fields": {
    "client_name":         "Jane Smith, PE",
    "company_name":        "Acme Environmental Corp",
    "address":             "123 Main St\nSpringfield, IL 62701",
    "email":               "jane.smith@acme.com",
    "subject_line":        "Phase I Site Investigation",
    "project_number":      "2026-0042",
    "letter_recipient":    "Ms. Smith",
    "cover_letter_body":   "Thank you for the opportunity to submit...",
    "name_surname":        "John Doe",
    "job_title":           "Senior Environmental Engineer",
    "contact_information": "john.doe@verdantas.com"
  }
}
```

---

## Project structure

```
verdantas-mcp-server/
├── server.py                        ← Entry point (FastMCP, tool registration, routing)
├── requirements.txt
├── .env.example
├── .gitignore
│
├── auth/
│   └── sharepoint.py                ← OAuth2 token + Graph API download/listing
│
├── tools/
│   ├── extract_letter_fields.py     ← extractLetterFields
│   ├── analyze_documents.py         ← analyzeDocuments
│   ├── list_sharepoint_files.py     ← listSharePointFiles
│   └── get_document_metadata.py     ← getDocumentMetadata
│
├── processors/
│   └── extractors.py                ← Per-format extractors + Verdantas field parser
│
└── utils/
    └── format_detection.py          ← URL-extension + magic-byte format detection
```

---

## Quick start

### 1 · Install dependencies

```bash
pip install -r requirements.txt
```

### 2 · Configure credentials

```bash
cp .env.example .env
# Edit .env with your Azure AD details
```

**Azure AD app registration — required permissions (application, not delegated):**
- `Sites.Read.All`
- `Files.Read.All`
- Admin consent granted

### 3 · Run — stdio (local clients)

```bash
python server.py
```

### 4 · Run — SSE (remote / HTTP)

```bash
python server.py --transport sse --port 8080
```

Health probe: `GET http://localhost:8080/health`

---

## Client integration

### Claude Desktop

`claude_desktop_config.json`:
```json
{
  "mcpServers": {
    "verdantas": {
      "command": "python",
      "args": ["/path/to/verdantas-mcp-server/server.py"],
      "env": {
        "SHAREPOINT_TENANT_ID": "...",
        "SHAREPOINT_CLIENT_ID": "...",
        "SHAREPOINT_CLIENT_SECRET": "..."
      }
    }
  }
}
```

### Copilot Studio

1. Deploy with `--transport sse` to Azure App Service
2. **Topics → Actions → Add an action → Model Context Protocol**
3. Enter: `https://your-app.azurewebsites.net/sse`
4. All five tools appear automatically

### LangChain

```python
from langchain_mcp_adapters.client import MultiServerMCPClient

client = MultiServerMCPClient({
    "verdantas": {"url": "http://localhost:8080/sse", "transport": "sse"}
})
tools = await client.get_tools()
```

### Direct HTTP (SSE mode)

```bash
curl -X POST http://localhost:8080/messages \
  -H "Content-Type: application/json" \
  -d '{
    "jsonrpc": "2.0",
    "method": "tools/call",
    "params": {
      "name": "extractLetterFields",
      "arguments": {}
    }
  }'
```

---

## Supported file formats

| Format | Notes |
|---|---|
| PDF | Text-based via pypdf |
| DOCX | python-docx; altChunk (embedded HTML) fallback |
| DOC | antiword; raw latin-1 fallback |
| XLSX | openpyxl (install separately) |
| XLS | xlrd (install separately) |
| JPG / PNG / GIF / TIFF / BMP | OCR via pytesseract (install separately) |
| TXT | Auto-encoding detection |
| CSV | Returned as tab-separated rows |

---

## Azure deployment

```bash
# Create App Service (Python 3.11, Linux)
az webapp create --resource-group Verdantas-RG --plan Verdantas-Plan \
  --name verdantas-mcp --runtime "PYTHON:3.11"

# Set environment variables
az webapp config appsettings set --name verdantas-mcp \
  --resource-group Verdantas-RG --settings \
  SHAREPOINT_TENANT_ID="..." \
  SHAREPOINT_CLIENT_ID="..." \
  SHAREPOINT_CLIENT_SECRET="..."

# Startup command
az webapp config set --name verdantas-mcp --resource-group Verdantas-RG \
  --startup-file "python server.py --transport sse --port 8000"
```

---

## How `extractLetterFields` works

```
1. download_file(url)           auth/sharepoint.py  → Graph API → bytes
2. detect_format(url, data)     utils/format_detection.py → "docx"
3. extract_verdantas_fields()   processors/extractors.py
     ├── Pass 1: w:sdt content controls (Verdantas_Template_WithControls.docx)
     │           reads Word form field alias/tag → value
     └── Pass 2: paragraph heuristics (works on plain branded template too)
                 header block → client/company/address/email
                 "Subject Line" paragraph → subject_line / project_number
                 "Dear …" line → letter_recipient
                 body paragraphs → cover_letter_body
                 signature block (tab-separated) → name/title/contact
```

---

## Security notes

- Credentials are read from environment variables only — never hard-coded
- OAuth2 client-credentials flow — no user impersonation
- Files are processed in memory and never written to disk
- Error messages never expose credentials or internal stack traces
- All Graph API communication uses HTTPS/TLS
