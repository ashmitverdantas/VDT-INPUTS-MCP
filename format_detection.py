"""
utils/format_detection.py
─────────────────────────
Detect file format from a URL (extension) or raw bytes (magic bytes).
"""

import io
import os
from urllib.parse import unquote, urlparse

# ── Magic-byte signatures ──────────────────────────────────────────────────────
_MAGIC: list[tuple[bytes, str]] = [
    (b"%PDF",             "pdf"),
    (b"PK\x03\x04",      "zip_office"),   # .docx / .xlsx — need ZIP inspection
    (b"\xd0\xcf\x11\xe0","ole_office"),   # .doc / .xls   — need OLE inspection
    (b"\xff\xd8\xff",    "jpg"),
    (b"\x89PNG\r\n\x1a\n","png"),
    (b"GIF87a",          "gif"),
    (b"GIF89a",          "gif"),
    (b"BM",              "bmp"),
    (b"II\x2a\x00",     "tiff"),
    (b"MM\x00\x2a",     "tiff"),
]

# ── Extension → format map ─────────────────────────────────────────────────────
_EXT_MAP: dict[str, str] = {
    ".pdf":  "pdf",
    ".docx": "docx",
    ".doc":  "doc",
    ".xlsx": "xlsx",
    ".xls":  "xls",
    ".jpg":  "jpg",
    ".jpeg": "jpg",
    ".png":  "png",
    ".gif":  "gif",
    ".bmp":  "bmp",
    ".tiff": "tiff",
    ".tif":  "tiff",
    ".txt":  "txt",
    ".log":  "txt",
    ".csv":  "csv",
}

SUPPORTED_FORMATS: set[str] = set(_EXT_MAP.values())


def detect_format_from_url(url: str) -> str:
    """Return a format string based on the file extension in the URL, or 'unknown'."""
    path = unquote(urlparse(url).path)
    _, ext = os.path.splitext(path)
    return _EXT_MAP.get(ext.lower(), "unknown")


def detect_format_from_bytes(data: bytes) -> str:
    """Return a format string based on magic bytes, or 'unknown'."""
    for magic, fmt in _MAGIC:
        if data[: len(magic)] == magic:
            if fmt == "zip_office":
                return _inspect_zip_office(data)
            if fmt == "ole_office":
                return _inspect_ole_office(data)
            return fmt

    # Heuristic: looks like plain text?
    try:
        sample = data[:512].decode("utf-8", errors="strict")
        if "\n" in sample or sample.isprintable():
            return "txt"
    except UnicodeDecodeError:
        pass

    return "unknown"


def _inspect_zip_office(data: bytes) -> str:
    """Peek inside a ZIP to distinguish .docx from .xlsx."""
    try:
        import zipfile

        with zipfile.ZipFile(io.BytesIO(data)) as zf:
            names = zf.namelist()
        if any(n.startswith("word/") for n in names):
            return "docx"
        if any(n.startswith("xl/") for n in names):
            return "xlsx"
    except Exception:
        pass
    return "docx"  # safe default


def _inspect_ole_office(data: bytes) -> str:
    """Rough heuristic: Excel OLE2 files contain the UTF-16 word 'Workbook'."""
    if b"W\x00o\x00r\x00k\x00b\x00o\x00o\x00k" in data[:4096]:
        return "xls"
    return "doc"


def detect_format(url: str, data: bytes) -> str:
    """Try URL extension first (fast path); fall back to magic bytes."""
    fmt = detect_format_from_url(url)
    return fmt if fmt != "unknown" else detect_format_from_bytes(data)
