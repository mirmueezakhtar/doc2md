"""Convert documents to clean Markdown."""
from __future__ import annotations

import re
from pathlib import Path

from .office import ConvertError, docx, pptx
from .web import html

__version__ = "1.0.0"
__all__ = ["ConvertError", "TYPES", "convert", "docx", "html", "pptx", "tokens"]
TYPES = {".pdf", ".docx", ".pptx", ".html", ".htm"}


def convert(path, password=None, notes=True) -> tuple[str, list[str]]:
    """Return (markdown, warnings) for one file."""
    p = Path(path)
    kind = p.suffix.lower()
    if kind not in TYPES:
        raise ConvertError(f"{p.name}: unsupported type, use {', '.join(sorted(TYPES))}")
    if not p.is_file():
        raise ConvertError(f"{path}: file not found")
    warnings: list[str] = []
    if kind == ".pdf":
        from .pdf import pdf
        text, warnings = pdf(str(p), password)
    elif kind == ".docx":
        text = docx(p)
    elif kind == ".pptx":
        text = pptx(p, notes)
    else:
        raw = p.read_bytes()
        m = re.search(rb"charset=[\"']?([\w-]+)", raw[:2048])
        try:
            page = raw.decode(m.group(1).decode() if m else "utf-8")
        except (LookupError, UnicodeDecodeError):
            page = raw.decode("utf-8", "replace")
        text = html(page)
    text = text.encode("utf-8", "replace").decode("utf-8")  # broken PDFs can hold half characters
    if not text.strip() and not warnings:
        warnings.append("no text found")
    return text, warnings


def tokens(text: str) -> int:
    """Rough token count for LLMs: word pieces and punctuation, usually within 10% for English."""
    n = 0.0
    for m in re.finditer(r"[A-Za-z]+|\d+|[^\x00-\x7f]|[^\w\s]+|\n+", text):
        s = m.group()
        n += 1 + max(0, len(s) - 7) * 0.12 if s[0].isalpha() and s.isascii() else len(s) / 3 + 0.4 if s[0].isdigit() else 0.9
    return round(n)
