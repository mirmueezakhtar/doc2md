"""PDF to Markdown. Headings come from font sizes, repeated headers and footers are removed."""
from __future__ import annotations

import re
from collections import Counter
from dataclasses import dataclass

from .office import ConvertError, assemble

MONO = re.compile(r"mono|courier|consol|menlo|typewriter|cmtt|code", re.I)
BULLET = re.compile(r"^[•●▪◦‣○\uf0b7·]\s*|^[-–]\s+")


@dataclass
class Line:
    page: int
    y: float
    size: float
    text: str
    mono: bool = False


def _page_lines(page, number) -> list[Line]:
    parts = []

    def visit(text, cm, tm, font, size):
        if text and text.strip("\n"):
            # the real size is the font size times the scale of both matrices
            scale = (abs(tm[3]) or abs(tm[1]) or 1) * (abs(cm[3]) or abs(cm[1]) or 1)
            y = tm[4] * cm[1] + tm[5] * cm[3] + cm[5]
            name = str((font or {}).get("/BaseFont", ""))
            parts.append((y, tm[4] * cm[0] + tm[5] * cm[2] + cm[4], round(size * scale, 1), text, bool(MONO.search(name))))
    page.extract_text(visitor_text=visit)
    lines: list[Line] = []
    end = 0.0  # guessed right end of the last piece
    for y, x, size, text, mono in parts:
        for i, piece in enumerate(text.split("\n")):
            if i == 0 and lines and abs(lines[-1].y - y) < 3:
                last = lines[-1]
                if not mono and last.text.strip() and x - end > 2.5 * size:
                    last.text += " | "  # a wide gap is a table cell or a column
                last.text += piece
                last.mono = last.mono and (mono or not piece.strip())
                last.size = max(last.size, size) if piece.strip() else last.size
            elif piece.strip():
                lines.append(Line(number, y, size, piece, mono))
        end = x + 0.55 * size * len(text.split("\n")[-1])
    for ln in lines:
        ln.text = ln.text.rstrip() if ln.mono else " ".join(ln.text.split())
    return [ln for ln in lines if ln.text.strip()]


def _repeated(pages: list[list[Line]], body: float) -> set[str]:
    """First and last lines that come back on most pages. Digits are masked, so 'Page 3 of 9' counts.
    Lines in a bigger font are left alone, 'Chapter 1', 'Chapter 2' are headings and not page headers."""
    if len(pages) < 3:
        return set()
    count = Counter()
    for lines in pages:
        count.update({_mask(x.text) for x in lines[:2] + lines[-2:] if x.size <= body * 1.12})
    return {t for t, n in count.items() if n >= max(3, 0.6 * len(pages))}


def _mask(text):
    return re.sub(r"\d+", "#", text.lower())


def lines_to_markdown(pages: list[list[Line]]) -> str:
    weight = Counter()
    for x in (x for page in pages for x in page):
        weight[x.size] += len(x.text)
    if not weight:
        return ""
    body = weight.most_common(1)[0][0]
    skip = _repeated(pages, body)
    lines = []
    for page in pages:
        edge = {id(x) for x in page[:2] + page[-2:]}
        for x in page:
            if id(x) in edge and (_mask(x.text) in skip or re.fullmatch(r"(page\s*)?\d+(\s*(/|of)\s*\d+)?", x.text, re.I)):
                continue
            lines.append(x)
    bigger = sorted({x.size for x in lines if x.size > body * 1.12 and len(x.text) < 150}, reverse=True)[:4]
    level = {s: i + 1 for i, s in enumerate(bigger)}
    # usual line distance, a bigger jump starts a new paragraph
    gaps = Counter(round(a.y - b.y) for a, b in zip(lines, lines[1:]) if a.page == b.page and 0 < a.y - b.y < 4 * body)
    normal = min(gaps, key=lambda g: (-gaps[g], g)) if gaps else body * 1.3

    blocks, prev = [], None
    for x in lines:
        bullet = BULLET.match(x.text)
        if x.mono and x.size not in level:
            blocks.append(["code", x.text])
        elif x.size in level:
            if blocks and blocks[-1][0] == "heading" and prev.size == x.size and prev.page == x.page and prev.y - x.y < 2 * x.size:
                blocks[-1][1] += " " + x.text  # heading over two lines
            else:
                blocks.append(["heading", "#" * level[x.size] + " " + x.text])
        elif bullet:
            blocks.append(["list", "- " + x.text[bullet.end():]])
        elif re.match(r"^\(?\d{1,2}[.)]\s+\S", x.text) and len(x.text) < 200:
            blocks.append(["list", re.sub(r"^\(?(\d+)[.)]\s+", r"\1. ", x.text)])
        else:
            same_page = prev is not None and prev.page == x.page
            near = same_page and 0 < prev.y - x.y <= normal * 1.35 + 1
            unfinished = prev is not None and not same_page and x.text[0].islower() and not re.search(r"[.!?:]$", prev.text) and prev.size not in level
            if blocks and blocks[-1][0] in ("text", "list") and (near or unfinished):
                old = blocks[-1][1]
                if re.search(r"[a-z]-$", old) and x.text[0].islower():
                    blocks[-1][1] = old[:-1] + x.text  # word cut at the line end
                else:
                    blocks[-1][1] = old + " " + x.text
            else:
                blocks.append(["text", x.text])
        prev = x
    return assemble(blocks)


def pdf(path, password=None) -> tuple[str, list[str]]:
    """(markdown, warnings)"""
    try:
        from pypdf import PdfReader
        from pypdf.errors import PyPdfError
    except ImportError:
        raise ConvertError('PDF support needs pypdf: pip install "doc2md[pdf]"') from None
    try:
        reader = PdfReader(path)
        if reader.is_encrypted and not reader.decrypt(password or ""):
            raise ConvertError(f"{path}: the PDF has a password, use --password")
        pages = [_page_lines(p, i) for i, p in enumerate(reader.pages)]
    except PyPdfError as e:
        raise ConvertError(f"{path}: can not read PDF: {e}") from None
    empty = sum(not p for p in pages)
    warnings = []
    if pages and empty == len(pages):
        warnings.append("no text found, this looks like a scan. Run OCR first (for example ocrmypdf)")
    elif empty:
        warnings.append(f"{empty} of {len(pages)} pages have no text (scans or pictures)")
    return lines_to_markdown(pages), warnings
