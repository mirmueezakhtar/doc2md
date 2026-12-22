"""DOCX and PPTX to Markdown with only the standard library (both are zip files with XML)."""
from __future__ import annotations

import posixpath
import re
import zipfile
from xml.etree import ElementTree as ET

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
MAX_XML = 200_000_000  # stop zip bombs


class ConvertError(Exception):
    pass


def _open(path):
    try:
        return zipfile.ZipFile(path)
    except zipfile.BadZipFile:
        raise ConvertError(f"{path}: not a valid Office file (old .doc and .ppt are not supported)") from None


def _xml(z, name):
    try:
        info = z.getinfo(name)
    except KeyError:
        return None
    if info.file_size > MAX_XML:
        raise ConvertError(f"{name} is too large")
    data = z.read(name)
    if b"<!DOCTYPE" in data[:2000]:  # Office never writes one, entity tricks do
        raise ConvertError(f"{name} contains a DOCTYPE")
    return ET.fromstring(data)


def _rels(z, part):
    folder, name = posixpath.split(part)
    root = _xml(z, f"{folder}/_rels/{name}.rels")
    out = {}
    for r in root if root is not None else ():
        target = r.get("Target", "")
        if r.get("TargetMode") != "External":
            target = posixpath.normpath(posixpath.join(folder, target)) if not target.startswith("/") else target[1:]
        out[r.get("Id")] = target
    return out


def table(rows: list[list[str]]) -> str:
    rows = [r for r in rows if any(c.strip() for c in r)]
    if not rows:
        return ""
    width = max(map(len, rows))
    clean = [[re.sub(r"\s*\n\s*", "<br>", c.strip()).replace("|", "\\|") for c in r] + [""] * (width - len(r)) for r in rows]
    if width == 1 and len(clean) == 1:
        return clean[0][0].replace("<br>", "\n")
    lines = ["| " + " | ".join(r) + " |" for r in clean]
    return "\n".join([lines[0], "|" + " --- |" * width, *lines[1:]])


def _style(text, bold, italic):
    core = text.strip()
    if not core or not (bold or italic):
        return text
    mark = "**" * bold + "*" * italic
    left, right = text[:len(text) - len(text.lstrip())], text[len(text.rstrip()):]
    return f"{left}{mark}{core}{mark}{right}"


def _join(runs):
    """Merge neighbouring runs of the same style, Word splits words into many runs."""
    merged = []
    for text, b, i in runs:
        if merged and merged[-1][1:] == [b, i]:
            merged[-1][0] += text
        else:
            merged.append([text, b, i])
    return "".join(_style(*m) for m in merged)


# --- docx ---

def _on(props, tag):
    el = props.find(W + tag) if props is not None else None
    return el is not None and el.get(W + "val") not in ("0", "false", "none")


def _runs(parent, links, plain=False):
    out = []
    for el in parent:
        if el.tag == W + "r":
            props, text = el.find(W + "rPr"), ""
            for t in el:
                if t.tag == W + "t":
                    text += t.text or ""
                elif t.tag == W + "tab":
                    text += " "
                elif t.tag in (W + "br", W + "cr"):
                    text += "\n"
            if text:
                out.append((text, not plain and _on(props, "b"), not plain and _on(props, "i")))
        elif el.tag == W + "hyperlink":
            label = "".join(t for t, *_ in _runs(el, links, True))
            url = links.get(el.get(R + "id"), "")
            out.append((f"[{label}]({url})" if url and label else label, False, False))
        elif el.tag in (W + "ins", W + "smartTag", W + "sdt", W + "sdtContent"):  # w:del is skipped, so deleted text stays out
            out += _runs(el, links, plain)
    return out


def docx(path) -> str:
    with _open(path) as z:
        root = _xml(z, "word/document.xml")
        if root is None:
            raise ConvertError(f"{path}: no document text found, is it a Word file?")
        links = _rels(z, "word/document.xml")
        heading, styles = {}, _xml(z, "word/styles.xml")
        code_styles = set()
        for s in styles.iter(W + "style") if styles is not None else ():
            sid, name = s.get(W + "styleId"), s.find(W + "name")
            name = (name.get(W + "val") if name is not None else "").lower()
            m = re.match(r"heading (\d)", name)
            level = s.find(f"{W}pPr/{W}outlineLvl")
            if m:
                heading[sid] = int(m.group(1))
            elif name == "title":
                heading[sid] = 1
            elif level is not None and int(level.get(W + "val", 9)) < 6:
                heading[sid] = int(level.get(W + "val")) + 1
            if "code" in name or "preformatted" in name:
                code_styles.add(sid)
        ordered = _numbering(z)

    blocks = []

    def paragraph(p):
        props = p.find(W + "pPr")
        style = props.find(W + "pStyle") if props is not None else None
        sid = style.get(W + "val") if style is not None else ""
        if sid in heading:
            text = "".join(t for t, *_ in _runs(p, links, True)).strip()
            return ("heading", "#" * min(heading[sid], 6) + " " + " ".join(text.split())) if text else None
        if sid in code_styles:
            return "code", "".join(t for t, *_ in _runs(p, links, True))
        text = _join(_runs(p, links)).strip()
        if not text:
            return None
        num = props.find(W + "numPr") if props is not None else None
        if num is not None or re.match(r"List(Bullet|Number)", sid or ""):
            nid, lvl = (num.find(W + "numId"), num.find(W + "ilvl")) if num is not None else (None, None)
            level = int(lvl.get(W + "val", 0)) if lvl is not None else 0
            is_num = ordered.get((nid.get(W + "val"), level), False) if nid is not None else "Number" in sid
            return "list", "  " * level + ("1. " if is_num else "- ") + text.replace("\n", " ")
        return "text", text.replace("\n", "  \n")

    def cell(tc):
        parts = []
        for el in tc:
            if el.tag == W + "p":
                parts.append(_join(_runs(el, links)))
            elif el.tag == W + "tbl":  # a table inside a cell becomes text
                parts.append("; ".join(" / ".join(cell(c) for c in r.iter(W + "tc")) for r in el.iter(W + "tr")))
        return "\n".join(x for x in parts if x.strip())

    def walk(parent):
        for el in parent:
            if el.tag == W + "p":
                block = paragraph(el)
                if block:
                    blocks.append(block)
            elif el.tag == W + "tbl":
                rows = [[cell(c) for c in r.findall(W + "tc")] for r in el.findall(W + "tr")]
                blocks.append(("table", table(rows)))
            elif el.tag == W + "sdt":
                content = el.find(W + "sdtContent")
                walk(content if content is not None else ())
    walk(root.find(W + "body"))
    return assemble(blocks)


def _numbering(z):
    root = _xml(z, "word/numbering.xml")
    if root is None:
        return {}
    formats = {}
    for a in root.findall(W + "abstractNum"):
        for lvl in a.findall(W + "lvl"):
            f = lvl.find(W + "numFmt")
            formats[a.get(W + "abstractNumId"), int(lvl.get(W + "ilvl"))] = f is not None and f.get(W + "val") not in ("bullet", "none")
    out = {}
    for n in root.findall(W + "num"):
        ref = n.find(W + "abstractNumId").get(W + "val")
        out.update({(n.get(W + "numId"), lvl): v for (a, lvl), v in formats.items() if a == ref})
    return out


def assemble(blocks) -> str:
    """Join blocks: list items and code lines stay together, everything else gets an empty line."""
    out, prev = [], None
    for kind, text in blocks:
        if not text and kind != "code":
            continue
        if kind == "code":
            if prev == "code":
                out[-1] = out[-1][:-4] + "\n" + text + "\n```"
            else:
                out.append("```\n" + text + "\n```")
        elif kind == "list" and prev == "list":
            out[-1] += "\n" + text
        else:
            out.append(text)
        prev = kind
    return "\n\n".join(out) + "\n" if out else ""


# --- pptx ---

def pptx(path, notes=True) -> str:
    with _open(path) as z:
        pres = _xml(z, "ppt/presentation.xml")
        if pres is None:
            raise ConvertError(f"{path}: no slides found, is it a PowerPoint file?")
        rels = _rels(z, "ppt/presentation.xml")
        blocks = []
        for n, ref in enumerate(pres.iter(P + "sldId"), 1):
            part = rels.get(ref.get(R + "id"))
            slide = _xml(z, part) if part else None
            if slide is None or slide.get("show") == "0":  # hidden slide
                continue
            links = _rels(z, part)
            title, body = "", []
            shapes = [s for s in slide.iter() if s.tag in (P + "sp", P + "graphicFrame")]
            for s in shapes:
                ph = s.find(f"{P}nvSpPr/{P}nvPr/{P}ph")
                kind = ph.get("type", "") if ph is not None else ""
                if kind in ("sldNum", "ftr", "dt"):
                    continue
                if s.tag == P + "graphicFrame":
                    for t in s.iter(A + "tbl"):
                        body.append(("table", table([["\n".join(_para(p, links) for p in c.iter(A + "p")) for c in r.findall(A + "tc")] for r in t.findall(A + "tr")])))
                    continue
                paras = [(p, _para(p, links)) for p in s.findall(f"{P}txBody/{A}p")]
                paras = [(p, t) for p, t in paras if t.strip()]
                if kind in ("title", "ctrTitle") and not title:
                    title = " ".join(re.sub(r"\*+", "", t).replace("\n", " ") for _, t in paras)
                    continue
                for p, t in paras:
                    props = p.find(A + "pPr")
                    level = int(props.get("lvl", 0)) if props is not None else 0
                    # body placeholders have bullets by default, free text boxes do not
                    bullet = (kind in ("body", "") and ph is not None and len(paras) > 1) or (props is not None and props.find(A + "buChar") is not None)
                    if props is not None and props.find(A + "buNone") is not None:
                        bullet = False
                    body.append(("list", "  " * level + "- " + t.replace("\n", " ")) if bullet else ("text", t))
            blocks.append(("heading", f"## {title or f'Slide {n}'}"))
            blocks += body
            note = next((t for t in links.values() if "notesSlide" in t), None)
            if notes and note:
                root = _xml(z, note)
                text = []
                for s in root.iter(P + "sp"):
                    ph = s.find(f"{P}nvSpPr/{P}nvPr/{P}ph")
                    if ph is not None and ph.get("type") == "body":
                        text += [_para(p, {}) for p in s.iter(A + "p")]
                text = " ".join(t for t in text if t.strip())
                if text:
                    blocks.append(("text", f"> Notes: {text}"))
    return assemble(blocks)


def _para(p, links) -> str:
    runs = []
    for el in p:
        if el.tag in (A + "r", A + "fld"):
            t = el.find(A + "t")
            props = el.find(A + "rPr")
            text = (t.text or "") if t is not None else ""
            link = props.find(A + "hlinkClick") if props is not None else None
            url = links.get(link.get(R + "id"), "") if link is not None else ""
            if url.startswith(("http", "mailto")):
                runs.append((f"[{text}]({url})", False, False))
            elif text:
                runs.append((text, props is not None and props.get("b") == "1", props is not None and props.get("i") == "1"))
        elif el.tag == A + "br":
            runs.append(("\n", False, False))
    return _join(runs).strip()
