"""HTML to Markdown. Menus, footers, scripts and hidden parts are dropped."""
from __future__ import annotations

import re
from html.parser import HTMLParser

from .office import assemble, table

DROP = {"script", "style", "noscript", "template", "svg", "iframe", "form", "button", "nav", "footer", "aside", "head"}
BLOCK = {"p", "div", "section", "article", "main", "header", "figure", "figcaption", "dt", "dd", "address", "details", "summary", "center"}
VOID = {"br", "hr", "img", "input", "meta", "link", "source", "wbr", "col", "area", "base", "embed", "track"}


class _Parser(HTMLParser):
    def __init__(self, keep_all):
        super().__init__(convert_charrefs=True)
        self.drop_tags = {"script", "style", "noscript", "template", "head"} if keep_all else DROP
        self.blocks, self.buf = [], []
        self.skip: list[str] = []       # open tags inside a dropped element
        self.lists: list[list] = []     # [ordered, counter]
        self.link: list = []
        self.pre = self.quote = self.heading = 0
        self.lang = ""
        self.tables: list[list[list[str]]] = []
        self.item = None
        self.title, self.in_title = "", False

    # text collected so far becomes a block
    def flush(self, kind="text"):
        text = "".join(self.buf)
        self.buf = []
        text = re.sub(r"[ \t\r\f\v\xa0]*\n[ \t]*", "\n", re.sub(r"[ \t\r\f\v\xa0]+", " ", text)).strip()
        text = re.sub(r"\*\*\s*\*\*|(?<!`)``(?!`)", "", text).strip()
        if not text:
            return
        if self.tables:  # still inside a cell
            self.buf = [text + "\n"]
            return
        if self.heading:
            kind, text = "heading", "#" * self.heading + " " + text.replace("\n", " ").replace("**", "")
        elif self.item is not None:
            kind, text = "list", self.item + text.replace("\n", " ")
            self.item = " " * len(self.item)  # a second paragraph in the same item is indented
        elif self.quote:
            text = "\n".join("> " + row for row in text.split("\n"))
        self.blocks.append((kind, text))

    def handle_starttag(self, tag, attrs):
        a = dict(attrs)
        if self.skip:
            if tag not in VOID:
                self.skip.append(tag)
            return
        if tag == "title":
            self.in_title = True
        hidden = "hidden" in a or a.get("aria-hidden") == "true" or re.search(r"display\s*:\s*none", a.get("style") or "")
        if tag in self.drop_tags or (hidden and tag not in VOID):
            if tag != "head":
                self.skip.append(tag)
            return
        if self.pre and tag not in ("code", "br"):
            return
        if re.fullmatch(r"h[1-6]", tag):
            self.flush()
            self.heading = int(tag[1])
        elif tag in BLOCK:
            self.flush()
        elif tag in ("ul", "ol"):
            self.flush()
            start = a.get("start") or "1"
            self.lists.append([tag == "ol", int(start) if start.isdigit() else 1])
        elif tag == "li":
            self.flush()
            ordered, n = self.lists[-1] if self.lists else (False, 1)
            if self.lists:
                self.lists[-1][1] += 1
            self.item = "  " * max(0, len(self.lists) - 1) + (f"{n}. " if ordered else "- ")
        elif tag == "blockquote":
            self.flush()
            self.quote += 1
        elif tag == "pre":
            self.flush()
            self.pre, self.lang = 1, ""
        elif tag == "code":
            if self.pre:
                m = re.search(r"lang(?:uage)?-([\w+#-]+)", a.get("class") or "")
                self.lang = m.group(1) if m else ""
            else:
                self.buf.append("`")
        elif tag in ("strong", "b") and not self.heading:
            self.buf.append("**")
        elif tag in ("em", "i"):
            self.buf.append("*")
        elif tag == "br":
            self.buf.append("\n")
        elif tag == "hr":
            self.flush()
        elif tag == "a":
            self.link.append((a.get("href") or "", len(self.buf)))
        elif tag == "img":
            alt = (a.get("alt") or "").strip()
            if alt:
                self.buf.append(f"[image: {alt}]")
        elif tag == "table":
            self.flush()
            self.tables.append([])
        elif tag == "tr" and self.tables:
            self.tables[-1].append([])
        elif tag in ("td", "th") and self.tables:
            self.buf = []
            if not self.tables[-1]:
                self.tables[-1].append([])

    def handle_endtag(self, tag):
        if tag == "title":
            self.in_title = False
        if self.skip:
            if tag in self.skip:  # also closes tags the page forgot to close
                while self.skip.pop() != tag:
                    pass
            return
        if self.pre and tag not in ("pre",):
            return
        if re.fullmatch(r"h[1-6]", tag):
            self.flush()
            self.heading = 0
        elif tag in BLOCK:
            self.flush()
        elif tag == "li":
            self.flush()
            self.item = None
        elif tag in ("ul", "ol"):
            self.flush()
            if self.lists:
                self.lists.pop()
            self.item = None
        elif tag == "blockquote":
            self.flush()
            self.quote = max(0, self.quote - 1)
        elif tag == "pre":
            code = "".join(self.buf).strip("\n")
            self.buf, self.pre = [], 0
            if code.strip():
                self.blocks.append(("text", f"```{self.lang}\n{code}\n```"))
        elif tag == "code":
            self.buf.append("`")
        elif tag in ("strong", "b") and not self.heading:
            self.buf.append("**")
        elif tag in ("em", "i"):
            self.buf.append("*")
        elif tag == "a" and self.link:
            href, at = self.link.pop()
            label = " ".join("".join(self.buf[at:]).split())
            if href.startswith(("http://", "https://", "mailto:")) and label:
                self.buf[at:] = [f"[{label}]({href})"]
        elif tag in ("td", "th") and self.tables and self.tables[-1]:
            self.tables[-1][-1].append(" ".join("".join(self.buf).split()))
            self.buf = []
        elif tag == "table" and self.tables:
            md = table(self.tables.pop())
            self.buf = []
            if self.tables:
                self.buf.append(md.replace("\n", " "))
            elif md:
                self.blocks.append(("table", md))

    def handle_data(self, data):
        if self.in_title:
            self.title += data
        if self.skip or self.in_title:
            return
        self.buf.append(data if self.pre else re.sub(r"\s+", " ", data))


def html(text: str, keep_all=False) -> str:
    p = _Parser(keep_all)
    p.feed(text)
    p.close()
    p.flush()
    blocks = p.blocks
    title = " ".join(p.title.split())
    if title and not any(k == "heading" and t.startswith("# ") for k, t in blocks):
        blocks.insert(0, ("heading", f"# {title}"))
    return assemble(blocks)
