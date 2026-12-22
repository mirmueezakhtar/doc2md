"""Test files are built here with zipfile and raw PDF bytes, so no binary fixtures are needed."""
import zipfile

import pytest

from doc2md import ConvertError, convert, html, tokens
from doc2md.cli import main

W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
PN = ('xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"')
REL = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{}</Relationships>'


def run(text, props=""):
    return f'<w:r><w:rPr>{props}</w:rPr><w:t xml:space="preserve">{text}</w:t></w:r>'


def para(inner, style="", extra=""):
    s = f'<w:pStyle w:val="{style}"/>' if style else ""
    return f"<w:p><w:pPr>{s}{extra}</w:pPr>{inner}</w:p>"


def num(n, level=0):
    return f'<w:numPr><w:ilvl w:val="{level}"/><w:numId w:val="{n}"/></w:numPr>'


@pytest.fixture
def word(tmp_path):
    body = (para(run("Report"), "Title") + para(run("Re") + run("sults"), "berschrift1") +
            para(run("Speed is ") + run("very", "<w:b/>") + run(" good", "<w:b/>") + run(". See ") + '<w:hyperlink r:id="r1">' + run("site") + "</w:hyperlink>") +
            para(run("one"), extra=num(1)) + para(run("deeper"), extra=num(1, 1)) + para(run("first"), extra=num(2)) +
            "<w:tbl><w:tr><w:tc>" + para(run("Name")) + "</w:tc><w:tc>" + para(run("A|B")) + "</w:tc></w:tr><w:tr><w:tc>" + para(run("x")) + para(run("y")) + "</w:tc><w:tc><w:p/></w:tc></w:tr></w:tbl>" +
            "<w:p><w:del>" + run("deleted") + "</w:del><w:ins>" + run("inserted") + "</w:ins></w:p>" +
            para(run("a = 1"), "SourceCode") + para(run("b = 2"), "SourceCode"))
    styles = (f'<w:styles {W}><w:style w:styleId="Title"><w:name w:val="Title"/></w:style><w:style w:styleId="berschrift1"><w:name w:val="heading 2"/></w:style>'
              f'<w:style w:styleId="SourceCode"><w:name w:val="Source Code"/></w:style></w:styles>')
    lvl = '<w:lvl w:ilvl="{}"><w:numFmt w:val="{}"/></w:lvl>'
    numbering = (f'<w:numbering {W}><w:abstractNum w:abstractNumId="0">{lvl.format(0, "bullet")}{lvl.format(1, "bullet")}</w:abstractNum>'
                 f'<w:abstractNum w:abstractNumId="1">{lvl.format(0, "decimal")}</w:abstractNum>'
                 '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num></w:numbering>')
    f = tmp_path / "a.docx"
    with zipfile.ZipFile(f, "w") as z:
        z.writestr("word/document.xml", f"<w:document {W}><w:body>{body}</w:body></w:document>")
        z.writestr("word/styles.xml", styles)
        z.writestr("word/numbering.xml", numbering)
        z.writestr("word/_rels/document.xml.rels", REL.format('<Relationship Id="r1" Target="https://example.com" TargetMode="External"/>'))
    return f


def test_docx(word):
    assert convert(word)[0] == """# Report

## Results

Speed is **very good**. See [site](https://example.com)

- one
  - deeper
1. first

| Name | A\\|B |
| --- | --- |
| x<br>y |  |

inserted

```
a = 1
b = 2
```
"""


def shape(kind, *lines):
    paras = "".join(f'<a:p><a:pPr lvl="{lvl}"/><a:r><a:t>{t}</a:t></a:r></a:p>' for lvl, t in lines)
    ph = f'<p:ph type="{kind}"/>' if kind else ""
    return f"<p:sp><p:nvSpPr><p:nvPr>{ph}</p:nvPr></p:nvSpPr><p:txBody>{paras}</p:txBody></p:sp>"


@pytest.fixture
def slides(tmp_path):
    f = tmp_path / "s.pptx"
    with zipfile.ZipFile(f, "w") as z:
        # slide order comes from presentation.xml, not from the file names
        z.writestr("ppt/presentation.xml", f'<p:presentation {PN}><p:sldIdLst><p:sldId r:id="r2"/><p:sldId r:id="r1"/><p:sldId r:id="r3"/></p:sldIdLst></p:presentation>')
        z.writestr("ppt/_rels/presentation.xml.rels", REL.format("".join(f'<Relationship Id="r{i}" Target="slides/slide{i}.xml"/>' for i in (1, 2, 3))))
        z.writestr("ppt/slides/slide2.xml", f'<p:sld {PN}>{shape("ctrTitle", (0, "Deadlocks"))}{shape("body", (0, "Mutual exclusion"), (1, "one owner"))}{shape("sldNum", (0, "1"))}</p:sld>')
        z.writestr("ppt/slides/slide1.xml", f'<p:sld {PN}>{shape("", (0, "Just text"))}</p:sld>')
        z.writestr("ppt/slides/slide3.xml", f'<p:sld {PN} show="0">{shape("title", (0, "Hidden"))}</p:sld>')
        z.writestr("ppt/slides/_rels/slide2.xml.rels", REL.format('<Relationship Id="n" Target="../notesSlides/notesSlide1.xml"/>'))
        z.writestr("ppt/notesSlides/notesSlide1.xml", f'<p:notes {PN}>{shape("body", (0, "Ask the class"))}</p:notes>')
    return f


def test_pptx(slides):
    assert convert(slides)[0] == "## Deadlocks\n\n- Mutual exclusion\n  - one owner\n\n> Notes: Ask the class\n\n## Slide 2\n\nJust text\n"
    assert "Notes" not in convert(slides, notes=False)[0]


def make_pdf(path, pages):
    """pages: list of [(x, y, size, text)]"""
    objs = ["<< /Type /Catalog /Pages 2 0 R >>", "", "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"]
    kids = []
    for lines in pages:
        stream = "BT " + " ".join(f"/F1 {s} Tf 1 0 0 1 {x} {y} Tm ({t}) Tj" for x, y, s, t in lines) + " ET"
        objs.append(f"<< /Length {len(stream)} >>\nstream\n{stream}\nendstream")
        objs.append(f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Contents {len(objs)} 0 R /Resources << /Font << /F1 3 0 R >> >> >>")
        kids.append(f"{len(objs)} 0 R")
    objs[1] = f"<< /Type /Pages /Kids [{' '.join(kids)}] /Count {len(kids)} >>"
    out, offsets = "%PDF-1.4\n", []
    for i, o in enumerate(objs, 1):
        offsets.append(len(out))
        out += f"{i} 0 obj\n{o}\nendobj\n"
    xref = len(out)
    out += f"xref\n0 {len(objs) + 1}\n0000000000 65535 f \n" + "".join(f"{o:010} 00000 n \n" for o in offsets)
    path.write_text(out + f"trailer << /Size {len(objs) + 1} /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF", encoding="latin-1")
    return path


def test_pdf(tmp_path):
    pages = []
    for i in range(1, 4):
        pages.append([(50, 800, 9, "Course handbook"), (50, 740, 20, f"Chapter {i}"), (50, 700, 11, "The network is a set of con-"),
                      (50, 686, 11, "nected devices."), (50, 650, 11, "- first point"), (50, 636, 11, "- second point"),
                      (50, 600, 11, f"Paragraph {'abc'[i - 1]} ends here."), (300, 30, 9, f"Page {i} of 3")])
    text, warnings = convert(make_pdf(tmp_path / "x.pdf", pages))
    assert warnings == []
    assert "handbook" not in text and "of 3" not in text
    assert text.startswith("# Chapter 1\n\nThe network is a set of connected devices.\n\n- first point\n- second point\n\nParagraph a ends here.\n\n# Chapter 2")


def test_scanned_pdf_gives_a_warning(tmp_path):
    text, warnings = convert(make_pdf(tmp_path / "x.pdf", [[]]))
    assert text == "" and "scan" in warnings[0]


def test_html():
    page = """<html><head><title>T</title><style>x{}</style></head><body><nav>Menu</nav>
    <h1>Hello <b>you</b></h1><p>A <strong>big</strong>
      line with <a href="https://a.b">link</a> and <a href="#x">jump</a>.</p>
    <ul><li>one<ul><li>two</li></ul></li><li><p>three</p></li></ul>
    <ol start="3"><li>c</li><li>d</li></ol>
    <pre><code class="language-py">if x:\n    y = "&lt;"</code></pre>
    <table><tr><th>a</th><th>b</th></tr><tr><td>1</td><td><b>2</b></td></tr></table>
    <blockquote><p>quote</p></blockquote><div style="display:none">secret</div><script>alert(1)</script><footer>(c)</footer></body></html>"""
    assert html(page) == """# Hello you

A **big** line with [link](https://a.b) and jump.

- one
  - two
- three
3. c
4. d

```py
if x:
    y = "<"
```

| a | b |
| --- | --- |
| 1 | **2** |

> quote
"""


def test_html_uses_title_and_survives_broken_markup():
    assert html("<title>My page</title><p>x") == "# My page\n\nx\n"
    assert html("<p>a<div>b</p></div></li></ul></table>c") == "a\n\nb\n\nc\n"


def test_errors(tmp_path):
    bad = tmp_path / "bad.docx"
    bad.write_text("nope")
    (tmp_path / "bad.pdf").write_text("nope")
    for name, msg in (("bad.docx", "not a valid Office"), ("bad.pdf", "can not read"), ("x.txt", "unsupported"), ("none.pdf", "not found")):
        with pytest.raises(ConvertError, match=msg):
            convert(tmp_path / name)


def test_tokens():
    assert 8 <= tokens("The quick brown fox jumps over the lazy dog.") <= 12


def test_cli_folder(word, slides, tmp_path, capsys):
    out = tmp_path / "out"
    assert main([str(tmp_path), "-o", str(out)]) == 0
    assert (out / "a.docx.md").exists() and (out / "s.pptx.md").exists()
    assert main([str(word), str(slides), "-o", str(out)]) == 1  # exists
    assert main([str(word), str(slides), "-o", str(out), "--force"]) == 0
    capsys.readouterr()
    assert main([str(word)]) == 0
    assert capsys.readouterr().out.startswith("# Report")
    with pytest.raises(SystemExit):
        main([str(tmp_path)])
