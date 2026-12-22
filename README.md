# doc2md

![tests](https://github.com/mirmueezakhtar/doc2md/actions/workflows/tests.yml/badge.svg)

Turns PDF, Word, PowerPoint and HTML files into clean Markdown, ready to paste into an LLM or put into a RAG index. Headings, lists, tables, links and code blocks stay. Page numbers, repeated headers, menus and hidden text go.

I made it for my lecture slides: a folder of `.pptx` and `.pdf` files becomes a folder of small text files I can search and ask questions about.

## Install

```bash
pip install "doc2md[pdf] @ git+https://github.com/mirmueezakhtar/doc2md"
```

Without `[pdf]` it has no dependencies at all. DOCX, PPTX and HTML are read with the standard library, only PDF needs `pypdf`.

## Usage

```bash
doc2md report.docx                 # print to the terminal
doc2md report.docx -o report.md
doc2md lectures/ -o notes/         # whole folder, subfolders too
```

```
$ doc2md lectures -o notes
   1,341 tokens  notes/chapter1.pdf.md
      32 tokens  notes/syllabus.docx.md
      14 tokens  notes/week1.pptx.md
   1,387 tokens in 3 file(s)
```

The token number is an estimate that helps you see what fits into a context window.

| Option | Meaning |
|---|---|
| `-o PATH` | output file, or folder for more than one input |
| `--force` | overwrite existing files |
| `--no-notes` | leave out the speaker notes of slides |
| `--password TEXT` | for encrypted PDFs |

If some files fail, the others are still converted and the exit code is 1.

From Python:

```python
from doc2md import convert

text, warnings = convert("chapter1.pdf")
```

## What happens per format

**DOCX.** Headings are found by style name and outline level, so they work in documents made in other languages. Bold, italic, links, nested bullet and number lists, tables, code styles. Deleted text from tracked changes is left out, inserted text stays.

**PPTX.** Each slide becomes a `##` section in presentation order, with bullets by level, tables and speaker notes. Hidden slides, slide numbers and footers are skipped.

**HTML.** Navigation, footers, forms, scripts and hidden elements are dropped. Links keep their address, images become `[image: alt text]`.

**PDF.** A PDF has no headings, only letters at positions. So the tool looks at font sizes: the most common size is body text, bigger ones become headings. Lines are joined to paragraphs by their distance, words cut at the line end (`con-` `nected`) are repaired, and lines that repeat at the top or bottom of most pages are removed.

## Limitations

- Scanned PDFs have no text. You get a warning, run [ocrmypdf](https://github.com/ocrmypdf/OCRmyPDF) first.
- Tables in PDFs do not become Markdown tables. Cells are separated by ` | ` where the gap is wide enough, otherwise they run together.
- PDFs with two columns can come out in the wrong order. It depends on how the file was made.
- Code in PDFs is only recognised when the font has a name like Courier or Mono.
- Charts, formulas and pictures are ignored.
- Old `.doc` and `.ppt` files are not supported. Save them as `.docx` or `.pptx`.

For difficult PDFs with formulas and complex tables, use [Docling](https://github.com/docling-project/docling) or [Marker](https://github.com/datalab-to/marker). They run ML models and give better results, but need gigabytes of downloads. [MarkItDown](https://github.com/microsoft/markitdown) supports more formats.

## Tests

```bash
pip install -e ".[dev]"
pytest
```

The tests build their own DOCX, PPTX and PDF files, so there are no binary files in the repo.

## License

MIT
