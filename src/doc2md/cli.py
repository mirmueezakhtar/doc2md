from __future__ import annotations

import argparse
import sys
from pathlib import Path

from . import TYPES, ConvertError, __version__, convert, tokens


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(prog="doc2md", description="Convert PDF, DOCX, PPTX and HTML to clean Markdown.")
    ap.add_argument("inputs", nargs="+", help="files or folders")
    ap.add_argument("-o", "--output", help="output file (one input) or folder (many inputs). Default: stdout")
    ap.add_argument("--password", help="password for encrypted PDFs")
    ap.add_argument("--no-notes", action="store_true", help="leave out speaker notes")
    ap.add_argument("--force", action="store_true", help="overwrite existing .md files")
    ap.add_argument("--version", action="version", version=__version__)
    a = ap.parse_args(argv)

    jobs = []  # (file, path below the output folder)
    for name in a.inputs:
        p = Path(name)
        if p.is_dir():
            jobs += [(f, f.relative_to(p)) for f in sorted(p.rglob("*")) if f.suffix.lower() in TYPES and not f.name.startswith(("~$", "."))]
        else:
            jobs.append((p, Path(p.name)))
    if not jobs:
        print("error: no documents found", file=sys.stderr)
        return 2
    many = len(jobs) > 1 or Path(a.inputs[0]).is_dir()
    if many and not a.output:
        ap.error("give an output folder with -o for more than one file")

    failed, total = 0, 0
    for src, rel in jobs:
        try:
            text, warnings = convert(src, a.password, not a.no_notes)
        except ConvertError as e:
            print(f"error: {e}", file=sys.stderr)
            failed += 1
            continue
        for w in warnings:
            print(f"warning: {src}: {w}", file=sys.stderr)
        if not a.output:
            sys.stdout.write(text)
            continue
        # keep the old extension in the name, so report.pdf and report.docx do not collide
        out = Path(a.output) / rel.with_name(rel.name + ".md") if many else Path(a.output)
        if out.exists() and not a.force:
            print(f"error: {out} exists, use --force to overwrite", file=sys.stderr)
            failed += 1
            continue
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(text, encoding="utf-8")
        n = tokens(text)
        total += n
        print(f"{n:>8,} tokens  {out}")
    if many:
        print(f"{total:>8,} tokens in {len(jobs) - failed} file(s)" + (f", {failed} failed" if failed else ""))
    return 1 if failed else 0
