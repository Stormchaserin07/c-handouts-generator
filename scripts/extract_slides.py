# -*- coding: utf-8 -*-
"""Extract text from course slides: PDF / PPTX / DOCX.

Usage:
    python extract_slides.py --input C07.pdf --out work/slides.md
    python extract_slides.py --input C07.pptx --out work/slides.md --pages 1-20,25

PDF uses pypdf. If it is not installed, the script downloads the pure-python
wheel into <out-parent>/.pylibs (no system install, no admin rights).
PPTX uses python-pptx; DOCX uses python-docx.
"""
from __future__ import annotations

import argparse
import json
import sys
import urllib.request
import zipfile
from pathlib import Path


def ensure_pypdf(out_parent: Path):
    try:
        import pypdf  # noqa: F401
        return
    except ImportError:
        pass
    lib = out_parent / ".pylibs"
    lib.mkdir(parents=True, exist_ok=True)
    if not (lib / "pypdf").exists():
        meta = json.load(urllib.request.urlopen("https://pypi.org/pypi/pypdf/json", timeout=30))
        wheel = next(u for u in meta["urls"] if u["packagetype"] == "bdist_wheel")
        whl = lib / wheel["filename"]
        urllib.request.urlretrieve(wheel["url"], whl)
        with zipfile.ZipFile(whl) as z:
            z.extractall(lib)
    sys.path.insert(0, str(lib))


def parse_pages(spec: str | None):
    if not spec:
        return None
    wanted = set()
    for part in spec.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            a, b = part.split("-", 1)
            wanted.update(range(int(a), int(b) + 1))
        else:
            wanted.add(int(part))
    return wanted


def from_pdf(path: Path, out_parent: Path):
    ensure_pypdf(out_parent)
    from pypdf import PdfReader
    reader = PdfReader(str(path))
    pages = []
    for i, page in enumerate(reader.pages, 1):
        pages.append((i, page.extract_text() or ""))
    return pages


def from_pptx(path: Path):
    from pptx import Presentation
    prs = Presentation(str(path))
    pages = []
    for i, slide in enumerate(prs.slides, 1):
        lines = []
        for shape in slide.shapes:
            if getattr(shape, "has_text_frame", False):
                txt = shape.text_frame.text.strip()
                if txt:
                    lines.append(txt)
            if getattr(shape, "has_table", False):
                for row in shape.table.rows:
                    lines.append(" | ".join(c.text.strip() for c in row.cells))
        try:
            notes = slide.notes_slide.notes_text_frame.text.strip()
            if notes:
                lines.append("[Notes] " + notes)
        except Exception:
            pass
        pages.append((i, "\n".join(lines)))
    return pages


def from_docx(path: Path):
    from docx import Document
    doc = Document(str(path))
    lines = []
    for p in doc.paragraphs:
        if p.text.strip():
            lines.append(p.text)
    for t in doc.tables:
        for row in t.rows:
            lines.append(" | ".join(c.text.strip() for c in row.cells))
    return [(1, "\n".join(lines))]


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--input", required=True)
    parser.add_argument("--out", required=True)
    parser.add_argument("--pages", default=None, help="e.g. 1-10,15,20")
    args = parser.parse_args()

    src = Path(args.input).resolve()
    out = Path(args.out).resolve()
    out.parent.mkdir(parents=True, exist_ok=True)
    if not src.exists():
        raise SystemExit(f"input not found: {src}")

    suffix = src.suffix.lower()
    if suffix == ".pdf":
        pages = from_pdf(src, out.parent)
    elif suffix == ".pptx":
        pages = from_pptx(src)
    elif suffix == ".docx":
        pages = from_docx(src)
    elif suffix == ".ppt":
        raise SystemExit("旧 .ppt 不支持；请先另存为 .pptx，或用 PowerPoint/LibreOffice 转换。")
    else:
        raise SystemExit(f"unsupported input: {suffix}")

    wanted = parse_pages(args.pages)
    chunks = []
    for n, text in pages:
        if wanted is not None and n not in wanted:
            continue
        title = "Page" if suffix == ".pdf" else "Slide"
        chunks.append(f"\n\n## {title} {n}\n\n{text.strip()}\n")
    out.write_text("".join(chunks).strip() + "\n", encoding="utf-8")
    print(f"{len(chunks)} pages/slides -> {out}")


if __name__ == "__main__":
    main()
