# -*- coding: utf-8 -*-
"""Structural and text-hygiene checks for a generated handout DOCX.

Usage:
    python check_docx.py 上课讲义/C07_数组_预习讲义.docx --require-sections 0,1,2,3,4,5,6,7,8,9,10,11

This does NOT paginate. Use office-render for visual checks.
"""
from __future__ import annotations

import argparse
import re
import sys
import zipfile
from pathlib import Path

from docx import Document


def all_text(doc):
    texts = [p.text for p in doc.paragraphs]
    for t in doc.tables:
        for row in t.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    texts.append(p.text)
    return texts


def h1_numbers(doc):
    nums = []
    for p in doc.paragraphs:
        if p.style.name == "Heading 1":
            m = re.match(r"^0*(\d+)\b", p.text.strip())
            if m:
                nums.append(int(m.group(1)))
    return nums


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("docx")
    parser.add_argument("--require-sections", default=None,
                        help="comma list, e.g. 0,1,2,3,4,5,6,7,8,9,10,11")
    args = parser.parse_args()

    path = Path(args.docx).resolve()
    if not path.exists():
        raise SystemExit(f"not found: {path}")

    errors = []
    warnings = []

    try:
        with zipfile.ZipFile(path) as z:
            if z.testzip() is not None:
                errors.append("DOCX zip has a corrupt member")
            if not any(n.startswith("word/media/") for n in z.namelist()):
                warnings.append("no embedded images found")
    except zipfile.BadZipFile:
        raise SystemExit("not a valid DOCX/ZIP file")

    doc = Document(str(path))
    texts = all_text(doc)
    h1 = [p.text.strip() for p in doc.paragraphs if p.style.name == "Heading 1"]

    if len(h1) < 6:
        errors.append(f"too few Heading 1 sections: {len(h1)}")

    if args.require_sections:
        required = {int(x) for x in args.require_sections.split(",") if x.strip()}
        got = set(h1_numbers(doc))
        missing = sorted(required - got)
        if missing:
            errors.append(f"missing required H1 section numbers: {missing}")

    # text hygiene: these are almost always leftover markup, not content
    fences = [t for t in texts if "```" in t]
    if fences:
        errors.append(f"code fences left in document ({len(fences)} paragraphs)")

    backticks = [t for t in texts if "`" in t]
    if backticks:
        warnings.append(f"backtick characters found in {len(backticks)} paragraphs (check if intentional code)")

    stars = [t for t in texts if "**" in t]
    if stars:
        warnings.append(f"'**' found in {len(stars)} paragraphs (OK for pointer-to-pointer code, else leftover bold)")

    double_null = [t for t in texts if "\\\\0" in t]
    if double_null:
        warnings.append(f"double-backslash-null found in {len(double_null)} paragraphs")

    empty_head = [p.text for p in doc.paragraphs if p.style.name.startswith("Heading") and not p.text.strip()]
    if empty_head:
        errors.append(f"empty headings: {len(empty_head)}")

    print(f"file: {path}")
    print(f"size: {path.stat().st_size} bytes")
    print(f"paragraphs: {len(doc.paragraphs)}, tables: {len(doc.tables)}, images: {len(doc.inline_shapes)}")
    print(f"H1 sections ({len(h1)}): " + " | ".join(h1[:16]))
    print(f"headings: {sum(1 for p in doc.paragraphs if p.style.name.startswith('Heading'))}")

    for w in warnings:
        print(f"[WARN] {w}")
    for e in errors:
        print(f"[FAIL] {e}")

    if errors:
        sys.exit(1)
    print("[OK] structure and text hygiene checks passed")


if __name__ == "__main__":
    main()
