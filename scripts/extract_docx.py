#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Extract plain text (including tables) from a DOCX using only the standard library.

No third-party dependencies: DOCX is a ZIP of XML, parsed with zipfile + ElementTree.

Usage:
    python extract_docx.py plan.docx --output plan.txt
    python extract_docx.py plan.docx --section 4.4
"""
import argparse
import re
import sys
import zipfile
import xml.etree.ElementTree as ET

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _text_of(node):
    """Collect all w:t descendants in document order."""
    return "".join(t.text or "" for t in node.iter(W + "t"))


def extract(path):
    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml")
    root = ET.fromstring(xml)
    body = root.find(W + "body")
    if body is None:
        return ""

    lines = []
    for child in body:
        tag = child.tag
        if tag == W + "p":
            text = _text_of(child).strip()
            if text:
                lines.append(text)
        elif tag == W + "tbl":
            lines.append("")
            for tr in child.findall(W + "tr"):
                cells = []
                for tc in tr.findall(W + "tc"):
                    cell_text = " ".join(
                        _text_of(p).strip() for p in tc.findall(W + "p")
                    ).strip()
                    cells.append(cell_text.replace("\t", " "))
                lines.append("\t".join(cells))
            lines.append("")
    return "\n".join(lines)


def section(text, marker):
    """Return text from the first occurrence of marker to the next numbered heading."""
    i = text.find(marker)
    if i < 0:
        return ""
    rest = text[i:]
    tail = rest[len(marker):]
    m = re.search(r"\n\s*\d+(?:\.\d+)?\s", tail)
    end = len(marker) + m.start() if m else len(rest)
    return rest[:end]


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("docx")
    ap.add_argument("--output", help="output txt file; omit to print to stdout")
    ap.add_argument("--section", help="only output the section starting with this marker")
    args = ap.parse_args()
    try:
        text = extract(args.docx)
    except (zipfile.BadZipFile, KeyError) as exc:
        sys.exit(f"Cannot parse DOCX: {exc}")
    if args.section:
        text = section(text, args.section)
    if args.output:
        with open(args.output, "w", encoding="utf-8") as f:
            f.write(text)
        print(f"Written to {args.output} ({len(text)} chars)")
    else:
        print(text)


if __name__ == "__main__":
    main()
