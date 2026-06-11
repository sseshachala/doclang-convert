#!/usr/bin/env python3
"""Convert between DocLang (.dclg.xml) and DOCX / PDF / Markdown formats.

TO doclang:   convert.py input.docx            → input.dclg.xml
              convert.py input.pdf             → input.dclg.xml
              convert.py input.md              → input.dclg.xml

FROM doclang: convert.py input.dclg.xml --to md    → input.md
              convert.py input.dclg.xml --to docx  → input.docx
"""

import argparse
import re
import sys
from pathlib import Path
from xml.etree import ElementTree as ET
from xml.dom import minidom


# ---------------------------------------------------------------------------
# Helpers: build doclang tree
# ---------------------------------------------------------------------------

def make_doclang_root():
    return ET.Element("doclang", version="0.6")


def append_heading(parent, text, level=1):
    el = ET.SubElement(parent, "heading")
    if level > 1:
        el.set("level", str(level))
    el.text = text


def append_text(parent, text):
    ET.SubElement(parent, "text").text = text


def append_list(parent, items, ordered=False):
    lst = ET.SubElement(parent, "list")
    if ordered:
        lst.set("class", "ordered")
    for i, item in enumerate(items, 1):
        ldiv = ET.SubElement(lst, "ldiv")
        ET.SubElement(ldiv, "marker").text = f"{i}." if ordered else "•"
        ET.SubElement(lst, "text").text = item


def prettify(root: ET.Element) -> str:
    raw = ET.tostring(root, encoding="unicode")
    return minidom.parseString(raw).toprettyxml(indent="  ", encoding=None)


# ---------------------------------------------------------------------------
# TO doclang
# ---------------------------------------------------------------------------

def from_markdown(md_text: str) -> ET.Element:
    root = make_doclang_root()
    lines = md_text.splitlines()
    i = 0
    list_items: list[str] = []
    list_ordered = False

    def flush_list():
        nonlocal list_items
        if list_items:
            append_list(root, list_items, list_ordered)
            list_items = []

    while i < len(lines):
        line = lines[i]

        m = re.match(r'^(#{1,6})\s+(.*)', line)
        if m:
            flush_list()
            append_heading(root, m.group(2).strip(), len(m.group(1)))
            i += 1
            continue

        m = re.match(r'^\d+\.\s+(.*)', line)
        if m:
            if list_items and not list_ordered:
                flush_list()
            list_ordered = True
            list_items.append(m.group(1).strip())
            i += 1
            continue

        m = re.match(r'^[-*+]\s+(.*)', line)
        if m:
            if list_items and list_ordered:
                flush_list()
            list_ordered = False
            list_items.append(m.group(1).strip())
            i += 1
            continue

        if not line.strip():
            flush_list()
            i += 1
            continue

        flush_list()
        para = [line]
        i += 1
        while i < len(lines) and lines[i].strip():
            para.append(lines[i])
            i += 1
        append_text(root, " ".join(para))

    flush_list()
    return root


def from_docx(path: Path) -> ET.Element:
    try:
        import docx
    except ImportError:
        sys.exit("Missing dependency: pip install python-docx")

    doc = docx.Document(path)
    root = make_doclang_root()
    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            continue
        style = para.style.name if para.style else ""
        if style.startswith("Heading"):
            try:
                level = int(style.split()[-1])
            except ValueError:
                level = 1
            append_heading(root, text, level)
        else:
            append_text(root, text)
    return root


def from_pdf(path: Path) -> ET.Element:
    try:
        import pdfplumber
    except ImportError:
        sys.exit("Missing dependency: pip install pdfplumber")

    root = make_doclang_root()
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            page_text = page.extract_text()
            if not page_text:
                continue
            for line in page_text.splitlines():
                line = line.strip()
                if line:
                    append_text(root, line)
    return root


# ---------------------------------------------------------------------------
# FROM doclang
# ---------------------------------------------------------------------------

def doclang_to_markdown(root: ET.Element) -> str:
    lines: list[str] = []
    for el in root:
        tag = el.tag
        text = (el.text or "").strip()

        if tag == "heading":
            level = int(el.get("level", "1"))
            lines.append(f"{'#' * level} {text}\n")

        elif tag == "text":
            lines.append(f"{text}\n")

        elif tag == "list":
            ordered = el.get("class") == "ordered"
            items = []
            for child in el:
                if child.tag == "text":
                    items.append((child.text or "").strip())
            for idx, item in enumerate(items, 1):
                prefix = f"{idx}." if ordered else "-"
                lines.append(f"{prefix} {item}")
            lines.append("")

        elif tag == "code":
            lang = ""
            content = ""
            for child in el:
                if child.tag == "label":
                    lang = child.get("value", "")
                elif child.tag == "content":
                    content = (child.text or "").strip()
            lines.append(f"```{lang}\n{content}\n```\n")

        elif tag == "formula":
            lines.append(f"$${text}$$\n")

    return "\n".join(lines)


def doclang_to_docx(root: ET.Element, out_path: Path):
    try:
        from docx import Document
        from docx.shared import Pt
    except ImportError:
        sys.exit("Missing dependency: pip install python-docx")

    doc = Document()
    for el in root:
        tag = el.tag
        text = (el.text or "").strip()

        if tag == "heading":
            level = int(el.get("level", "1"))
            doc.add_heading(text, level=level)

        elif tag == "text":
            doc.add_paragraph(text)

        elif tag == "list":
            ordered = el.get("class") == "ordered"
            style = "List Number" if ordered else "List Bullet"
            for child in el:
                if child.tag == "text":
                    doc.add_paragraph((child.text or "").strip(), style=style)

        elif tag == "code":
            content = ""
            for child in el:
                if child.tag == "content":
                    content = (child.text or "").strip()
            p = doc.add_paragraph(content, style="No Spacing")
            p.runs[0].font.name = "Courier New"
            p.runs[0].font.size = Pt(10)

        elif tag == "formula":
            doc.add_paragraph(f"$${text}$$")

    doc.save(out_path)


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="Convert between DocLang (.dclg.xml) and DOCX/PDF/Markdown",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )
    parser.add_argument("input", help="Input file")
    parser.add_argument("-o", "--output", help="Output file path")
    parser.add_argument(
        "--to",
        choices=["doclang", "md", "docx"],
        help="Output format (auto-detected if omitted)",
    )
    args = parser.parse_args()

    src = Path(args.input)
    if not src.exists():
        sys.exit(f"File not found: {src}")

    suffix = src.suffix.lower()
    is_doclang_input = suffix == ".xml" or src.name.endswith(".dclg.xml")

    # Determine direction
    if is_doclang_input:
        fmt = args.to or "md"  # default FROM doclang → markdown
        if fmt == "doclang":
            sys.exit("Input is already doclang. Choose --to md or --to docx.")

        tree = ET.parse(src)
        root = tree.getroot()

        if fmt == "md":
            out = Path(args.output) if args.output else src.with_suffix("").with_suffix(".md")
            out.write_text(doclang_to_markdown(root), encoding="utf-8")
        elif fmt == "docx":
            out = Path(args.output) if args.output else src.with_suffix("").with_suffix(".docx")
            doclang_to_docx(root, out)

    else:
        # TO doclang
        if args.to and args.to != "doclang":
            sys.exit(f"Cannot convert {suffix} directly to {args.to}. Convert to doclang first.")

        if suffix == ".md":
            doclang_root = from_markdown(src.read_text(encoding="utf-8"))
        elif suffix == ".docx":
            doclang_root = from_docx(src)
        elif suffix == ".pdf":
            doclang_root = from_pdf(src)
        else:
            sys.exit(f"Unsupported input format: {suffix}  (use .md, .docx, .pdf, or .dclg.xml)")

        out = Path(args.output) if args.output else src.with_suffix("").with_suffix(".dclg.xml")
        out.write_text(prettify(doclang_root), encoding="utf-8")

    print(f"Written: {out}")


if __name__ == "__main__":
    main()
