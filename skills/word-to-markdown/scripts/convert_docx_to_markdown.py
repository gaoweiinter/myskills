#!/usr/bin/env python3
"""Convert a DOCX document body into readable Markdown.

The converter intentionally depends only on the Python standard library plus
lxml, which is commonly available in the Codex runtime. It reads the Word OOXML
package directly so it can work when pandoc and python-docx are unavailable.
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path
from zipfile import ZipFile

try:
    from lxml import etree
except Exception as exc:  # pragma: no cover - environment guard
    raise SystemExit("This converter requires lxml in the active Python environment.") from exc


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W_NS}


def w_attr(name: str) -> str:
    return f"{{{W_NS}}}{name}"


def load_xml(package: ZipFile, name: str):
    try:
        return etree.fromstring(package.read(name))
    except KeyError:
        return None


def load_style_names(package: ZipFile) -> dict[str, str]:
    styles = load_xml(package, "word/styles.xml")
    if styles is None:
        return {}
    result: dict[str, str] = {}
    for style in styles.xpath("//w:style", namespaces=NS):
        style_id = style.get(w_attr("styleId"))
        name = style.find("w:name", namespaces=NS)
        if style_id and name is not None:
            result[style_id] = name.get(w_attr("val")) or ""
    return result


def load_number_formats(package: ZipFile) -> dict[str, str]:
    numbering = load_xml(package, "word/numbering.xml")
    if numbering is None:
        return {}

    abstract_formats: dict[tuple[str, str], str] = {}
    for abstract in numbering.xpath("//w:abstractNum", namespaces=NS):
        abstract_id = abstract.get(w_attr("abstractNumId"))
        if abstract_id is None:
            continue
        for level in abstract.findall("w:lvl", namespaces=NS):
            ilvl = level.get(w_attr("ilvl")) or "0"
            num_fmt = level.find("w:numFmt", namespaces=NS)
            if num_fmt is not None:
                abstract_formats[(abstract_id, ilvl)] = num_fmt.get(w_attr("val")) or ""

    num_to_abstract: dict[str, str] = {}
    for num in numbering.xpath("//w:num", namespaces=NS):
        num_id = num.get(w_attr("numId"))
        abstract_id_el = num.find("w:abstractNumId", namespaces=NS)
        if num_id and abstract_id_el is not None:
            num_to_abstract[num_id] = abstract_id_el.get(w_attr("val")) or ""

    result: dict[str, str] = {}
    for num_id, abstract_id in num_to_abstract.items():
        result[num_id] = abstract_formats.get((abstract_id, "0"), "")
    return result


def paragraph_style(paragraph, style_names: dict[str, str]) -> tuple[str, str]:
    style = paragraph.find("w:pPr/w:pStyle", namespaces=NS)
    style_id = style.get(w_attr("val")) if style is not None else ""
    return style_id or "", style_names.get(style_id or "", "")


def paragraph_text(element) -> str:
    parts: list[str] = []
    for node in element.xpath(".//w:t | .//w:tab | .//w:br", namespaces=NS):
        tag = etree.QName(node).localname
        if tag == "t":
            parts.append(node.text or "")
        elif tag == "tab":
            parts.append(" ")
        elif tag == "br":
            parts.append("\n")
    lines = [" ".join(line.split()) for line in "".join(parts).splitlines()]
    return "\n".join(line for line in lines if line).strip()


def heading_level(style_id: str, style_name: str) -> int | None:
    candidates = [style_id, style_name]
    for value in candidates:
        normalized = value.strip().lower().replace(" ", "")
        match = re.fullmatch(r"(heading|标题)([1-6])", normalized)
        if match:
            return int(match.group(2))
    if style_id in {str(i) for i in range(1, 7)} and "heading" in style_name.lower():
        return int(style_id)
    return None


def list_marker(paragraph, style_id: str, style_name: str, num_formats: dict[str, str]) -> str | None:
    lowered = f"{style_id} {style_name}".lower()
    if "bullet" in lowered or "项目符号" in lowered:
        return "-"
    if "number" in lowered or "编号" in lowered:
        return "1."

    num_id_el = paragraph.find("w:pPr/w:numPr/w:numId", namespaces=NS)
    if num_id_el is None:
        return None
    num_id = num_id_el.get(w_attr("val")) or ""
    fmt = num_formats.get(num_id, "")
    if fmt in {"decimal", "decimalZero", "upperRoman", "lowerRoman", "upperLetter", "lowerLetter"}:
        return "1."
    return "-"


def escape_cell(text: str) -> str:
    text = text.replace("\\", "\\\\").replace("|", "\\|")
    return "<br>".join(part.strip() for part in text.split("\n") if part.strip())


def table_to_markdown(table) -> list[str]:
    rows: list[list[str]] = []
    for tr in table.findall("w:tr", namespaces=NS):
        cells: list[str] = []
        for tc in tr.findall("w:tc", namespaces=NS):
            cells.append(escape_cell(paragraph_text(tc)))
            grid_span = tc.find("w:tcPr/w:gridSpan", namespaces=NS)
            if grid_span is not None:
                try:
                    span = int(grid_span.get(w_attr("val")) or "1")
                except ValueError:
                    span = 1
                cells.extend([""] * max(0, span - 1))
        rows.append(cells)

    rows = [row for row in rows if any(cell.strip() for cell in row)]
    if not rows:
        return []
    width = max(len(row) for row in rows)
    rows = [row + [""] * (width - len(row)) for row in rows]

    lines = ["| " + " | ".join(rows[0]) + " |"]
    lines.append("| " + " | ".join(["---"] * width) + " |")
    for row in rows[1:]:
        lines.append("| " + " | ".join(row) + " |")
    return lines


def convert_docx(source: Path) -> str:
    with ZipFile(source) as package:
        document = load_xml(package, "word/document.xml")
        if document is None:
            raise ValueError("DOCX package does not contain word/document.xml")
        style_names = load_style_names(package)
        num_formats = load_number_formats(package)

    body = document.find("w:body", namespaces=NS)
    if body is None:
        return ""

    lines: list[str] = []
    saw_title = False
    maybe_subtitle = False
    heading_offset_after_title = 0

    for element in body:
        tag = etree.QName(element).localname
        if tag == "p":
            text = paragraph_text(element)
            if not text:
                continue
            style_id, style_name = paragraph_style(element, style_names)
            level = heading_level(style_id, style_name)

            if not saw_title:
                heading = level or 1
                lines.extend([f"{'#' * heading} {text}", ""])
                saw_title = True
                maybe_subtitle = level is None
                heading_offset_after_title = 1 if level is None else 0
                continue

            if maybe_subtitle and level is None and list_marker(element, style_id, style_name, num_formats) is None:
                lines.extend([f"> {text}", ""])
                maybe_subtitle = False
                continue
            maybe_subtitle = False

            if level:
                effective_level = min(level + heading_offset_after_title, 6)
                lines.extend([f"{'#' * effective_level} {text}", ""])
                continue

            marker = list_marker(element, style_id, style_name, num_formats)
            if marker:
                lines.append(f"{marker} {text}")
            else:
                lines.extend([text, ""])
        elif tag == "tbl":
            maybe_subtitle = False
            table_lines = table_to_markdown(element)
            if table_lines:
                lines.extend(table_lines)
                lines.append("")

    while lines and lines[-1] == "":
        lines.pop()
    return "\n".join(lines) + ("\n" if lines else "")


def main() -> int:
    parser = argparse.ArgumentParser(description="Convert a .docx file to Markdown.")
    parser.add_argument("source", type=Path, help="Path to the source .docx file")
    parser.add_argument("--out", type=Path, help="Path to write the generated .md file")
    args = parser.parse_args()

    if args.source.suffix.lower() != ".docx":
        parser.error("source must be a .docx file")
    if not args.source.exists():
        parser.error(f"source does not exist: {args.source}")

    output = args.out or Path.cwd() / f"{args.source.stem}.md"
    output.write_text(convert_docx(args.source), encoding="utf-8")
    print(output)
    return 0


if __name__ == "__main__":
    sys.exit(main())
