#!/usr/bin/env python3
"""Inspect a PowerPoint template and summarize slide layouts/placeholders.

Usage:
    python inspect_template.py template.pptx --out template_report.md
"""

from __future__ import annotations

import argparse
import json
from pathlib import Path
from typing import Any

from pptx import Presentation

EMU_PER_INCH = 914400


def emu_to_in(value: int) -> float:
    return round(value / EMU_PER_INCH, 2)


def placeholder_type_name(shape: Any) -> str:
    try:
        return str(shape.placeholder_format.type).split(".")[-1]
    except Exception:
        return "unknown"


def inspect_template(path: Path) -> dict[str, Any]:
    prs = Presentation(str(path))
    layouts: list[dict[str, Any]] = []

    for idx, layout in enumerate(prs.slide_layouts):
        placeholders: list[dict[str, Any]] = []
        for shape in layout.shapes:
            if not getattr(shape, "is_placeholder", False):
                continue
            placeholders.append(
                {
                    "idx": shape.placeholder_format.idx,
                    "name": shape.name,
                    "type": placeholder_type_name(shape),
                    "left_in": emu_to_in(shape.left),
                    "top_in": emu_to_in(shape.top),
                    "width_in": emu_to_in(shape.width),
                    "height_in": emu_to_in(shape.height),
                }
            )
        layouts.append({"index": idx, "name": layout.name, "placeholders": placeholders})

    sample_slides: list[dict[str, Any]] = []
    for idx, slide in enumerate(prs.slides):
        texts: list[str] = []
        for shape in slide.shapes:
            if getattr(shape, "has_text_frame", False) and shape.text:
                text = " ".join(shape.text.split())
                if text:
                    texts.append(text[:160])
        sample_slides.append(
            {
                "index": idx + 1,
                "shape_count": len(slide.shapes),
                "text_snippets": texts[:8],
            }
        )

    return {
        "file": str(path),
        "slide_width_in": emu_to_in(prs.slide_width),
        "slide_height_in": emu_to_in(prs.slide_height),
        "slide_count": len(prs.slides),
        "layout_count": len(prs.slide_layouts),
        "layouts": layouts,
        "sample_slides": sample_slides,
    }


def to_markdown(report: dict[str, Any]) -> str:
    lines: list[str] = []
    lines.append(f"# PowerPoint Template Report")
    lines.append("")
    lines.append(f"- File: `{report['file']}`")
    lines.append(f"- Size: {report['slide_width_in']} x {report['slide_height_in']} inches")
    lines.append(f"- Existing slides: {report['slide_count']}")
    lines.append(f"- Layouts: {report['layout_count']}")
    lines.append("")
    lines.append("## Layouts and placeholders")
    lines.append("")
    for layout in report["layouts"]:
        lines.append(f"### Layout {layout['index']}: {layout['name']}")
        if not layout["placeholders"]:
            lines.append("")
            lines.append("No placeholders detected.")
            lines.append("")
            continue
        lines.append("")
        lines.append("| idx | name | type | left | top | width | height |")
        lines.append("|---:|---|---|---:|---:|---:|---:|")
        for ph in layout["placeholders"]:
            lines.append(
                "| {idx} | {name} | {type} | {left_in} | {top_in} | {width_in} | {height_in} |".format(
                    **ph
                )
            )
        lines.append("")

    if report["sample_slides"]:
        lines.append("## Existing slide text samples")
        lines.append("")
        for slide in report["sample_slides"]:
            lines.append(f"### Slide {slide['index']}")
            lines.append(f"- Shape count: {slide['shape_count']}")
            if slide["text_snippets"]:
                for snippet in slide["text_snippets"]:
                    lines.append(f"- Text: {snippet}")
            else:
                lines.append("- No text detected.")
            lines.append("")

    return "\n".join(lines)


def main() -> None:
    parser = argparse.ArgumentParser(description="Inspect a pptx template.")
    parser.add_argument("template", type=Path, help="Path to a .pptx template or sample deck.")
    parser.add_argument("--out", type=Path, help="Optional output path for a markdown report.")
    parser.add_argument("--json", action="store_true", help="Print JSON instead of markdown.")
    args = parser.parse_args()

    if not args.template.exists():
        raise SystemExit(f"Template not found: {args.template}")

    report = inspect_template(args.template)
    output = json.dumps(report, ensure_ascii=False, indent=2) if args.json else to_markdown(report)

    if args.out:
        args.out.write_text(output, encoding="utf-8")
        print(f"Wrote template report: {args.out}")
    else:
        print(output)


if __name__ == "__main__":
    main()
