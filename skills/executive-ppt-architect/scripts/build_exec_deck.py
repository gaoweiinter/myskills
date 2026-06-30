#!/usr/bin/env python3
"""Build an editable executive PowerPoint deck from a JSON brief.

The generated deck uses native PowerPoint text boxes and simple editable shapes.
It can optionally reuse a supplied company .pptx template to preserve theme/master.

Usage:
    python build_exec_deck.py brief.json --template company-template.pptx --output output.pptx
    python build_exec_deck.py brief.json --output output.pptx
"""

from __future__ import annotations

import argparse
import json
from pathlib import Path
from typing import Any, Iterable

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

DEFAULT_FONT = "Microsoft YaHei"
TITLE_COLOR = RGBColor(30, 30, 30)
BODY_COLOR = RGBColor(45, 45, 45)
ACCENT_COLOR = RGBColor(80, 80, 80)
LIGHT_FILL = RGBColor(242, 244, 247)
WHITE = RGBColor(255, 255, 255)
DARK_FILL = RGBColor(55, 65, 81)
LINE_COLOR = RGBColor(180, 185, 192)


def load_json(path: Path) -> dict[str, Any]:
    with path.open("r", encoding="utf-8") as f:
        data = json.load(f)
    if not isinstance(data, dict):
        raise ValueError("Brief JSON must be an object.")
    if "slides" not in data or not isinstance(data["slides"], list):
        raise ValueError("Brief JSON must include a 'slides' list.")
    return data


def clear_slides(prs: Presentation) -> None:
    """Remove existing sample slides while keeping template masters/layouts."""
    slide_id_list = prs.slides._sldIdLst  # pylint: disable=protected-access
    for slide_id in list(slide_id_list):
        rel_id = slide_id.rId
        prs.part.drop_rel(rel_id)
        slide_id_list.remove(slide_id)


def set_run_font(run: Any, size: float, bold: bool = False, color: RGBColor | None = None) -> None:
    run.font.name = DEFAULT_FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    if color is not None:
        run.font.color.rgb = color


def add_textbox(
    slide: Any,
    left: int,
    top: int,
    width: int,
    height: int,
    text: str,
    size: float,
    bold: bool = False,
    color: RGBColor | None = BODY_COLOR,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    valign: MSO_ANCHOR = MSO_ANCHOR.TOP,
) -> Any:
    shape = slide.shapes.add_textbox(left, top, width, height)
    tf = shape.text_frame
    tf.clear()
    tf.margin_left = Inches(0.05)
    tf.margin_right = Inches(0.05)
    tf.margin_top = Inches(0.03)
    tf.margin_bottom = Inches(0.03)
    tf.word_wrap = True
    tf.vertical_anchor = valign
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text or ""
    set_run_font(run, size=size, bold=bold, color=color)
    return shape


def add_bullets(slide: Any, left: int, top: int, width: int, height: int, bullets: Iterable[str]) -> Any:
    shape = slide.shapes.add_textbox(left, top, width, height)
    tf = shape.text_frame
    tf.clear()
    tf.margin_left = Inches(0.1)
    tf.margin_right = Inches(0.05)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    tf.word_wrap = True
    bullet_list = [str(item) for item in bullets if str(item).strip()]
    if not bullet_list:
        bullet_list = [""]
    for idx, item in enumerate(bullet_list):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.text = item
        p.level = 0
        p.space_after = Pt(4)
        p.font.name = DEFAULT_FONT
        p.font.size = Pt(14)
        p.font.color.rgb = BODY_COLOR
    return shape


def add_shape_text(
    slide: Any,
    shape_type: Any,
    left: int,
    top: int,
    width: int,
    height: int,
    text: str,
    fill: RGBColor = LIGHT_FILL,
    line: RGBColor = LINE_COLOR,
    font_size: float = 12,
    bold: bool = False,
    font_color: RGBColor = BODY_COLOR,
) -> Any:
    shape = slide.shapes.add_shape(shape_type, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    shape.line.color.rgb = line
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(0.07)
    tf.margin_right = Inches(0.07)
    tf.margin_top = Inches(0.04)
    tf.margin_bottom = Inches(0.04)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = text
    set_run_font(run, size=font_size, bold=bold, color=font_color)
    return shape


def blank_layout(prs: Presentation) -> Any:
    for layout in prs.slide_layouts:
        if "blank" in layout.name.lower() or "空白" in layout.name:
            return layout
    return prs.slide_layouts[min(6, len(prs.slide_layouts) - 1)]


def add_cover(prs: Presentation, brief: dict[str, Any]) -> None:
    slide = prs.slides.add_slide(blank_layout(prs))
    sw, sh = prs.slide_width, prs.slide_height
    add_textbox(
        slide,
        int(sw * 0.08),
        int(sh * 0.24),
        int(sw * 0.84),
        int(sh * 0.18),
        str(brief.get("title", "executive presentation")),
        size=30,
        bold=True,
        color=TITLE_COLOR,
    )
    subtitle = str(brief.get("subtitle", ""))
    if subtitle:
        add_textbox(slide, int(sw * 0.08), int(sh * 0.44), int(sw * 0.75), int(sh * 0.08), subtitle, size=16)
    meta_parts = [str(brief.get(key, "")) for key in ("audience", "date", "owner") if brief.get(key)]
    if meta_parts:
        add_textbox(
            slide,
            int(sw * 0.08),
            int(sh * 0.78),
            int(sw * 0.75),
            int(sh * 0.08),
            " | ".join(meta_parts),
            size=11,
            color=ACCENT_COLOR,
        )


def add_page_header(slide: Any, prs: Presentation, title: str, bluf: str, bullets: list[str]) -> None:
    sw, sh = prs.slide_width, prs.slide_height
    left = int(sw * 0.055)
    width = int(sw * 0.89)
    add_textbox(slide, left, int(sh * 0.045), width, int(sh * 0.09), title, size=20, bold=True, color=TITLE_COLOR)
    if bluf:
        add_textbox(slide, left, int(sh * 0.145), width, int(sh * 0.075), bluf, size=13.5, bold=True, color=BODY_COLOR)
        bullet_top = int(sh * 0.235)
    else:
        bullet_top = int(sh * 0.16)
    add_bullets(slide, left, bullet_top, width, int(sh * 0.17), bullets)
    line = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, left, int(sh * 0.39), width, int(sh * 0.003))
    line.fill.solid()
    line.fill.fore_color.rgb = LINE_COLOR
    line.line.fill.background()


def visual_area(prs: Presentation) -> tuple[int, int, int, int]:
    sw, sh = prs.slide_width, prs.slide_height
    return int(sw * 0.075), int(sh * 0.44), int(sw * 0.85), int(sh * 0.46)


def add_process_visual(slide: Any, prs: Presentation, items: list[str]) -> None:
    left, top, width, height = visual_area(prs)
    if not items:
        items = ["step 1", "step 2", "step 3"]
    max_items = min(len(items), 8)
    items = items[:max_items]
    gap = int(width * 0.015)
    arrow_w = int(width * 0.035) if len(items) > 1 else 0
    box_w = int((width - gap * (len(items) - 1) - arrow_w * (len(items) - 1)) / len(items))
    box_h = int(height * 0.33)
    y = top + int(height * 0.32)
    x = left
    for idx, item in enumerate(items):
        add_shape_text(slide, MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, x, y, box_w, box_h, item, font_size=12, bold=True)
        x += box_w
        if idx < len(items) - 1:
            x += gap
            add_shape_text(slide, MSO_AUTO_SHAPE_TYPE.RIGHT_ARROW, x, y + int(box_h * 0.25), arrow_w, int(box_h * 0.5), "", fill=WHITE)
            x += arrow_w + gap


def add_timeline_visual(slide: Any, prs: Presentation, items: list[str]) -> None:
    left, top, width, height = visual_area(prs)
    if not items:
        items = ["phase 1", "phase 2", "phase 3"]
    items = items[:6]
    line_y = top + int(height * 0.48)
    line = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, left, line_y, width, int(height * 0.018))
    line.fill.solid()
    line.fill.fore_color.rgb = LINE_COLOR
    line.line.fill.background()
    gap = width // len(items)
    for idx, item in enumerate(items):
        cx = left + gap * idx + gap // 2
        add_shape_text(
            slide,
            MSO_AUTO_SHAPE_TYPE.OVAL,
            cx - int(height * 0.055),
            line_y - int(height * 0.05),
            int(height * 0.11),
            int(height * 0.11),
            str(idx + 1),
            fill=DARK_FILL,
            line=DARK_FILL,
            font_size=10,
            bold=True,
            font_color=WHITE,
        )
        add_shape_text(
            slide,
            MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE,
            cx - int(gap * 0.42),
            top + int(height * 0.62),
            int(gap * 0.84),
            int(height * 0.2),
            item,
            font_size=11,
        )


def add_architecture_visual(slide: Any, prs: Presentation, items: list[str]) -> None:
    left, top, width, height = visual_area(prs)
    if not items:
        items = ["business scenarios", "process orchestration", "data foundation", "application services", "governance"]
    items = items[:7]
    gap = int(height * 0.025)
    layer_h = int((height - gap * (len(items) - 1)) / len(items))
    for idx, item in enumerate(items):
        y = top + idx * (layer_h + gap)
        fill = LIGHT_FILL if idx % 2 == 0 else RGBColor(235, 238, 243)
        add_shape_text(slide, MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, left, y, width, layer_h, item, fill=fill, font_size=12.5, bold=True)


def add_matrix_visual(slide: Any, prs: Presentation, items: list[Any]) -> None:
    left, top, width, height = visual_area(prs)
    headers = ["维度", "管理含义", "控制点"]
    rows: list[list[str]] = []
    for item in items[:5]:
        if isinstance(item, dict):
            rows.append([str(item.get("dimension", "")), str(item.get("meaning", "")), str(item.get("control", ""))])
        elif isinstance(item, (list, tuple)):
            row = [str(x) for x in list(item)[:3]]
            rows.append(row + [""] * (3 - len(row)))
        else:
            rows.append([str(item), "", ""])
    if not rows:
        rows = [["value", "", ""], ["feasibility", "", ""], ["risk", "", ""]]
    table = slide.shapes.add_table(len(rows) + 1, 3, left, top, width, height).table
    for c, header in enumerate(headers):
        table.cell(0, c).text = header
    for r, row in enumerate(rows, start=1):
        for c, value in enumerate(row[:3]):
            table.cell(r, c).text = value
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.text_frame.paragraphs:
                paragraph.font.name = DEFAULT_FONT
                paragraph.font.size = Pt(10.5)


def add_cards_visual(slide: Any, prs: Presentation, items: list[str]) -> None:
    left, top, width, height = visual_area(prs)
    if not items:
        items = ["value", "feasibility", "risk control"]
    items = items[:6]
    cols = 3 if len(items) > 3 else len(items)
    rows = (len(items) + cols - 1) // cols
    gap_x = int(width * 0.025)
    gap_y = int(height * 0.08)
    card_w = int((width - gap_x * (cols - 1)) / cols)
    card_h = int((height - gap_y * (rows - 1)) / rows)
    for idx, item in enumerate(items):
        r, c = divmod(idx, cols)
        x = left + c * (card_w + gap_x)
        y = top + r * (card_h + gap_y)
        add_shape_text(slide, MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, x, y, card_w, card_h, item, font_size=12.5, bold=True)


def add_image_visual(slide: Any, prs: Presentation, image_path: str) -> None:
    path = Path(image_path)
    if not path.exists():
        add_cards_visual(slide, prs, [f"image not found: {image_path}"])
        return
    left, top, width, height = visual_area(prs)
    slide.shapes.add_picture(str(path), left, top, width=width, height=height)


def add_visual(slide: Any, prs: Presentation, slide_spec: dict[str, Any]) -> None:
    image_path = slide_spec.get("image_path")
    visual_type = str(slide_spec.get("visual_type", "cards")).lower()
    items = slide_spec.get("visual_items", [])
    if image_path or visual_type == "image":
        if image_path:
            add_image_visual(slide, prs, str(image_path))
        else:
            add_cards_visual(slide, prs, ["image placeholder"])
    elif visual_type == "process":
        add_process_visual(slide, prs, [str(x) for x in items])
    elif visual_type == "timeline":
        add_timeline_visual(slide, prs, [str(x) for x in items])
    elif visual_type == "architecture":
        add_architecture_visual(slide, prs, [str(x) for x in items])
    elif visual_type == "matrix":
        add_matrix_visual(slide, prs, items)
    elif visual_type == "blank":
        return
    else:
        add_cards_visual(slide, prs, [str(x) for x in items])


def add_notes(slide: Any, text: str) -> None:
    if not text:
        return
    try:
        notes = slide.notes_slide.notes_text_frame
        notes.text = text
    except Exception:
        return


def add_content_slide(prs: Presentation, slide_spec: dict[str, Any]) -> None:
    slide = prs.slides.add_slide(blank_layout(prs))
    title = str(slide_spec.get("title", "untitled"))
    bluf = str(slide_spec.get("bluf", ""))
    bullets = [str(item) for item in slide_spec.get("bullets", [])]
    add_page_header(slide, prs, title, bluf, bullets)
    add_visual(slide, prs, slide_spec)
    add_notes(slide, str(slide_spec.get("speaker_intent", "")))


def build_deck(brief: dict[str, Any], output: Path, template: Path | None = None, keep_template_slides: bool = False) -> None:
    if template:
        if not template.exists():
            raise FileNotFoundError(f"Template not found: {template}")
        prs = Presentation(str(template))
        if not keep_template_slides:
            clear_slides(prs)
    else:
        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
        clear_slides(prs)

    add_cover(prs, brief)
    for slide_spec in brief.get("slides", []):
        if not isinstance(slide_spec, dict):
            continue
        add_content_slide(prs, slide_spec)

    output.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(output))


def main() -> None:
    parser = argparse.ArgumentParser(description="Build an editable executive pptx from a JSON brief.")
    parser.add_argument("brief", type=Path, help="Path to a deck brief JSON file.")
    parser.add_argument("--template", type=Path, help="Optional company template .pptx.")
    parser.add_argument("--output", type=Path, default=Path("executive_deck.pptx"), help="Output .pptx path.")
    parser.add_argument("--keep-template-slides", action="store_true", help="Keep existing slides from template/sample deck.")
    args = parser.parse_args()

    brief = load_json(args.brief)
    build_deck(brief, args.output, args.template, args.keep_template_slides)
    print(f"Wrote editable executive deck: {args.output}")


if __name__ == "__main__":
    main()
