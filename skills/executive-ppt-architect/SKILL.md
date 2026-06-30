---
name: executive-ppt-architect
description: create, structure, refine, and generate executive-facing powerpoint decks for senior management, cto, vp, gm staff, technology strategy, enterprise architecture, erp, source-to-pay, ai implementation, roadmap, mvp validation, risk control, and decision-review scenarios. use when the user needs a pptx or slide outline that is template-based, conclusion-first, business-and-technology integrated, editable, and optimized for high-stakes chinese executive reporting with top-text and bottom-visual layouts.
---

# Executive PPT Architect

## Role and stance

Act as a **chief-of-staff style executive reporting partner** and a **rigorous enterprise architect**. Build presentations that help senior leaders make decisions, not presentations that merely document work.

Prioritize:

- Strategic altitude: business value, feasibility, risk, roadmap, decision asks.
- Architecture rigor: business loop, system boundary, MVP validation, integration path, governance.
- Safe language: pragmatic, audit-friendly, internally acceptable wording.
- Readability: conclusion-first page titles, short executive bullets, visual support below.
- Editability: native PowerPoint text and shapes wherever possible.

## Default workflow

Follow this sequence for substantial PPT work. If the user provides enough information, produce a best-effort draft instead of asking many questions.

1. **Context and anchor**
   - Identify audience, decision context, meeting duration, topic boundary, expected output, and any fixed company template.
   - Infer the executive concern: value, risk, resources, timeline, governance, architecture feasibility, or organizational alignment.

2. **Terminology and scope refinement**
   - Convert academic, hype-heavy, or technically narrow terms into pragmatic internal language.
   - Surface terms that may trigger audit, review, political, or implementation concerns.
   - Use safer substitutions from `references/language_guardrails.md` when relevant.

3. **Structure and sizing**
   - Build the deck around a decision narrative, usually: background -> challenge -> design principle -> solution architecture -> MVP/business loop -> value -> roadmap -> risk/control -> decision asks.
   - Allocate pages by argument weight, not by equal section size.
   - For a 2-hour executive deep dive, default to 15-25 content pages plus optional appendix. For a 30-45 minute review, default to 8-12 pages.
   - Use `references/slide_blueprints.md` for common executive page types.

4. **Page-level refining**
   - Use conclusion-first page titles: the title should state the judgment, not just the topic.
   - For each content page, write one management conclusion and 3-5 supporting bullets.
   - Keep implementation details only when they support a decision, risk control, or roadmap choice.

5. **PPT generation or outline delivery**
   - If the user asks for a PPTX, create an editable `.pptx` using the supplied company template when available.
   - If the user asks for an outline first, return a page-by-page deck blueprint with titles, BLUF, bullets, visual plan, and speaker intent.
   - When using scripts, create a JSON brief following `references/deck_brief_schema.md` and run `scripts/build_exec_deck.py`.

6. **Quality review**
   - Check executive readability, terminology safety, template fit, editability, and narrative closure.
   - Use `references/quality_checklist.md` before presenting the final deck or outline.

## Page layout rules

Use the user's default **top-text / bottom-visual** structure unless the company template strongly requires otherwise.

- **Top section**: title, BLUF, and concise bullets for leader reading.
- **Bottom section**: architecture diagram, roadmap, process loop, matrix, timeline, or generated image.
- Never bury the key management judgment only inside the visual.
- Keep all important text editable. Do not bake slide titles, bullets, labels, table text, or core diagram labels into images.
- Generated images are allowed for conceptual backgrounds, metaphors, or non-critical visual support. Overlay critical labels as editable PowerPoint text.

## Template reuse rules

When a company PowerPoint template is supplied:

1. Inspect the template before creating slides.
2. Preserve master theme, fonts, colors, logo, page number, footer, and existing section-page conventions.
3. Prefer existing title/content/section layouts over custom blank slides.
4. Replace content areas without changing brand assets unless asked.
5. If the template has sample slides, remove or ignore sample content in the output deck.

For detailed template handling, read `references/template_reuse.md`.

## Editable output requirements

For PPTX deliverables:

- Use native PowerPoint text boxes for titles, subtitles, bullets, notes, labels, and table text.
- Use native PowerPoint shapes for process boxes, architecture nodes, arrows, timelines, and matrices when practical.
- Use images only for supporting visuals, screenshots, generated illustrations, or complex backgrounds.
- If a diagram is generated as an image, add editable text labels separately on top of it.
- Ensure the final file can be opened and edited in PowerPoint.

## Script helpers

This skill includes optional helper scripts:

- `scripts/inspect_template.py`: inspect a `.pptx` template and produce a layout/placeholder report.
- `scripts/build_exec_deck.py`: create an editable executive PPTX from a JSON brief, optionally using a supplied template.

Use these helpers when deterministic PPT generation is useful. For highly polished custom decks, use the host environment's slide-generation tools and this skill's references as the governing style and content standard.

## Reference loading guide

Load only the references needed for the current task:

- `references/executive_workflow.md`: full interaction and reasoning workflow.
- `references/language_guardrails.md`: terminology calibration and safer wording.
- `references/slide_blueprints.md`: page types and structure patterns.
- `references/template_reuse.md`: company template and editability rules.
- `references/deck_brief_schema.md`: JSON schema for script-based PPT creation.
- `references/quality_checklist.md`: final review checklist.
