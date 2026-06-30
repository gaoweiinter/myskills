# Company Template Reuse and Editability

Use this reference when a `.pptx` template is supplied or when the user says the deck must follow company style.

## Template-first behavior

- Open and inspect the template before creating slides.
- Keep page size, theme colors, fonts, master layouts, logo, footer, page numbers, and section-page conventions.
- Prefer existing title/content/section layouts.
- Avoid inventing a new visual identity unless explicitly requested.
- If the template includes sample slides, use them only as style references and remove sample content from the final deck.

## Recommended template inspection

Use:

```bash
python scripts/inspect_template.py company-template.pptx --out template_report.md
```

Review:

- Slide size.
- Available layouts and placeholder names.
- Common title/content positions.
- Existing sample slides and their visual language.

## Placeholder mapping

Map generated content to template regions:

- Cover title -> template title placeholder.
- Subtitle/date/audience -> subtitle or body placeholder.
- Page title -> title placeholder.
- BLUF and bullets -> upper body area.
- Diagram/image -> lower content area.
- Footer/page number -> leave template-managed when possible.

## Editability rules

Required editable elements:

- Slide titles.
- BLUF statements.
- Bullets.
- Table text.
- Timeline labels.
- Architecture component names.
- Process step labels.
- Decision asks.

Allowed image elements:

- Generated conceptual scenes.
- Abstract background or metaphor images.
- Screenshots.
- Complex illustrations where editability is not essential.

When using image-based visuals, overlay labels and callouts with native editable text boxes.

## Visual design guidance

For the user's default layout:

- Use top 40-48% for executive reading.
- Use bottom 45-55% for visual explanation.
- Leave enough white space around bottom visuals.
- Keep diagrams simple enough to read from a meeting room screen.
- Use no more than 5 major objects in a single diagram unless it is an appendix.

## Template asset strategy

If the user has a standard company template, store it as an asset in the skill package when allowed:

```text
assets/company-template.pptx
```

If no template is bundled, ask the user to upload the template for each deck that requires exact styling. Do not pretend to know company-specific branding without a template or explicit brand rules.
