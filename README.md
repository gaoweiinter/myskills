# myskills

Personal Codex skills and related utilities.

## Included skills

### `word-to-markdown`

Convert Microsoft Word `.docx` documents into clean Markdown while preserving reading order, headings, paragraphs, lists, tables, and business placeholders.

Use it for:

- Word contracts, reports, briefs, templates, and forms that need Markdown output.
- Chinese/English business documents where tables and placeholder tokens must stay readable.
- Deterministic DOCX-to-Markdown conversion without requiring `pandoc`.

Main files:

- `skills/word-to-markdown/SKILL.md`
- `skills/word-to-markdown/scripts/convert_docx_to_markdown.py`

### `executive-ppt-architect`

Create, structure, refine, and generate executive-facing PowerPoint decks for senior-management decision reviews.

Use it for:

- CTO, VP, GM staff, technology strategy, enterprise architecture, ERP, source-to-pay, AI implementation, roadmap, MVP validation, risk-control, and decision-review scenarios.
- Conclusion-first Chinese executive reporting with a top-text / bottom-visual slide structure.
- Editable `.pptx` outputs that reuse company templates and keep key text, diagrams, timelines, matrices, and labels editable in PowerPoint.

Main files:

- `skills/executive-ppt-architect/SKILL.md`
- `skills/executive-ppt-architect/references/`
- `skills/executive-ppt-architect/scripts/inspect_template.py`
- `skills/executive-ppt-architect/scripts/build_exec_deck.py`
- `skills/executive-ppt-architect/assets/`

## Repository layout

```text
skills/
  word-to-markdown/
    SKILL.md
    agents/
    scripts/
  executive-ppt-architect/
    SKILL.md
    agents/
    assets/
    references/
    scripts/
```

## Using these skills

Install or sync this repository into your Codex skills location, then ask Codex for the task directly. Codex will select the matching skill when the request fits the skill description.

Example prompts:

- "把这个 Word 合同转换成 Markdown，保留表格和占位符。"
- "帮我做一份面向总经理办公会的 AI 实施路线图 PPT，先给页面大纲。"
- "基于这个公司模板生成一版可编辑的高管汇报 PPT。"

## Maintenance notes

- Keep each skill self-contained under `skills/<skill-name>/`.
- Put reusable scripts in `scripts/`, reference material in `references/`, and optional templates or brand assets in `assets/`.
- Update this README whenever a new skill is added or an existing skill's purpose changes.
