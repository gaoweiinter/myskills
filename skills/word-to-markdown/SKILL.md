---
name: word-to-markdown
description: Convert Microsoft Word `.docx` documents into clean Markdown while preserving reading order, headings, paragraphs, bullet/numbered lists, tables, and placeholder text. Use when a user asks to turn Word/DOCX content, templates, reports, briefs, contracts, or forms into Markdown, especially when table structure and Chinese/English business-document formatting should be retained.
---

# Word to Markdown

## Workflow

1. Confirm the source is a `.docx` file and choose an output path ending in `.md`.
2. Use the bundled converter first:

```bash
python3 scripts/convert_docx_to_markdown.py input.docx --out output.md
```

3. Inspect the generated Markdown with `sed`, `rg`, or another text viewer. Check that:
   - the first title became `# ...`;
   - Word heading levels became Markdown headings;
   - tables have a header separator row and consistent column counts;
   - bullets/numbered items are not flattened into paragraphs;
   - placeholders such as `【字段】` remain unchanged.
4. If the document contains highly merged tables, images, text boxes, comments, tracked changes, footnotes, or headers/footers that matter, inspect the DOCX XML or render the document with the documents skill and manually add any important content that Markdown cannot represent.
5. Report the final `.md` path to the user and briefly note any known conversion limitations.

## Converter Behavior

The converter reads Word OOXML directly and does not require `pandoc` or `python-docx`. It uses `lxml` when available and falls back only if the local Python environment cannot import it.

It preserves:

- document order for body paragraphs and tables;
- title/subtitle pattern near the start of common business documents;
- Heading 1-6 styles as Markdown headings, shifting them down one level when an unstyled first paragraph has already been promoted to the document `#` title;
- bullet and numbered paragraphs from Word list styles or numbering properties;
- Markdown tables, including escaped pipe characters and `<br>` for multiline cell text;
- Chinese punctuation, full-width placeholders, and business template tokens.

Markdown cannot faithfully encode all Word layout semantics. For merged cells, continuation cells may become blank Markdown cells. For images, floating text boxes, page headers/footers, comments, and tracked changes, inspect manually when they are relevant to the user's requested output.

## Quality Bar

Prefer a faithful, readable Markdown document over a visually clever one. Do not invent content, normalize business placeholders, translate text, or summarize unless the user explicitly asks. Keep the output deterministic and close to the source document.

When the user provides only a Word file and no destination, write the Markdown next to the current workspace or in the current working directory using the source basename, not into the Downloads folder unless requested.
