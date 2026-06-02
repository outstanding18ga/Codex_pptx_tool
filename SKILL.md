---
name: pptx-tool
description: Read, inspect, summarize, answer questions about, and edit PowerPoint decks. Use for .pptx workflows involving slide text, text boxes, grouped shapes, and table cells; for legacy .ppt files, first convert/export to .pptx before using the bundled script.
---

# PowerPoint Workflow

Do not rely on generic file text extraction for PowerPoint decks. Start with the bundled script so text in shapes, groups, and tables is included.

## Read or Analyze

Run:

```bash
python "<skill-dir>/scripts/pptx_tool.py" read "<absolute-path-to-deck.pptx>"
```

Use the per-slide output as the primary source for summaries, question answering, search, comparison, or review.

If the file is `.ppt`, first convert or export it to `.pptx` with PowerPoint or LibreOffice, then run the script on the converted file.

## Edit Text

For exact text replacements in text boxes, auto shapes, grouped shapes, or table cells, write a new deck:

```bash
python "<skill-dir>/scripts/pptx_tool.py" replace "<input.pptx>" "<output.pptx>" "{\"old text\":\"new text\"}"
```

If shell quoting is awkward, put the replacements object in a `.json` file and pass that file path as the final argument.

Read the updated deck afterward to confirm the changed text appears on the intended slides. Preserve the original deck unless the user explicitly asks to overwrite it.

For format-sensitive decks, first apply the `pptx-format-preserver` workflow. The replacement helper is useful for simple exposed text, but whole-frame replacement can simplify rich formatting; prefer targeted run/table-cell edits when formatting hierarchy must be preserved.

For nontrivial copy edits, keep an edit log keyed by slide number and shape index, and preserve numeric claims, names, dates, hyperlinks, source labels, and existing claims unless the user explicitly asks to change them.

## Limits

- Replacement works on exposed text in `.pptx` shapes and tables; it cannot edit text baked into images, charts, SmartArt, embedded objects, or legacy `.ppt` files.
- Replacing a whole text frame may simplify rich text formatting inside that frame. For format-sensitive edits, inspect visually after editing.
- Major redesign or theme application is outside this helper's scope; use a controlled template/generation workflow instead.
- If a slide reports `[No readable text found]`, treat it as likely image-rendered, embedded, or otherwise unavailable through `python-pptx`; use OCR or PowerPoint export when that text matters.
