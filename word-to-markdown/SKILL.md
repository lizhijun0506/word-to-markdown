---
name: word-to-markdown
description: Convert uploaded Word .docx documents to Obsidian-compatible Markdown, extract embedded images into attachments/, preserve conservative Word structure including hyperlinks, bold, italic, underline-as-bold, strikethrough, highlighted text, and explicit text colors, and output an unpacked Markdown folder by default. Use when the user asks in Chinese or English to turn a Word document into Markdown, such as "帮我将这个word文档转成markdown", "把这个 .docx 转 markdown 并导出图片", or similar.
---

# Word 转 Markdown

## Workflow

1. Locate the user-provided `.docx` file.
2. Resolve the directory that contains this `SKILL.md` as `SKILL_DIR`. Do not hard-code a user-specific home directory or assume the current working directory is the skill directory.
3. Run the bundled converter first:

```bash
SKILL_DIR="/resolved/path/to/word-to-markdown"
python "$SKILL_DIR/scripts/docx_to_markdown.py" /path/to/input.docx
```

4. Return the generated folder as a clickable Markdown link so the user can open the folder directly from Codex. The default output is:
   - `{original-stem}_markdown/{original-stem}.md`
   - `{original-stem}_markdown/attachments/img_0001.ext`

Use `--output-dir /path/to/output_dir` only when the user requests a specific location. Use `--zip` only when the user explicitly requests a zip archive.

When reporting completion, include the folder link first, using an absolute local path in Markdown link syntax:

```markdown
[输出文件夹](</absolute/path/to/original-stem_markdown>)
```

## Conversion Rules

- Preserve the original document order. Do not summarize, rewrite, reorder sections, or aggressively infer structure.
- Do not use page screenshots, PDF conversion, or rendered document pages as images.
- Extract embedded image bytes from the DOCX package and reference them with relative Markdown paths like `![](attachments/img_0001.png)`.
- Keep images near the original run/paragraph position whenever the OOXML relationship exposes that position.
- Preserve Word paragraphs and blank-line relationships; do not split cross-line sentences or merge separate paragraphs.
- Preserve embedded hyperlinks as Markdown links, for example `[Link](https://...)`.
- Preserve both OOXML `w:hyperlink` elements and field-code hyperlinks expressed as `w:fldChar` plus `w:instrText` containing `HYPERLINK "..."` or `HYPERLINK \l "..."`.
- Preserve explicit bold runs with Markdown `**bold**` unless the paragraph is rendered as a Markdown heading.
- Convert explicit underline runs to Markdown bold `**underlined**`.
- Preserve explicit italic runs with Markdown `*italic*`.
- Preserve explicit strikethrough runs with Markdown `~~deleted~~`.
- Preserve explicit highlighted or shaded text with Obsidian/Markdown highlight syntax `==highlighted==`.
- Preserve explicit text colors with minimal HTML spans like `<span style="color:#cc0000">text</span>`. This is the only allowed HTML because standard Markdown has no color syntax.
- When adjacent runs share bold styling but an inner run also has color, merge them into one bold span such as `**text <span style="color:#cc0000">colored</span> text**` rather than emitting adjacent `****` boundaries.
- Prefer native Word heading styles. Map `Heading 1` to `#`, `Heading 2` to `##`, and so on.
- If native heading styles are absent, classify headings only by explicit paragraph font size greater than the body baseline (`10.5pt` by default). Map the largest size to `#`, next largest to `##`, and continue conservatively.
- Do not infer headings from keywords, short text, standalone lines, or bold formatting.
- Prefer native Word list structure from `word/numbering.xml`, `word/document.xml`, and `word/styles.xml`, especially `w:numPr`, `w:numId`, `w:ilvl`, and `w:pStyle`.
- Preserve numbered lists as numbered Markdown lists and bullets as bullet lists. Preserve nesting from `w:ilvl`.
- Treat `w:numFmt` and `w:lvlText` together: convert to numbered Markdown only when the numbering level has a real OOXML numbering template containing a placeholder such as `%1` or `%2`. If `w:numFmt` says `decimal` but `w:lvlText` is empty, missing, or contains no `%N` placeholder, treat it as ambiguous and preserve it conservatively as a bullet.
- Do not infer numbered lists from headings, surrounding context, business semantics, or paragraph text prefixes. Text such as `1.`, `1)`, `(1)`, `一、`, `①`, `A.`, `step1`, `stage1`, `option1`, `方案1`, or `画法1` must be treated as paragraph content unless OOXML list metadata explicitly identifies the paragraph as a numbered list.
- If no native list structure exists, restore bullets only when structural indentation or tabs are present. Do not create lists from content patterns.
- Convert obvious note markers only: `>> text` becomes `> text`; a full line containing only four or more tildes, such as `~~~~`, becomes `---`.
- Do not convert inline strikethrough markers such as `~~deleted~~` to separators; only full-line, tilde-only separators should become `---`.
- Keep output UTF-8, Obsidian-compatible, relative-path Markdown with no HTML except color spans.

## Verification

After conversion, inspect the generated Markdown and zip contents enough to confirm:

- The Markdown file exists and is named from the original file.
- `attachments/` contains the extracted images used in the Markdown.
- Image links are relative and point to files inside `attachments/`.
- No PDF pages, full-page screenshots, zip archive, or non-color HTML fragments were introduced.

If the result looks structurally wrong, inspect the DOCX OOXML first instead of adding content-based guessing.
