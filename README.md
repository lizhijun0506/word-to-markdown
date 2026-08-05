# Word to Markdown

A Codex skill that converts uploaded Word `.docx` documents into Obsidian-compatible Markdown folders. It extracts embedded images into `attachments/` and conservatively preserves document structure and inline formatting.

## Install

Copy the skill directory into your local Codex skills directory:

```bash
cp -R word-to-markdown ~/.codex/skills/word-to-markdown
```

Start a new Codex session after installation.

## Prerequisites

- Python 3.8 or later
- No third-party Python packages, external services, API keys, Microsoft Word, LibreOffice, or network connection are required
- Write permission for the directory that will contain the conversion output

The converter works directly with the `.docx` file format (a ZIP-based OOXML package) using only the Python standard library. If you run the bundled converter manually, use `python3` on systems where `python` is unavailable.

## Heading detection

The converter uses native Word heading styles when they are available. Its fallback font-size detection assumes body text is `10.5pt` (Chinese 五号字) by default; paragraphs with a larger explicit font size can be converted to Markdown headings.

If your document uses a different body-text size, tell Codex the exact value when requesting the conversion. For example: “The body text is 12pt; use 12pt as the body baseline.” When running the converter manually, pass the same value explicitly:

```bash
python3 word-to-markdown/scripts/docx_to_markdown.py input.docx --body-size-pt 12
```

If a document has no native Word heading styles and the body-text size is unknown, determine that size before conversion to avoid misclassifying ordinary paragraphs as headings.

## Use

Ask Codex to convert a Word document, for example:

```text
Help me convert this Word document to Markdown and export its images.
```

The default result is an unpacked folder containing the Markdown file and an `attachments/` directory for extracted images.

## Contents

- `word-to-markdown/SKILL.md` — skill instructions and conversion rules
- `word-to-markdown/scripts/docx_to_markdown.py` — bundled converter

## License

This project is licensed under the [MIT License](LICENSE).
