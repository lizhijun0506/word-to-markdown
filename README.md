# Word to Markdown

A Codex skill that converts uploaded Word `.docx` documents into Obsidian-compatible Markdown folders. It extracts embedded images into `attachments/` and conservatively preserves document structure and inline formatting.

## Install

Copy the skill directory into your local Codex skills directory:

```bash
cp -R word-to-markdown ~/.codex/skills/word-to-markdown
```

Start a new Codex session after installation.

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
