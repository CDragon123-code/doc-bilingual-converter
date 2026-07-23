# Document Bilingual Converter - Project Archive

## Contents

```
doc-bilingual-converter/
├── SKILL.md          # Skill description and AI workflow
└── doc_converter.py  # Core library + CLI entry point

test_files/           # Place your test documents here
```

## Setup on Another Computer

### 1. Install Python Dependencies

```bash
pip install python-pptx python-docx openpyxl olefile
pip install PyMuPDF  # optional, for PDF support
```

### 2. Install the Skill (for AI coding assistants)

This skill is compatible with multiple AI coding tools:

**OpenClaw** — copy to `skills/` in your workspace:
```
<workspace>/skills/doc-bilingual-converter/
```

**Claude Code / Trae IDE** — copy to `.trae/skills/` or `.claude/skills/`:
```
<your_project>/.trae/skills/doc-bilingual-converter/
<your_project>/.claude/skills/doc-bilingual-converter/
```

**Codex CLI** — copy to `skills/` in your Codex home:
```
~/.codex/skills/doc-bilingual-converter/
```

### 3. Test with CLI (human use)

```bash
# Chinese -> English
python doc_converter.py input.pptx --source zh --target en --font "Times New Roman"

# English -> Chinese
python doc_converter.py input.pptx --source en --target zh --font "微软雅黑"

# Extract texts only (for review)
python doc_converter.py input.pptx --extract-only --source zh > texts.json
```

### 4. Test with AI

Once installed as a skill, just ask your AI coding assistant:
- "翻译这个PPT成英文" (translate PPT to English)
- "translate this document to Chinese"
- "把这个PDF翻译成中文"

The AI will auto-activate the skill.

## Features

- **Bidirectional**: Chinese ↔ English (zh↔en)
- **Layout Preservation**: Keeps original formatting, fonts, colors, positions
- **Embedded Objects**: Handles OLE tables, EMF preview images
- **LLM Translation**: No hardcoded glossary - AI translates all text
- **Supported Formats**: PPT (.pptx), Word (.docx), PDF (.pdf)

## CLI Options

```
python doc_converter.py <input> [options]

Options:
  -o, --output PATH       Output file path
  --source LANG           Source language (zh/en, default: zh)
  --target LANG           Target language (zh/en, default: en)
  --font "Font Name"      Apply font to translated text
  --start-slide N         PPT: start slide for font (default: 1)
  --translations FILE     JSON file with {source: target} translations
  --extract-only          Only extract texts and print as JSON
```

## Environment Variables (CLI auto-translate mode)

```bash
set LLM_API_KEY=***
set LLM_MODEL=gpt-4o
set LLM_API_URL=https://api.openai.com/v1/chat/completions
```
