---
name: "doc-bilingual-converter"
description: "Translates documents (PPT/PDF/Word) bidirectionally between Chinese and English (zh↔en) while preserving original layout, formatting, fonts, and embedded objects (tables/images). Invoke when user asks to translate/convert document text between languages, switch PPT/PDF/Word content from Chinese to English or English to Chinese, or perform bilingual document conversion with layout preservation."
---

# Document Bilingual Converter

This skill translates documents (PPT, PDF, Word) **bidirectionally** between Chinese and English (zh↔en) while **strictly preserving** the original layout, formatting, fonts, colors, and embedded objects (tables, images, OLE objects).

## Supported Translation Directions

| Direction | Source | Target | Example |
|-----------|--------|--------|---------|
| Chinese → English | zh | en | 中文PPT → English PPT |
| English → Chinese | en | zh | English PPT → 中文PPT |

The AI auto-detects the source language and target language from user request. User can also specify explicitly.

## Translation Engine

**No hardcoded glossary.** All translation is done by the AI/LLM invoking this skill.

- **AI-driven mode** (recommended): The AI extracts all source text, translates it itself, then applies translations. No API key needed.
- **CLI mode** (human): Calls an OpenAI-compatible API via env vars `LLM_API_KEY`, `LLM_MODEL`, `LLM_API_URL`. Or uses a pre-made JSON file.

## When to Invoke

Trigger this skill when:
- User wants to translate a document (`.pptx`, `.pdf`, `.docx`) between Chinese and English
- User wants to convert PPT/PDF/Word content from Chinese to English (or vice versa) while keeping layout
- User mentions "translate PPT", "translate document", "中英转换", "文档翻译", "PPT转英文"
- User wants to batch-translate multiple documents while preserving formatting
- User asks to change document fonts during translation (e.g., apply Times New Roman to English text)

## Core Principles

1. **Layout Preservation First**: Never alter shape positions, sizes, colors, or structural elements. Only modify text content and optionally fonts.
2. **Run-Level Granularity**: For PPT, translate at the `run` level (not paragraph) to preserve per-run formatting (font, size, bold, color).
3. **Embedded Object Support**: Handle embedded tables (OLE objects), EMF preview images, and grouped shapes recursively.
4. **LLM Translation**: AI translates all extracted text in batch. Preserve model numbers, brand names, and alphanumeric codes.
5. **Verification**: Always run post-translation verification to check for remaining source-language characters.

## AI-Driven Workflow (Recommended)

When the AI invokes this skill, follow this workflow:

### Step 1: Extract Source Text
```python
from doc_converter import DocumentConverter
converter = DocumentConverter("input.pptx")

# Chinese → English
texts = converter.extract_texts(source_lang="zh")

# English → Chinese
texts = converter.extract_texts(source_lang="en")

# Auto-detect (default: zh)
texts = converter.extract_texts()
# `texts` is a list of unique source-language strings that need translation
```

### Step 2: AI Translates (the AI does this directly, not via API)
The AI translates each text in `texts` and builds a `{source: target}` dictionary.
Guidelines for the AI:
- Preserve model numbers, product codes, and technical identifiers
- Preserve brand/company names (ask user if unsure)
- Keep technical terminology accurate and consistent
- Ask user about elements to preserve (logos, slogans, certificates)
- For en→zh: use simplified Chinese (简体中文) by default unless user specifies traditional

### Step 3: Apply Translations
```python
converter.apply_translations(translations)  # {source: target} dict
```

### Step 4: Fix Layout (PPT)
```python
converter.fix_layout()  # SHAPE_TO_FIT_TEXT -> TEXT_TO_FIT_SHAPE, enable word_wrap
```

### Step 5: Apply Font (Optional)
```python
# zh→en: apply English font (e.g. Times New Roman)
converter.apply_font("Times New Roman", target_lang="en")

# en→zh: apply Chinese font (e.g. 宋体 or 微软雅黑)
converter.apply_font("微软雅黑", target_lang="zh")

# PPT: start from slide 3
converter.apply_font("Times New Roman", start_slide=3, target_lang="en")
```

### Step 6: Process OLE Tables (PPT with embedded Excel)
```python
# Pass same translations dict; font depends on target language
target_font = "Times New Roman" if target_lang == "en" else "微软雅黑"
converter.process_ole_tables(translations, font_name=target_font)
```

### Step 7: Save & Verify
```python
converter.save("output_EN.pptx")   # or output_CN.pptx for en→zh
result = converter.verify(source_lang="zh")  # or "en" for en→zh
# result["count"] should be 0 if all translated
```

## Human CLI Workflow

```bash
# Chinese → English (default)
python doc_converter.py input.pptx --source zh --target en --font "Times New Roman"

# English → Chinese
python doc_converter.py input.pptx --source en --target zh --font "微软雅黑"

# Shortcuts: --source defaults to zh, --target defaults to en
python doc_converter.py input.pptx --font "Times New Roman"    # zh→en
python doc_converter.py input.pptx --source en --target zh     # en→zh

# Extract texts only (for AI to translate)
python doc_converter.py input.pptx --extract-only --source zh > texts.json
python doc_converter.py input.docx --extract-only --source en > texts.json

# Apply pre-made translations (JSON file)
python doc_converter.py input.pptx --translations trans.json --font "Times New Roman"

# Word document (both directions)
python doc_converter.py input.docx --source zh --target en
python doc_converter.py input.docx --source en --target zh

# PDF (both directions)
python doc_converter.py input.pdf --source zh --target en
python doc_converter.py input.pdf --source en --target zh
```

### Environment Variables (CLI mode)
```bash
export LLM_API_KEY="your-api-key"
export LLM_MODEL="gpt-4o"
export LLM_API_URL="https://api.openai.com/v1/chat/completions"  # optional
```

## User Preferences (ask on first use)

1. **Translation direction**: zh→en (default) or en→zh. Detect from user request:
   - "翻译成英文" / "translate to English" → zh→en
   - "翻译成中文" / "translate to Chinese" → en→zh
2. **Target font**: 
   - zh→en: Default "Times New Roman" for English (ask user)
   - en→zh: Default "微软雅黑" or "宋体" for Chinese (ask user)
3. **Chinese variant** (en→zh only): Simplified (简体, default) vs Traditional (繁體)
4. **Preserve elements**: Ask which elements to keep in original language (logos, slogans, certificates)
5. **Translation context**: Ask for document context (e.g., product catalog, technical report, marketing material) to improve translation quality

## Technical Implementation

### File Structure
```
doc-bilingual-converter/
├── SKILL.md          # Skill description and workflow (OpenClaw / Claude Code / Trae compatible)
└── doc_converter.py  # Core library + CLI entry point
```

### Required Python Libraries
```bash
pip install python-pptx python-docx openpyxl olefile
pip install PyMuPDF  # optional, for PDF support
```

### Supported Formats

| Format | Translation | Layout | Embedded Objects | Notes |
|--------|------------|--------|------------------|-------|
| PPT (.pptx) | run-level (zh↔en) | full | OLE tables, EMF previews | Best supported |
| Word (.docx) | run-level (zh↔en) | full | tables | Headers/footers supported |
| PDF (.pdf) | span-level (zh↔en) | approximate | none | Coordinate-based, less precise |

### OLE Table Handling (PPT-specific)

Embedded Excel tables in PPT are stored as:
1. **OLE Object** (`oleObjectN.bin`) containing XLSX in a `Package` stream
2. **EMF preview image** (`imageN.emf`) shown when not editing

The `OLETableHandler` class:
- Extracts XLSX from OLE, translates cells, re-embeds
- Parses EMF binary records (EXTTEXTOUTW for text, CREATEFONT for fonts)
- Handles size changes (pad or rebuild OLE container)

## Output

- Save translated file with suffix: `originalname_EN.ext` (or `_CN` for reverse)
- Provide verification report:
  - Number of runs/cells translated
  - Any remaining source-language characters
  - Layout adjustments made
  - OLE/EMF modifications count

## Important Notes

- **Always work on a copy** of the original file
- **Ask user** about intentionally-preserved elements before translating
- **Verify** OLE container integrity after modification
- **Test** with a small sample first for large documents
