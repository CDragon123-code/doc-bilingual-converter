# 文档双语转换工具 | Document Bilingual Converter

> PPT / Word / PDF 中英文双向翻译，完整保留原始排版、格式和内嵌对象。  
> Bidirectional Chinese ↔ English translation for PPT / Word / PDF with full layout preservation.

---

## 📁 目录 | Contents

```
doc-bilingual-converter/
├── SKILL.md          # 技能说明与AI工作流 | Skill description and AI workflow
└── doc_converter.py  # 核心库 + 命令行入口 | Core library + CLI entry point

test_files/           # 放置测试文件 | Place test documents here
```

---

## ✨ 功能 | Features

| 功能 | Feature |
|------|---------|
| 中英文双向翻译 | Bidirectional: Chinese ↔ English (zh↔en) |
| 完整保留排版 | Layout Preservation: formatting, fonts, colors, positions |
| 内嵌对象处理 | Embedded Objects: OLE tables, EMF preview images |
| LLM 驱动翻译 | LLM Translation: no hardcoded glossary |
| 多格式支持 | Supported Formats: PPT (.pptx), Word (.docx), PDF (.pdf) |

---

## 🔧 环境配置 | Setup

### 1. 安装 Python 依赖 | Install Python Dependencies

```bash
pip install python-pptx python-docx openpyxl olefile
pip install PyMuPDF  # 可选 | optional, 用于PDF支持
```

### 2. 安装为 AI 技能 | Install as AI Skill

本技能兼容多个 AI 编程工具：

**OpenClaw** — 复制到 workspace 的 `skills/` 目录：
```
<workspace>/skills/doc-bilingual-converter/
```

**Claude Code / Trae IDE** — 复制到 `.trae/skills/` 或 `.claude/skills/`：
```
<your_project>/.trae/skills/doc-bilingual-converter/
<your_project>/.claude/skills/doc-bilingual-converter/
```

**Codex CLI** — 复制到 Codex 配置目录的 `skills/`：
```
~/.codex/skills/doc-bilingual-converter/
```

---

## 🚀 使用方式 | Usage

### 命令行 | CLI

```bash
# 中文 → 英文 | Chinese → English
python doc_converter.py input.pptx --source zh --target en --font "Times New Roman"

# 英文 → 中文 | English → Chinese
python doc_converter.py input.pptx --source en --target zh --font "微软雅黑"

# 仅提取文本（用于审阅）| Extract texts only
python doc_converter.py input.pptx --extract-only --source zh > texts.json
```

### AI 对话 | AI Prompt

安装为技能后，直接用自然语言对话：

- "翻译这个PPT成英文"
- "translate this document to Chinese"
- "把这个PDF翻译成中文，保留排版"

AI 会自动激活该技能。

---

## 📋 CLI 参数 | CLI Options

```
python doc_converter.py <input> [options]

Options:
  -o, --output PATH       输出文件路径 | Output file path
  --source LANG           源语言 zh/en（默认 zh）
  --target LANG           目标语言 zh/en（默认 en）
  --font "字体名"          翻译后应用的字体
  --start-slide N         PPT: 字体应用起始页（默认 1）
  --translations FILE     JSON 翻译映射文件
  --extract-only          仅提取文本，输出 JSON
```

---

## 🌐 环境变量（CLI 自动翻译模式）| Environment Variables

```bash
set LLM_API_KEY=***
set LLM_MODEL=gpt-4o
set LLM_API_URL=https://api.openai.com/v1/chat/completions
```
