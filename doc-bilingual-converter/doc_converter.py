# -*- coding: utf-8 -*-
"""
Document Bilingual Converter - Core Library
Supports PPT (.pptx), Word (.docx), PDF (.pdf) translation between Chinese and English
while preserving original layout, formatting, and embedded objects.

Translation engine: AI/LLM (no hardcoded glossary).
The AI invoking this skill acts as the translation engine.

Usage (AI-driven via Skill):
    Just ask the AI: "translate this document to English"
    The AI will activate the skill and handle translation.

Usage (human CLI):
    python doc_converter.py input.pptx --target en --font "Times New Roman"
    python doc_converter.py input.docx --target en
    python doc_converter.py input.pdf  --target en

Usage (programmatic):
    from doc_converter import DocumentConverter
    converter = DocumentConverter("input.pptx")
    translations = converter.extract_texts()         # collect all source text
    # ... get translations from LLM, then:
    converter.apply_translations(translations)        # apply LLM-provided translations
    converter.fix_layout()
    converter.apply_font("Times New Roman")
    converter.save("output_EN.pptx")
"""
import os
import re
import shutil
import struct
import zipfile
import io
import json
import argparse
from copy import copy
from typing import Optional, Dict, List, Tuple

# PPT
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import MSO_AUTO_SIZE
from pptx.util import Pt
# Word
from docx import Document as DocxDocument
# Excel (for embedded tables)
import openpyxl
from openpyxl.styles import Font
# OLE
import olefile

# PDF (optional)
try:
    import fitz  # PyMuPDF
    HAS_PDF = True
except ImportError:
    HAS_PDF = False


# ============================================================
# Language Detection Utilities
# ============================================================
def is_chinese(text: str) -> bool:
    """Check if text contains CJK characters."""
    if not text:
        return False
    for ch in text:
        if '\u4e00' <= ch <= '\u9fff':
            return True
    return False


def is_english(text: str) -> bool:
    """Check if text contains ASCII letters."""
    if not text:
        return False
    return bool(re.search(r'[A-Za-z]', text))


def has_target_lang(text: str, target: str) -> bool:
    """Check if text contains characters of the target language."""
    if target == "en":
        return is_english(text)
    elif target == "zh":
        return is_chinese(text)
    return False


def has_source_lang(text: str, source: str) -> bool:
    """Check if text contains characters of the source language."""
    if source == "zh":
        return is_chinese(text)
    elif source == "en":
        return is_english(text)
    return True


# ============================================================
# LLM Translation Interface
# ============================================================
# When the AI invokes this skill, the AI itself is the translation engine.
# The workflow is:
#   1. Extract all unique source-language text snippets
#   2. AI translates them (batch) and produces a {source: target} JSON map
#   3. apply_translations() uses that map to replace text in the document
#
# For CLI use (human), the script can call an OpenAI-compatible API:
#   set env vars: LLM_API_URL, LLM_API_KEY, LLM_MODEL
# Or pipe a JSON file: --translations translations.json


def llm_translate_batch(texts: List[str], source_lang: str, target_lang: str,
                        context: str = "") -> Dict[str, str]:
    """Translate a batch of texts via an OpenAI-compatible LLM API.

    Reads configuration from environment variables:
        LLM_API_URL   - API endpoint (default: https://api.openai.com/v1/chat/completions)
        LLM_API_KEY   - API key (required for CLI use)
        LLM_MODEL     - model name (default: gpt-4o)

    Returns: {source_text: translated_text}
    """
    import urllib.request

    api_url = os.environ.get("LLM_API_URL", "https://api.openai.com/v1/chat/completions")
    api_key = os.environ.get("LLM_API_KEY", "")
    model = os.environ.get("LLM_MODEL", "gpt-4o")

    if not api_key:
        raise RuntimeError(
            "LLM_API_KEY not set. For CLI use, set env vars LLM_API_KEY, LLM_MODEL, LLM_API_URL. "
            "For AI-driven use, the AI invoking this skill will translate directly."
        )

    # Build prompt
    lang_names = {"zh": "Chinese", "en": "English", "ja": "Japanese", "ko": "Korean"}
    src_name = lang_names.get(source_lang, source_lang)
    tgt_name = lang_names.get(target_lang, target_lang)

    system_prompt = (
        f"You are a professional technical translator. "
        f"Translate from {src_name} to {tgt_name}. "
        f"Preserve model numbers, brand names, and alphanumeric codes. "
        f"Keep technical terminology accurate and consistent. "
        f"Return a JSON object mapping each source text to its translation."
    )
    if context:
        system_prompt += f"\n\nContext: {context}"

    user_prompt = "Translate each text below. Return ONLY a JSON object {\"text\": \"translation\"}:\n\n"
    for i, text in enumerate(texts):
        user_prompt += f"{i+1}. {json.dumps(text, ensure_ascii=False)}\n"

    payload = json.dumps({
        "model": model,
        "messages": [
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_prompt}
        ],
        "temperature": 0.3,
        "response_format": {"type": "json_object"}
    }).encode('utf-8')

    req = urllib.request.Request(api_url, data=payload, method='POST')
    req.add_header('Content-Type', 'application/json')
    req.add_header('Authorization', f'Bearer {api_key}')

    with urllib.request.urlopen(req) as resp:
        result = json.loads(resp.read().decode('utf-8'))

    content = result['choices'][0]['message']['content']
    translations = json.loads(content)

    # Normalize: ensure all source texts are keys
    result_map = {}
    for text in texts:
        if text in translations:
            result_map[text] = translations[text]
        else:
            # Try finding by index or partial match
            result_map[text] = text  # fallback: no translation
    return result_map


# ============================================================
# PPT Converter
# ============================================================
class PPTConverter:
    """Handles PPT (.pptx) translation with layout preservation.

    No built-in glossary - all translation is done via LLM.
    Workflow: extract_texts() -> LLM translate -> apply_translations()
    """

    def __init__(self, filepath: str):
        self.filepath = filepath
        self.prs = Presentation(filepath)
        self.preserve_patterns: List[str] = []
        self.preserve_slides: List[int] = []
        self.stats = {"translated": 0, "skipped": 0, "font_changed": 0}

    def preserve_shape(self, shape_name: str):
        """Mark a shape name (or substring) to be preserved (not translated)."""
        self.preserve_patterns.append(shape_name)

    def preserve_slide(self, slide_num: int):
        """Mark a slide number to be preserved (1-based)."""
        self.preserve_slides.append(slide_num)

    def _should_skip(self, slide_idx: int, shape_name: str) -> bool:
        if slide_idx in self.preserve_slides:
            return True
        for pattern in self.preserve_patterns:
            if pattern in shape_name:
                return True
        return False

    def extract_texts(self, source_lang: str = "zh") -> List[str]:
        """Extract all unique source-language texts for batch translation.

        Returns a list of unique text strings that need translation.
        Send these to the LLM, then call apply_translations() with the result.
        """
        texts = set()
        for slide_idx, slide in enumerate(self.prs.slides, start=1):
            self._extract_walk(slide.shapes, slide_idx, source_lang, texts)
        return sorted(texts, key=len, reverse=True)

    def _extract_walk(self, shapes, slide_idx: int, source_lang: str, texts: set):
        for shape in shapes:
            if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
                self._extract_walk(shape.shapes, slide_idx, source_lang, texts)
            elif shape.has_text_frame:
                if self._should_skip(slide_idx, shape.name):
                    continue
                for para in shape.text_frame.paragraphs:
                    for run in para.runs:
                        if run.text and has_source_lang(run.text, source_lang):
                            texts.add(run.text)
            elif shape.has_table:
                if self._should_skip(slide_idx, shape.name):
                    continue
                for row in shape.table.rows:
                    for cell in row.cells:
                        for para in cell.text_frame.paragraphs:
                            for run in para.runs:
                                if run.text and has_source_lang(run.text, source_lang):
                                    texts.add(run.text)

    def apply_translations(self, translations: Dict[str, str]):
        """Apply LLM-provided translations to the document.

        Args:
            translations: {source_text: translated_text} mapping
        """
        for slide_idx, slide in enumerate(self.prs.slides, start=1):
            self._apply_walk(slide.shapes, slide_idx, translations)

    def _apply_walk(self, shapes, slide_idx: int, translations: Dict[str, str]):
        for shape in shapes:
            if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
                self._apply_walk(shape.shapes, slide_idx, translations)
            elif shape.has_text_frame:
                if self._should_skip(slide_idx, shape.name):
                    self.stats["skipped"] += 1
                    continue
                self._apply_to_tf(shape.text_frame, translations)
            elif shape.has_table:
                if self._should_skip(slide_idx, shape.name):
                    continue
                for row in shape.table.rows:
                    for cell in row.cells:
                        self._apply_to_tf(cell.text_frame, translations)

    def _apply_to_tf(self, tf, translations: Dict[str, str]):
        for para in tf.paragraphs:
            for run in para.runs:
                if run.text and run.text in translations:
                    new_text = translations[run.text]
                    if new_text != run.text:
                        run.text = new_text
                        self.stats["translated"] += 1

    def translate(self, target_lang: str = "en", source_lang: str = "zh"):
        """Full translate: extract -> LLM translate -> apply.

        For AI-driven use, prefer extract_texts() + apply_translations() separately
        so the AI can review/adjust translations before applying.
        """
        texts = self.extract_texts(source_lang)
        if not texts:
            return
        translations = llm_translate_batch(texts, source_lang, target_lang)
        self.apply_translations(translations)

    def fix_layout(self):
        """Adjust layout for translated text."""
        for slide in self.prs.slides:
            self._fix_layout_walk(slide.shapes)

    def _fix_layout_walk(self, shapes):
        for shape in shapes:
            if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
                self._fix_layout_walk(shape.shapes)
            elif shape.has_text_frame:
                tf = shape.text_frame
                try:
                    tf.word_wrap = True
                except Exception:
                    pass
                if tf.auto_size == MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT:
                    tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE

    def apply_font(self, font_name: str, start_slide: int = 1, target_lang: str = "en"):
        """Apply font to runs containing target-language text."""
        for slide_idx, slide in enumerate(self.prs.slides, start=1):
            if slide_idx < start_slide:
                continue
            self._apply_font_walk(slide.shapes, font_name, target_lang)

    def _apply_font_walk(self, shapes, font_name: str, target_lang: str):
        for shape in shapes:
            if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
                self._apply_font_walk(shape.shapes, font_name, target_lang)
            elif shape.has_text_frame:
                for para in shape.text_frame.paragraphs:
                    for run in para.runs:
                        if run.text and has_target_lang(run.text, target_lang):
                            run.font.name = font_name
                            self.stats["font_changed"] += 1
            elif shape.has_table:
                for row in shape.table.rows:
                    for cell in row.cells:
                        for para in cell.text_frame.paragraphs:
                            for run in para.runs:
                                if run.text and has_target_lang(run.text, target_lang):
                                    run.font.name = font_name

    def verify(self, source_lang: str = "zh") -> Dict:
        """Check for remaining source-language characters."""
        remaining = []
        for slide_idx, slide in enumerate(self.prs.slides, start=1):
            def check(shapes, sidx):
                for shape in shapes:
                    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
                        check(shape.shapes, sidx)
                    elif shape.has_text_frame:
                        for para in shape.text_frame.paragraphs:
                            for run in para.runs:
                                if run.text and has_source_lang(run.text, source_lang):
                                    remaining.append({"slide": sidx, "shape": shape.name, "text": run.text})
                    elif shape.has_table:
                        for row in shape.table.rows:
                            for cell in row.cells:
                                for para in cell.text_frame.paragraphs:
                                    for run in para.runs:
                                        if run.text and has_source_lang(run.text, source_lang):
                                            remaining.append({"slide": sidx, "shape": shape.name, "text": run.text})
            check(slide.shapes, slide_idx)
        return {"remaining": remaining, "count": len(remaining)}

    def save(self, filepath: str):
        self.prs.save(filepath)


# ============================================================
# Word Converter
# ============================================================
class WordConverter:
    """Handles Word (.docx) translation with formatting preservation."""

    def __init__(self, filepath: str):
        self.filepath = filepath
        self.doc = DocxDocument(filepath)
        self.preserve_patterns: List[str] = []
        self.stats = {"translated": 0, "font_changed": 0}

    def extract_texts(self, source_lang: str = "zh") -> List[str]:
        texts = set()
        for para in self.doc.paragraphs:
            for run in para.runs:
                if run.text and has_source_lang(run.text, source_lang):
                    texts.add(run.text)
        for table in self.doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for para in cell.paragraphs:
                        for run in para.runs:
                            if run.text and has_source_lang(run.text, source_lang):
                                texts.add(run.text)
        for section in self.doc.sections:
            for hf in [section.header, section.footer]:
                for para in hf.paragraphs:
                    for run in para.runs:
                        if run.text and has_source_lang(run.text, source_lang):
                            texts.add(run.text)
        return sorted(texts, key=len, reverse=True)

    def apply_translations(self, translations: Dict[str, str]):
        for para in self.doc.paragraphs:
            for run in para.runs:
                if run.text and run.text in translations:
                    run.text = translations[run.text]
                    self.stats["translated"] += 1
        for table in self.doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for para in cell.paragraphs:
                        for run in para.runs:
                            if run.text and run.text in translations:
                                run.text = translations[run.text]
                                self.stats["translated"] += 1
        for section in self.doc.sections:
            for hf in [section.header, section.footer]:
                for para in hf.paragraphs:
                    for run in para.runs:
                        if run.text and run.text in translations:
                            run.text = translations[run.text]

    def translate(self, target_lang: str = "en", source_lang: str = "zh"):
        texts = self.extract_texts(source_lang)
        if texts:
            translations = llm_translate_batch(texts, source_lang, target_lang)
            self.apply_translations(translations)

    def apply_font(self, font_name: str, target_lang: str = "en"):
        for para in self.doc.paragraphs:
            for run in para.runs:
                if run.text and has_target_lang(run.text, target_lang):
                    run.font.name = font_name
                    self.stats["font_changed"] += 1
        for table in self.doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for para in cell.paragraphs:
                        for run in para.runs:
                            if run.text and has_target_lang(run.text, target_lang):
                                run.font.name = font_name

    def save(self, filepath: str):
        self.doc.save(filepath)


# ============================================================
# PDF Converter
# ============================================================
class PDFConverter:
    """Handles PDF translation (coordinate-based, less precise)."""

    def __init__(self, filepath: str):
        if not HAS_PDF:
            raise ImportError("PyMuPDF (fitz) not installed. Run: pip install PyMuPDF")
        self.filepath = filepath
        self.doc = fitz.open(filepath)

    def extract_texts(self, source_lang: str = "zh") -> List[str]:
        texts = set()
        for page in self.doc:
            blocks = page.get_text("dict")
            for block in blocks.get("blocks", []):
                if "lines" not in block:
                    continue
                for line in block["lines"]:
                    for span in line.get("spans", []):
                        text = span.get("text", "")
                        if text and has_source_lang(text, source_lang):
                            texts.add(text)
        return sorted(texts, key=len, reverse=True)

    def apply_translations(self, translations: Dict[str, str]):
        for page in self.doc:
            blocks = page.get_text("dict")
            for block in blocks.get("blocks", []):
                if "lines" not in block:
                    continue
                for line in block["lines"]:
                    for span in line.get("spans", []):
                        text = span.get("text", "")
                        if text and text in translations:
                            new_text = translations[text]
                            if new_text != text:
                                rect = fitz.Rect(span["bbox"])
                                page.add_redact_annot(rect, fill=(1, 1, 1))
            page.apply_redactions()
            for block in blocks.get("blocks", []):
                if "lines" not in block:
                    continue
                for line in block["lines"]:
                    for span in line.get("spans", []):
                        text = span.get("text", "")
                        if text and text in translations:
                            new_text = translations[text]
                            if new_text != text:
                                rect = fitz.Rect(span["bbox"])
                                page.insert_text(
                                    fitz.Point(rect.x0, rect.y1), new_text,
                                    fontsize=span.get("size", 10), fontname="helv"
                                )

    def translate(self, target_lang: str = "en", source_lang: str = "zh"):
        texts = self.extract_texts(source_lang)
        if texts:
            translations = llm_translate_batch(texts, source_lang, target_lang)
            self.apply_translations(translations)

    def save(self, filepath: str):
        self.doc.save(filepath)


# ============================================================
# OLE Table Handler (PPT-specific)
# ============================================================
class OLETableHandler:
    """Handles embedded Excel OLE objects and EMF previews in PPT files."""

    EMR_EXTTEXTOUTW = 84
    EMR_CREATEFONTINDIRECTW = 97
    EMR_EOF = 14

    def __init__(self, pptx_path: str):
        self.pptx_path = pptx_path
        self.work_dir = pptx_path + "_ole_work"
        os.makedirs(self.work_dir, exist_ok=True)

    def process_all(self, translations: Dict[str, str], font_name: str = "Times New Roman"):
        """Process all OLE tables and EMF previews.

        Args:
            translations: {source: target} mapping from LLM
            font_name: font to apply to translated text
        """
        extract_dir = os.path.join(self.work_dir, "extracted")
        if os.path.exists(extract_dir):
            shutil.rmtree(extract_dir)
        tmp_zip = os.path.join(self.work_dir, "tmp.zip")
        shutil.copy2(self.pptx_path, tmp_zip)
        with zipfile.ZipFile(tmp_zip, 'r') as z:
            z.extractall(extract_dir)
        os.remove(tmp_zip)

        emb_dir = os.path.join(extract_dir, "ppt", "embeddings")
        media_dir = os.path.join(extract_dir, "ppt", "media")
        rels_dir = os.path.join(extract_dir, "ppt", "slides", "_rels")

        slide_map = self._find_ole_mappings(rels_dir)

        for slide_num, (ole_num, emf_num) in slide_map.items():
            ole_path = os.path.join(emb_dir, f"oleObject{ole_num}.bin")
            emf_path = os.path.join(media_dir, f"image{emf_num}.emf")
            if os.path.exists(ole_path):
                self._process_ole(ole_path, translations, font_name)
            if os.path.exists(emf_path):
                self._process_emf(emf_path, translations, font_name)

        tmp_out = self.pptx_path + ".tmp"
        with zipfile.ZipFile(tmp_out, 'w', zipfile.ZIP_DEFLATED) as zout:
            for root, dirs, files in os.walk(extract_dir):
                for fname in files:
                    fpath = os.path.join(root, fname)
                    arcname = os.path.relpath(fpath, extract_dir).replace(os.sep, '/')
                    zout.write(fpath, arcname)
        shutil.move(tmp_out, self.pptx_path)
        shutil.rmtree(self.work_dir)

    def _find_ole_mappings(self, rels_dir: str) -> Dict[int, Tuple[int, int]]:
        import glob
        mapping = {}
        for f in glob.glob(os.path.join(rels_dir, "slide*.xml.rels")):
            slide_num = int(re.search(r'slide(\d+)', os.path.basename(f)).group(1))
            with open(f, encoding='utf-8') as fh:
                content = fh.read()
            ole_m = re.search(r'oleObject(\d+)\.bin', content)
            emf_m = re.search(r'image(\d+)\.emf', content)
            if ole_m and emf_m:
                mapping[slide_num] = (int(ole_m.group(1)), int(emf_m.group(1)))
        return mapping

    def _process_ole(self, ole_path: str, translations: Dict[str, str], font_name: str):
        ole = olefile.OleFileIO(ole_path)
        pkg_data = ole.openstream('Package').read()
        old_size = len(pkg_data)
        ole.close()

        wb = openpyxl.load_workbook(io.BytesIO(pkg_data))
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value and str(cell.value) in translations:
                        cell.value = translations[str(cell.value)]
                    elif cell.value:
                        # Substring replacement for partial matches
                        s = str(cell.value)
                        new_s = s
                        changed = False
                        for src, tgt in sorted(translations.items(), key=lambda x: -len(x[0])):
                            if src in new_s:
                                new_s = new_s.replace(src, tgt)
                                changed = True
                        if changed:
                            cell.value = new_s
                    if cell.value and str(cell.value).strip():
                        old = cell.font
                        cell.font = Font(name=font_name, size=old.size, bold=old.bold,
                                         italic=old.italic, color=old.color)

        buf = io.BytesIO()
        wb.save(buf)
        new_data = buf.getvalue()

        if len(new_data) <= old_size:
            padded = new_data + b'\x00' * (old_size - len(new_data))
            ole = olefile.OleFileIO(ole_path, write_mode=True)
            ole.write_stream('Package', padded)
            ole.close()
        else:
            self._rebuild_ole(ole_path, new_data)

    def _process_emf(self, emf_path: str, translations: Dict[str, str], font_name: str):
        with open(emf_path, 'rb') as f:
            data = bytearray(f.read())

        new_data = bytearray()
        pos = 0
        while pos + 8 <= len(data):
            rtype, rsize = struct.unpack_from('<II', data, pos)
            if rsize < 8 or pos + rsize > len(data):
                break
            rec = bytes(data[pos:pos + rsize])

            if rtype == self.EMR_EXTTEXTOUTW:
                modified = self._modify_emf_text(rec, translations)
                new_data.extend(modified if modified else rec)
            elif rtype == self.EMR_CREATEFONTINDIRECTW:
                modified = self._modify_emf_font(rec, font_name)
                new_data.extend(modified if modified else rec)
            else:
                new_data.extend(rec)
            if rtype == self.EMR_EOF:
                break
            pos += rsize

        with open(emf_path, 'wb') as f:
            f.write(new_data)

    def _modify_emf_text(self, rec: bytes, translations: Dict[str, str]) -> Optional[bytes]:
        rsize = len(rec)
        nchars = struct.unpack_from('<I', rec, 44)[0]
        off_string = struct.unpack_from('<I', rec, 48)[0]
        off_dx = struct.unpack_from('<I', rec, 72)[0]
        if nchars == 0 or off_string == 0 or off_string + nchars * 2 > rsize:
            return None

        text_bytes = rec[off_string:off_string + nchars * 2]
        try:
            text = text_bytes.decode('utf-16-le')
        except UnicodeDecodeError:
            return None
        if not is_chinese(text):
            return None

        # Exact match or substring replacement
        new_text = translations.get(text, text)
        if new_text == text:
            for src, tgt in sorted(translations.items(), key=lambda x: -len(x[0])):
                if src in new_text:
                    new_text = new_text.replace(src, tgt)
        if new_text == text:
            return None

        new_nchars = len(new_text)
        new_str_bytes = new_text.encode('utf-16-le')
        while len(new_str_bytes) % 4 != 0:
            new_str_bytes += b'\x00'
        new_off_string = 76
        new_off_dx = new_off_string + len(new_str_bytes)

        avg_dx = 600
        if off_dx > 0 and off_dx + nchars * 4 <= rsize:
            old_dx = [struct.unpack_from('<i', rec, off_dx + i * 4)[0] for i in range(nchars)]
            if old_dx:
                avg_dx = max(sum(old_dx) // len(old_dx), 100)

        new_dx_bytes = b''.join(struct.pack('<i', avg_dx) for _ in range(new_nchars))
        while len(new_dx_bytes) % 4 != 0:
            new_dx_bytes += b'\x00'

        new_rec = bytearray(rec[:36])
        new_rec += rec[36:44]
        new_rec += struct.pack('<I', new_nchars)
        new_rec += struct.pack('<I', new_off_string)
        new_rec += rec[52:56]
        new_rec += rec[56:72]
        new_rec += struct.pack('<I', new_off_dx)
        while len(new_rec) < new_off_string:
            new_rec += b'\x00'
        new_rec += new_str_bytes
        while len(new_rec) < new_off_dx:
            new_rec += b'\x00'
        new_rec += new_dx_bytes
        while len(new_rec) % 4 != 0:
            new_rec += b'\x00'
        struct.pack_into('<I', new_rec, 4, len(new_rec))
        return bytes(new_rec)

    def _modify_emf_font(self, rec: bytes, font_name: str) -> Optional[bytes]:
        rsize = len(rec)
        face_offset = 36
        if face_offset + 64 > rsize:
            return None
        face_bytes = rec[face_offset:face_offset + 64]
        try:
            face_name = face_bytes.decode('utf-16-le').rstrip('\x00')
        except UnicodeDecodeError:
            return None
        if not face_name or face_name == font_name:
            return None
        new_rec = bytearray(rec)
        new_face = font_name.encode('utf-16-le').ljust(64, b'\x00')[:64]
        new_rec[face_offset:face_offset + 64] = new_face
        return bytes(new_rec)

    def _rebuild_ole(self, ole_path: str, package_data: bytes):
        ole = olefile.OleFileIO(ole_path)
        ole_data = ole.openstream('\x01Ole').read()
        objinfo_data = ole.openstream('\x03ObjInfo').read()
        ole.close()

        SECTOR = 512
        def ns(size): return (size + SECTOR - 1) // SECTOR if size > 0 else 0

        ole_sec = ns(len(ole_data))
        obj_sec = ns(len(objinfo_data))
        pkg_sec = ns(len(package_data))
        ole_start = 2
        obj_start = ole_start + ole_sec
        pkg_start = obj_start + obj_sec
        total = pkg_start + pkg_sec

        fat = [0xFFFFFFFF] * total
        fat[0] = 0xFFFFFFFD
        fat[1] = 0xFFFFFFFE
        for start, count in [(ole_start, ole_sec), (obj_start, obj_sec), (pkg_start, pkg_sec)]:
            for i in range(count):
                s = start + i
                fat[s] = s + 1 if i < count - 1 else 0xFFFFFFFE

        def mkentry(name, etype, start, size, child=0xFFFFFFFF, left=0xFFFFFFFF, right=0xFFFFFFFF):
            nb = name.encode('utf-16-le')
            e = bytearray(128)
            e[0:len(nb)] = nb
            struct.pack_into('<H', e, 64, len(nb) + 2)
            e[66] = etype
            e[67] = 1
            struct.pack_into('<I', e, 68, left)
            struct.pack_into('<I', e, 72, right)
            struct.pack_into('<I', e, 76, child)
            struct.pack_into('<I', e, 116, start)
            struct.pack_into('<I', e, 120, size)
            return e

        entries = [
            mkentry("Root Entry", 5, 0xFFFFFFFE, 0, child=1),
            mkentry("\x01Ole", 2, ole_start, len(ole_data), left=2, right=3),
            mkentry("\x03ObjInfo", 2, obj_start, len(objinfo_data)),
            mkentry("Package", 2, pkg_start, len(package_data)),
        ]

        result = bytearray(SECTOR)
        result[0:8] = b'\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1'
        struct.pack_into('<H', result, 24, 0x003E)
        struct.pack_into('<H', result, 26, 0x0003)
        struct.pack_into('<H', result, 28, 0xFFFE)
        struct.pack_into('<H', result, 30, 9)
        struct.pack_into('<H', result, 34, 6)
        struct.pack_into('<I', result, 44, 1)
        struct.pack_into('<I', result, 48, 1)
        struct.pack_into('<I', result, 56, 0)
        struct.pack_into('<I', result, 60, 0xFFFFFFFE)
        struct.pack_into('<I', result, 64, 0)
        struct.pack_into('<I', result, 68, 0xFFFFFFFE)
        struct.pack_into('<I', result, 72, 0)
        struct.pack_into('<I', result, 76, 0)
        for i in range(1, 109):
            struct.pack_into('<I', result, 76 + i * 4, 0xFFFFFFFF)

        fat_sec = bytearray(SECTOR)
        for i in range(min(len(fat), SECTOR // 4)):
            struct.pack_into('<I', fat_sec, i * 4, fat[i])
        result.extend(fat_sec)

        dir_sec = bytearray(SECTOR)
        for i, e in enumerate(entries):
            dir_sec[i * 128:(i + 1) * 128] = e
        result.extend(dir_sec)

        for data, count in [(ole_data, ole_sec), (objinfo_data, obj_sec), (package_data, pkg_sec)]:
            result.extend(data + b'\x00' * (count * SECTOR - len(data)))

        with open(ole_path, 'wb') as f:
            f.write(result)


# ============================================================
# Unified Document Converter
# ============================================================
class DocumentConverter:
    """
    Unified converter for PPT, Word, and PDF documents.
    No built-in glossary - uses LLM for all translations.

    AI-driven workflow (recommended):
        converter = DocumentConverter("input.pptx")
        texts = converter.extract_texts()                    # Step 1: collect
        # Step 2: AI translates `texts` and creates a {source: target} dict
        # Step 3: apply
        converter.apply_translations(translations)
        converter.fix_layout()                               # Step 4: repair layout
        converter.apply_font("Times New Roman")              # Step 5: optional font
        converter.save("output_EN.pptx")                     # Step 6: save
        result = converter.verify()                           # Step 7: verify

    CLI workflow (human):
        python doc_converter.py input.pptx --target en --font "Times New Roman"
        (requires LLM_API_KEY env var for translation)
    """

    def __init__(self, filepath: str):
        self.filepath = filepath
        ext = os.path.splitext(filepath)[1].lower()
        self.converter = None

        if ext == '.pptx':
            self.converter = PPTConverter(filepath)
            self.type = 'ppt'
        elif ext == '.docx':
            self.converter = WordConverter(filepath)
            self.type = 'word'
        elif ext == '.pdf':
            self.converter = PDFConverter(filepath)
            self.type = 'pdf'
        else:
            raise ValueError(f"Unsupported file type: {ext}")

    def extract_texts(self, source_lang: str = "zh") -> List[str]:
        """Extract all unique source-language texts for translation."""
        return self.converter.extract_texts(source_lang)

    def apply_translations(self, translations: Dict[str, str]):
        """Apply LLM-provided {source: target} translations."""
        self.converter.apply_translations(translations)

    def translate(self, target_lang: str = "en", source_lang: str = "zh"):
        """Full auto-translate using LLM API (requires LLM_API_KEY for CLI)."""
        self.converter.translate(target_lang, source_lang)

    def apply_font(self, font_name: str, **kwargs):
        if self.type == 'ppt':
            start_slide = kwargs.get('start_slide', 1)
            target_lang = kwargs.get('target_lang', 'en')
            self.converter.apply_font(font_name, start_slide, target_lang)
        elif self.type == 'word':
            self.converter.apply_font(font_name, kwargs.get('target_lang', 'en'))

    def fix_layout(self):
        if self.type == 'ppt':
            self.converter.fix_layout()

    def process_ole_tables(self, translations: Dict[str, str], font_name: str = "Times New Roman"):
        """Process embedded OLE tables (PPT-specific)."""
        if self.type != 'ppt':
            return
        handler = OLETableHandler(self.filepath)
        handler.process_all(translations, font_name)
        self.converter = PPTConverter(self.filepath)

    def verify(self, source_lang: str = "zh") -> Dict:
        if hasattr(self.converter, 'verify'):
            return self.converter.verify(source_lang)
        return {"status": "verification not supported"}

    def save(self, filepath: str):
        self.converter.save(filepath)


# ============================================================
# CLI Entry Point (for human use)
# ============================================================
def main():
    parser = argparse.ArgumentParser(
        description="Translate documents between Chinese and English with layout preservation."
    )
    parser.add_argument("input", help="Input file path (.pptx, .docx, .pdf)")
    parser.add_argument("-o", "--output", help="Output file path (default: input_EN.ext)")
    parser.add_argument("--source", default="zh", help="Source language (default: zh)")
    parser.add_argument("--target", default="en", help="Target language (default: en)")
    parser.add_argument("--font", help="Apply font to translated text (e.g. 'Times New Roman')")
    parser.add_argument("--start-slide", type=int, default=1, help="PPT: start slide for font (default: 1)")
    parser.add_argument("--translations", help="JSON file with {source: target} translations (skip LLM)")
    parser.add_argument("--extract-only", action="store_true", help="Only extract texts and print as JSON")
    args = parser.parse_args()

    # Determine output path
    if args.output:
        output = args.output
    else:
        base, ext = os.path.splitext(args.input)
        output = f"{base}_{args.target.upper()}{ext}"

    converter = DocumentConverter(args.input)

    # Mode 1: Extract only (AI workflow step 1)
    if args.extract_only:
        texts = converter.extract_texts(args.source)
        print(json.dumps(texts, ensure_ascii=False, indent=2))
        return

    # Mode 2: Use provided translations JSON
    if args.translations:
        with open(args.translations, encoding='utf-8') as f:
            translations = json.load(f)
    else:
        # Mode 3: Use LLM API
        texts = converter.extract_texts(args.source)
        if not texts:
            print("No source-language text found. Nothing to translate.")
            return
        print(f"Found {len(texts)} unique texts. Translating via LLM...")
        translations = llm_translate_batch(texts, args.source, args.target)

    # Apply translations
    converter.apply_translations(translations)

    # Fix layout (PPT)
    converter.fix_layout()

    # Process OLE tables (PPT)
    if converter.type == 'ppt':
        converter.process_ole_tables(translations, args.font or "Times New Roman")

    # Apply font
    if args.font:
        converter.apply_font(args.font, start_slide=args.start_slide, target_lang=args.target)

    # Save
    converter.save(output)

    # Verify
    result = converter.verify(args.source)
    stats = getattr(converter.converter, 'stats', {})
    print(f"\nDone! Saved to: {output}")
    print(f"Stats: {stats}")
    print(f"Verification: {result['count']} remaining source-language texts")
    if result['count'] > 0:
        print("Remaining texts:")
        for item in result['remaining'][:10]:
            print(f"  Slide {item.get('slide', '?')} / {item.get('shape', '?')}: {item['text']}")


if __name__ == "__main__":
    main()
