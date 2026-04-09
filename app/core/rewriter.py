"""Safe paragraph/run mutation helpers."""
from __future__ import annotations

import re
from typing import Iterable, Optional

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from docx.text.paragraph import Paragraph


def paragraph_location(index: int) -> str:
    return f"Paragraph {index + 1}"


def set_paragraph_double_spaced(paragraph: Paragraph) -> None:
    paragraph.paragraph_format.line_spacing = 2.0


def set_paragraph_single_spaced(paragraph: Paragraph) -> None:
    paragraph.paragraph_format.line_spacing = 1.0


def set_paragraph_centered(paragraph: Paragraph) -> None:
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER


def apply_title_styling(paragraph: Paragraph, transformed_text: str) -> None:
    """Replace title text while preserving a single paragraph."""
    paragraph.text = transformed_text
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for run in paragraph.runs:
        run.bold = True
        run.underline = True


def replace_paragraph_text(paragraph: Paragraph, new_text: str) -> None:
    paragraph.text = new_text


def convert_to_smart_quotes(text: str) -> str:
    """Convert straight quotes to smart quotes with simple, deterministic rules."""
    if '"' not in text and "'" not in text:
        return text

    result = []
    double_open = True
    single_open = True

    for i, ch in enumerate(text):
        if ch == '"':
            result.append('“' if double_open else '”')
            double_open = not double_open
        elif ch == "'":
            prev_char = text[i - 1] if i > 0 else ""
            next_char = text[i + 1] if i + 1 < len(text) else ""
            if prev_char.isalnum() and next_char.isalnum():
                result.append("’")
            else:
                result.append("‘" if single_open else "’")
                single_open = not single_open
        else:
            result.append(ch)
    return "".join(result)


def is_safe_for_smart_quotes(text: str) -> bool:
    """Conservative filter to avoid damaging citations or coded text."""
    stripped = text.strip()
    if not stripped:
        return False
    if stripped == stripped.upper() and len(stripped) > 8:
        return False
    unsafe_patterns = [
        r"\bLa\.\s+C\.C\.P\.",
        r"\bU\.S\.C\.",
        r"§",
        r"\bNo\.\s+\d",
        r"\bArt\.\b",
        r"\bSec\.\b",
        r"\d{1,2}:\d{2}",
    ]
    return not any(re.search(pattern, stripped) for pattern in unsafe_patterns)


def normalize_law_firm_name(text: str) -> str:
    """Normalize ordinary words to title case while preserving legal abbreviations."""
    preserve = {"LLC", "LLP", "PLC", "PC", "APLC", "L.L.C.", "L.L.P.", "A.P.L.C."}
    words = text.split()
    normalized = []
    for word in words:
        cleaned = re.sub(r"[^A-Za-z\.]+", "", word)
        if cleaned.upper() in preserve:
            normalized.append(word.upper())
        elif word.isupper() and len(word) > 1:
            normalized.append(word.title())
        else:
            normalized.append(word[:1].upper() + word[1:] if word else word)
    return " ".join(normalized)


def apply_small_caps_if_possible(paragraph: Paragraph) -> bool:
    """Set small caps on every run. Returns True if at least one run exists."""
    if not paragraph.runs:
        return False
    for run in paragraph.runs:
        run.font.small_caps = True
        if run.font.size is None:
            run.font.size = Pt(11)
    return True


def italicize_paragraph(paragraph: Paragraph) -> None:
    for run in paragraph.runs:
        run.italic = True


def remove_bold_from_paragraph(paragraph: Paragraph) -> bool:
    changed = False
    for run in paragraph.runs:
        if run.bold:
            run.bold = False
            changed = True
        if run.font.bold:
            run.font.bold = False
            changed = True
    return changed


def force_times_new_roman(paragraph: Paragraph, size: Optional[Pt] = None) -> bool:
    changed = False
    runs = paragraph.runs
    if not runs and paragraph.text:
        paragraph.text = paragraph.text
        runs = paragraph.runs
    for run in runs:
        if run.font.name != "Times New Roman":
            run.font.name = "Times New Roman"
            changed = True
        rpr = run._element.get_or_add_rPr()
        rfonts = rpr.rFonts
        if rfonts is not None:
            rfonts.set(qn("w:ascii"), "Times New Roman")
            rfonts.set(qn("w:hAnsi"), "Times New Roman")
            rfonts.set(qn("w:eastAsia"), "Times New Roman")
            rfonts.set(qn("w:cs"), "Times New Roman")
        if size is not None and run.font.size != size:
            run.font.size = size
            changed = True
    return changed


def strip_character_formatting(paragraph: Paragraph, *, bold: bool = True, italic: bool = True, underline: bool = True) -> bool:
    changed = False
    for run in paragraph.runs:
        if bold and (run.bold or run.font.bold):
            run.bold = False
            run.font.bold = False
            changed = True
        if italic and (run.italic or run.font.italic):
            run.italic = False
            run.font.italic = False
            changed = True
        if underline and (run.underline or run.font.underline):
            run.underline = False
            run.font.underline = False
            changed = True
    return changed


def set_paragraph_keep_together(paragraph: Paragraph, *, keep_next: bool = False, page_break_before: bool = False) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    keep_lines = pPr.find(qn("w:keepLines"))
    if keep_lines is None:
        keep_lines = OxmlElement("w:keepLines")
        pPr.append(keep_lines)
    if keep_next:
        if pPr.find(qn("w:keepNext")) is None:
            pPr.append(OxmlElement("w:keepNext"))
    if page_break_before:
        if pPr.find(qn("w:pageBreakBefore")) is None:
            pPr.append(OxmlElement("w:pageBreakBefore"))


def clear_page_break_before(paragraph: Paragraph) -> bool:
    pPr = paragraph._p.get_or_add_pPr()
    page_break = pPr.find(qn("w:pageBreakBefore"))
    if page_break is not None:
        pPr.remove(page_break)
        return True
    return False


def is_blank_paragraph(paragraph: Paragraph) -> bool:
    return not (paragraph.text or "").strip()
