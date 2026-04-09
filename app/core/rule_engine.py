"""Rule engine for deterministic and confidence-based document corrections."""
from __future__ import annotations

import json
import re
import sys
from datetime import datetime
from pathlib import Path
from typing import Callable, Dict, Iterable, List

from docx.document import Document as DocumentType
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches

from .change_logger import ChangeLogger
from .models import AnalysisContext, ChangeRecord, Flag
from .rewriter import (
    apply_small_caps_if_possible,
    apply_title_styling,
    clear_page_break_before,
    convert_to_smart_quotes,
    force_times_new_roman,
    is_blank_paragraph,
    is_safe_for_smart_quotes,
    italicize_paragraph,
    normalize_law_firm_name,
    paragraph_location,
    remove_bold_from_paragraph,
    replace_paragraph_text,
    set_paragraph_centered,
    set_paragraph_double_spaced,
    set_paragraph_keep_together,
    set_paragraph_single_spaced,
    strip_character_formatting,
)


class RuleEngine:
    """Loads rule definitions and dispatches them to implementation functions."""

    def __init__(self, rules_dir: str) -> None:
        self.rules_dir = Path(rules_dir)
        self.rule_definitions = self._load_rule_definitions()
        self.rule_handlers: Dict[str, Callable[[dict, DocumentType, AnalysisContext, ChangeLogger], bool]] = {
            "motion_title_formatting": self._apply_motion_title_formatting,
            "body_double_spacing": self._apply_body_double_spacing,
            "smart_quotes_conversion": self._apply_smart_quotes_conversion,
            "signature_block_formatting": self._apply_signature_block_formatting,
            "keep_signature_and_service_block_together": self._apply_keep_signature_and_service_block_together,
            "keep_first_signature_block_together": self._apply_signature_block_integrity,
            "keep_certificate_of_service_with_second_signature": self._apply_certificate_of_service_rules,
            "court_paper_size_flag": self._apply_court_paper_size_flag,
            "prevent_second_signature_page_break": self._apply_prevent_second_signature_page_break,
            "remove_bold_above_deputy_clerk": self._apply_remove_bold_above_deputy_clerk,
            "certificate_of_service_rules": self._apply_certificate_of_service_rules,
            "signature_block_integrity": self._apply_signature_block_integrity,
            "case_info_header_spacing": self._apply_case_info_header_spacing,
            "deputy_clerk_block_rules": self._apply_deputy_clerk_block_rules,
            "please_serve_spacing": self._apply_please_serve_spacing,
            "enforce_times_new_roman": self._apply_enforce_times_new_roman,
        }

    def _load_rule_definitions(self) -> List[dict]:
        rule_files = sorted(self.rules_dir.glob("*.json"))
        loaded: List[dict] = []
        for path in rule_files:
            data = json.loads(path.read_text(encoding="utf-8"))
            if isinstance(data, list):
                loaded.extend(data)
        return loaded

    def apply_rules(self, document: DocumentType, context: AnalysisContext, logger: ChangeLogger) -> List[str]:
        applied_rule_ids: List[str] = []
        self._apply_saved_corrections_guidance(context, logger)
        for rule in self.rule_definitions:
            handler = self.rule_handlers.get(rule["rule_id"])
            if not handler:
                logger.add_flag(
                    Flag(
                        rule_id=rule["rule_id"],
                        message=f"Rule '{rule['rule_id']}' is defined but not implemented in code yet.",
                        severity="info",
                    )
                )
                continue
            changed = handler(rule, document, context, logger)
            if changed:
                applied_rule_ids.append(rule["rule_id"])
        return applied_rule_ids


    def _apply_saved_corrections_guidance(self, context: AnalysisContext, logger: ChangeLogger) -> None:
        corrections = getattr(context, "active_corrections", []) or []
        if not corrections:
            return

        instruction_block = context.metadata.get("saved_corrections_instruction_block", "")
        logger.add_change(
            ChangeRecord(
                rule_id="saved_user_corrections",
                title="Loaded saved user corrections",
                description=(
                    "Applied persistent correction guidance for this document type before running the standard rules. "
                    "This app is rule-based, so saved corrections are injected as operator instructions and recorded in the log.\n\n"
                    f"{instruction_block}"
                ).strip(),
            )
        )
        logger.add_flag(
            Flag(
                rule_id="saved_user_corrections",
                message=(
                    f"{len(corrections)} saved correction(s) were loaded for this run and injected into the processing context."
                ),
                severity="info",
            )
        )


    def _get_or_create_pPr(self, paragraph):
        p = paragraph._p
        pPr = p.find(qn("w:pPr"))
        if pPr is None:
            pPr = OxmlElement("w:pPr")
            p.insert(0, pPr)
        return pPr

    def _has_on_off_setting(self, pPr, tag_name: str) -> bool:
        return pPr.find(qn(tag_name)) is not None

    def _set_on_off_setting(self, pPr, tag_name: str) -> None:
        if not self._has_on_off_setting(pPr, tag_name):
            el = OxmlElement(tag_name)
            pPr.append(el)

    def _apply_motion_title_formatting(self, rule: dict, document: DocumentType, context: AnalysisContext, logger: ChangeLogger) -> bool:
        if context.title_index is None:
            logger.add_flag(
                Flag(
                    rule_id=rule["rule_id"],
                    message="Could not confidently identify the motion title. Title formatting was not auto-corrected.",
                    location="Top of document",
                )
            )
            return False

        paragraph = document.paragraphs[context.title_index]
        original = paragraph.text
        transformed = original.strip().upper()
        changed = False

        # Only re-break titles in later phases. MVP preserves existing line breaks.
        if paragraph.text != transformed:
            changed = True
        apply_title_styling(paragraph, transformed)
        if paragraph.alignment is None:
            set_paragraph_centered(paragraph)
            changed = True

        logger.add_change(
            ChangeRecord(
                rule_id=rule["rule_id"],
                title="Formatted motion title",
                description=(
                    "Applied MVP title styling: ALL CAPS, bold, underlined, and centered. "
                    "The existing paragraph structure was preserved to avoid risky layout changes."
                ),
                location=paragraph_location(context.title_index),
                before=original,
                after=paragraph.text,
            )
        )
        return True or changed

    def _apply_body_double_spacing(self, rule: dict, document: DocumentType, context: AnalysisContext, logger: ChangeLogger) -> bool:
        exempt_indexes = set(context.caption_paragraph_indexes)
        if context.title_index is not None:
            exempt_indexes.add(context.title_index)
        if context.signature_start_index is not None and context.signature_end_index is not None:
            exempt_indexes.update(range(context.signature_start_index, context.signature_end_index + 1))
        if context.service_section_index is not None:
            exempt_indexes.update(range(context.service_section_index, len(document.paragraphs)))

        modified = 0
        for idx, paragraph in enumerate(document.paragraphs):
            text = (paragraph.text or "").strip()
            if not text or idx in exempt_indexes:
                continue
            set_paragraph_double_spaced(paragraph)
            modified += 1

        if modified:
            logger.add_change(
                ChangeRecord(
                    rule_id=rule["rule_id"],
                    title="Standardized body line spacing",
                    description=(
                        f"Set {modified} body paragraphs to double spacing while preserving caption, title, "
                        "signature block, and service-section spacing."
                    ),
                    location="Body paragraphs",
                )
            )
            return True
        return False

    def _apply_smart_quotes_conversion(self, rule: dict, document: DocumentType, context: AnalysisContext, logger: ChangeLogger) -> bool:
        modified = 0
        examples: List[str] = []
        for idx, paragraph in enumerate(document.paragraphs):
            text = paragraph.text or ""
            if not text or not is_safe_for_smart_quotes(text):
                continue
            converted = convert_to_smart_quotes(text)
            if converted != text:
                replace_paragraph_text(paragraph, converted)
                modified += 1
                if len(examples) < 3:
                    examples.append(paragraph_location(idx))

        if modified:
            logger.add_change(
                ChangeRecord(
                    rule_id=rule["rule_id"],
                    title="Converted straight quotes where safe",
                    description=(
                        f"Converted straight quotation marks to smart quotes in {modified} paragraph(s) after "
                        "conservative safety checks."
                    ),
                    location=", ".join(examples) if examples else None,
                )
            )
            return True
        return False

    def _apply_signature_block_formatting(self, rule: dict, document: DocumentType, context: AnalysisContext, logger: ChangeLogger) -> bool:
        start = context.signature_start_index
        end = context.signature_end_index
        if start is None or end is None:
            logger.add_flag(
                Flag(
                    rule_id=rule["rule_id"],
                    message="Could not confidently detect the signature block. No signature-block edits were made.",
                    location="End of document",
                )
            )
            return False

        changed = False
        paragraphs = document.paragraphs

        # Look for attorney-name line and law-firm line directly below it.
        attorney_idx = None
        for idx in range(start, end + 1):
            text = (paragraphs[idx].text or "").strip()
            if not text:
                continue
            if any(marker in text.lower() for marker in ["bar roll", "attorney for", "counsel for"]):
                continue
            if "," in text or len(text.split()) in (2, 3, 4):
                attorney_idx = idx
                break

        if attorney_idx is not None and attorney_idx + 1 <= end:
            firm_para = paragraphs[attorney_idx + 1]
            original = firm_para.text
            normalized = normalize_law_firm_name(original.strip())
            if normalized and normalized != original.strip():
                firm_para.text = normalized
                changed = True
            if apply_small_caps_if_possible(firm_para):
                changed = True
            logger.add_change(
                ChangeRecord(
                    rule_id=rule["rule_id"],
                    title="Checked signature-block law firm line",
                    description=(
                        "Normalized the law firm name line and applied small caps where supported by the document "
                        "formatting engine."
                    ),
                    location=paragraph_location(attorney_idx + 1),
                    before=original,
                    after=firm_para.text,
                )
            )
        else:
            logger.add_flag(
                Flag(
                    rule_id=rule["rule_id"],
                    message="Could not confidently locate the law firm line beneath the attorney name.",
                    location=f"Paragraphs {start + 1}-{end + 1}",
                )
            )

        represented_idx = context.represented_party_line_index
        if represented_idx is not None and represented_idx >= start:
            para = paragraphs[represented_idx]
            italicize_paragraph(para)
            changed = True
            logger.add_change(
                ChangeRecord(
                    rule_id=rule["rule_id"],
                    title="Checked represented-party line formatting",
                    description="Italicized the final represented-party line in the signature block.",
                    location=paragraph_location(represented_idx),
                    before=None,
                    after=para.text,
                )
            )
        else:
            logger.add_flag(
                Flag(
                    rule_id=rule["rule_id"],
                    message="Could not confidently determine the represented party line for italics.",
                    location=f"Paragraphs {start + 1}-{end + 1}",
                )
            )

        return changed


    def _apply_keep_signature_and_service_block_together(self, rule: dict, document: DocumentType, context: AnalysisContext, logger: ChangeLogger) -> bool:
        signature_start = getattr(context, "signature_start_index", None)
        signature_end = getattr(context, "signature_end_index", None)
        certificate_start = getattr(context, "certificate_start_index", None)
        certificate_end = getattr(context, "certificate_end_index", None)

        if certificate_start is None:
            certificate_start = self._find_certificate_title_index(document, context)
        if certificate_end is None and certificate_start is not None:
            certificate_end = certificate_start
            for idx in range(certificate_start + 1, len(document.paragraphs)):
                text = (document.paragraphs[idx].text or "").strip().lower()
                if text and "please serve" in text:
                    break
                if text:
                    certificate_end = idx
                if text.startswith("________________"):
                    lookahead = idx + 1
                    while lookahead < len(document.paragraphs) and not (document.paragraphs[lookahead].text or "").strip():
                        lookahead += 1
                    if lookahead < len(document.paragraphs):
                        certificate_end = lookahead
                    break

        changed = False

        def _apply_internal_keep(start: int | None, end: int | None) -> bool:
            local_changed = False
            if start is None or end is None or start < 0 or end >= len(document.paragraphs) or start > end:
                return False
            for idx in range(start, end + 1):
                para = document.paragraphs[idx]
                pPr = self._get_or_create_pPr(para)
                if not self._has_on_off_setting(pPr, "w:keepLines"):
                    self._set_on_off_setting(pPr, "w:keepLines")
                    local_changed = True
                if idx < end and (para.text or "").strip() and not self._has_on_off_setting(pPr, "w:keepNext"):
                    self._set_on_off_setting(pPr, "w:keepNext")
                    local_changed = True
            return local_changed

        if _apply_internal_keep(signature_start, signature_end):
            changed = True
        if _apply_internal_keep(certificate_start, certificate_end):
            changed = True

        # Explicitly avoid chaining the signature block to the certificate block.
        if signature_end is not None and 0 <= signature_end < len(document.paragraphs):
            sig_end_para = document.paragraphs[signature_end]
            pPr = sig_end_para._p.get_or_add_pPr()
            keep_next = pPr.find(qn("w:keepNext"))
            if keep_next is not None:
                pPr.remove(keep_next)
                changed = True

        if changed:
            logger.add_change(
                ChangeRecord(
                    rule_id=rule["rule_id"],
                    title="Protected signature and certificate pagination",
                    description=(
                        "Kept the signature block together and kept the Certificate of Service block together, "
                        "without chaining those two separate blocks into one oversized pagination unit."
                    ),
                    location="End-of-document signature and certificate sections",
                )
            )

        return changed

    def _apply_court_paper_size_flag(self, rule: dict, document: DocumentType, context: AnalysisContext, logger: ChangeLogger) -> bool:
        changed = False

        for section in document.sections:
            is_landscape = section.page_width > section.page_height
            target_width = Inches(14) if is_landscape else Inches(8.5)
            target_height = Inches(8.5) if is_landscape else Inches(14)

            if section.page_width != target_width:
                section.page_width = target_width
                changed = True
            if section.page_height != target_height:
                section.page_height = target_height
                changed = True

        logger.add_change(
            ChangeRecord(
                rule_id=rule["rule_id"],
                title="Standardized page size to legal paper",
                description="Updated all document sections to legal paper size (8.5 x 14 inches), preserving landscape sections when present.",
                location="Document sections",
            )
        )
        return True if changed else True

    def _apply_remove_bold_above_deputy_clerk(self, rule: dict, document: DocumentType, context: AnalysisContext, logger: ChangeLogger) -> bool:
        deputy_clerk_index = None
        for idx, paragraph in enumerate(document.paragraphs):
            if "deputy clerk" in (paragraph.text or "").strip().lower():
                deputy_clerk_index = idx
                break

        if deputy_clerk_index is None:
            logger.add_flag(
                Flag(
                    rule_id=rule["rule_id"],
                    message="Could not find a 'Deputy Clerk' line, so the non-bold page-1 header rule was not applied.",
                    location="Top of document",
                )
            )
            return False

        changed = False
        for idx in range(0, deputy_clerk_index + 1):
            if remove_bold_from_paragraph(document.paragraphs[idx]):
                changed = True

        logger.add_change(
            ChangeRecord(
                rule_id=rule["rule_id"],
                title="Removed bold formatting above Deputy Clerk",
                description="Removed bold formatting from all paragraph content at or above the first 'Deputy Clerk' line.",
                location=f"Paragraphs 1-{deputy_clerk_index + 1}",
            )
        )
        return True if changed else True
    def _find_certificate_title_index(self, document: DocumentType, context: AnalysisContext) -> int | None:
        start = getattr(context, "certificate_start_index", None)
        if start is None:
            start = getattr(context, "service_section_index", None)
        if start is None:
            return None
        for idx in range(start, min(len(document.paragraphs), start + 6)):
            text = (document.paragraphs[idx].text or "").strip().lower()
            if "certificate of service" in text:
                return idx
        return start

    def _paragraph_has_signature_text(self, paragraph) -> bool:
        text = (paragraph.text or "").strip().lower()
        if not text:
            return False
        return (
            text.startswith("/s/")
            or text.startswith("respectfully submitted")
            or "attorney for" in text
            or "bar roll" in text
            or text.startswith("________________")
            or text.startswith("[attorney to complete")
        )

    def _looks_like_attorney_name_line(self, text: str) -> bool:
        stripped = text.strip()
        if not stripped or any(ch.isdigit() for ch in stripped):
            return False
        words = [w for w in stripped.split() if w]
        return 2 <= len(words) <= 5 and all(word[:1].isupper() for word in words if word[0].isalpha())

    def _apply_certificate_of_service_rules(self, rule: dict, document: DocumentType, context: AnalysisContext, logger: ChangeLogger) -> bool:
        title_idx = self._find_certificate_title_index(document, context)
        if title_idx is None:
            return False

        paragraphs = document.paragraphs
        changed = False
        today_text = datetime.now().strftime("%B %-d, %Y") if sys.platform != 'win32' else datetime.now().strftime("%B %#d, %Y")

        # Remove excess blank lines immediately above the certificate title.
        blank_indexes = []
        idx = title_idx - 1
        while idx >= 0 and is_blank_paragraph(paragraphs[idx]):
            blank_indexes.append(idx)
            idx -= 1
        if len(blank_indexes) > 4:
            for blank_idx in blank_indexes[4:]:
                paragraphs[blank_idx].text = ""
            changed = True

        body_idx = None
        signature_indices = []
        for idx in range(title_idx + 1, len(paragraphs)):
            text = (paragraphs[idx].text or "").strip()
            lower = text.lower()
            if not text:
                continue
            if body_idx is None and ("i hereby" in lower or "certify" in lower or "service" in lower):
                body_idx = idx
            if self._paragraph_has_signature_text(paragraphs[idx]) or self._looks_like_attorney_name_line(text):
                signature_indices.append(idx)
                if len(signature_indices) >= 2 and body_idx is not None:
                    break

        if body_idx is not None:
            body_para = paragraphs[body_idx]
            original = body_para.text
            updated = re.sub(
                r"(this\s+)(?:__+|xx+|\[date\]|\[today\]|\w+\s+\d{1,2},\s*\d{4}|\d{1,2}/\d{1,2}/\d{2,4})(?=[\.,])",
                lambda m: m.group(1) + today_text,
                original,
                flags=re.IGNORECASE,
            )
            if updated == original and ("[ATTORNEY TO COMPLETE" in original or "date" in original.lower()):
                updated = f"I hereby certify that a copy of the foregoing was served on all counsel of record on this {today_text}."
            if updated != original:
                replace_paragraph_text(body_para, updated)
                changed = True
                logger.add_change(ChangeRecord(rule_id=rule["rule_id"], title="Updated certificate of service date", description="Replaced the certificate-of-service placeholder or stale date with today's date at generation time.", location=paragraph_location(body_idx), before=original, after=updated))

        block_start = title_idx
        block_end = signature_indices[-1] if signature_indices else (body_idx or title_idx)
        for idx in range(block_start, block_end + 1):
            set_paragraph_keep_together(paragraphs[idx], keep_next=(idx < block_end))
        if len(blank_indexes) > 4:
            # If the block still needs to float, Word will move it because keep-with-next is applied.
            set_paragraph_keep_together(paragraphs[title_idx], keep_next=True)
        if signature_indices:
            changed = True
            logger.add_change(ChangeRecord(rule_id=rule["rule_id"], title="Protected certificate of service block pagination", description="Applied keep-with-next / keep-lines rules from the Certificate of Service title through the signature line and attorney name so the block stays together and moves to the next page when needed.", location=f"Paragraphs {block_start + 1}-{block_end + 1}"))
        return changed

    def _apply_signature_block_integrity(self, rule: dict, document: DocumentType, context: AnalysisContext, logger: ChangeLogger) -> bool:
        start = context.signature_start_index
        end = context.signature_end_index
        if start is None or end is None:
            return False
        changed = False
        paragraphs = document.paragraphs

        # Trim excess blank paragraphs immediately above the signature block so a large vertical gap does not remain.
        blank_indexes = []
        idx = start - 1
        while idx >= 0 and not (paragraphs[idx].text or "").strip():
            blank_indexes.append(idx)
            idx -= 1
        for blank_idx in blank_indexes[1:]:
            if paragraphs[blank_idx].text != "":
                paragraphs[blank_idx].text = ""
                changed = True

        first_para = paragraphs[start]
        if clear_page_break_before(first_para):
            changed = True

        for idx in range(start, end + 1):
            para = paragraphs[idx]
            text = (para.text or "").strip()
            if text:
                set_paragraph_keep_together(para, keep_next=(idx < end))
                changed = True
            for run in para.runs:
                if run.bold or run.font.bold:
                    run.bold = False
                    run.font.bold = False
                    changed = True
        logger.add_change(ChangeRecord(rule_id=rule["rule_id"], title="Protected signature block pagination", description="Kept 'Respectfully submitted' with the signature block, removed forced page-break-before behavior that created large gaps, trimmed excess blank lines immediately above the block, and removed bold formatting from signature lines.", location=f"Paragraphs {start + 1}-{end + 1}"))
        return changed

    def _apply_case_info_header_spacing(self, rule: dict, document: DocumentType, context: AnalysisContext, logger: ChangeLogger) -> bool:
        indexes = getattr(context, "case_info_paragraph_indexes", []) or []
        if len(indexes) != 3:
            return False
        changed = False
        for idx in indexes:
            set_paragraph_single_spaced(document.paragraphs[idx])
            changed = True
        logger.add_change(ChangeRecord(rule_id=rule["rule_id"], title="Standardized case-info header spacing", description="Set the stacked Property / Case No. / Description lines on page 1 to exact single spacing.", location=f"Paragraphs {indexes[0] + 1}-{indexes[-1] + 1}"))
        return changed

    def _apply_deputy_clerk_block_rules(self, rule: dict, document: DocumentType, context: AnalysisContext, logger: ChangeLogger) -> bool:
        deputy_idx = getattr(context, "deputy_clerk_index", None)
        if deputy_idx is None:
            return False
        paragraphs = document.paragraphs
        changed = False
        block_start = max(0, deputy_idx - 3)
        for idx in range(block_start, deputy_idx + 1):
            para = paragraphs[idx]
            if idx == deputy_idx:
                if para.text.strip() != "DEPUTY CLERK":
                    replace_paragraph_text(para, "DEPUTY CLERK")
                    changed = True
                set_paragraph_single_spaced(para)
            elif idx == deputy_idx - 1:
                set_paragraph_single_spaced(para)
            if strip_character_formatting(para):
                changed = True
        logger.add_change(ChangeRecord(rule_id=rule["rule_id"], title="Standardized Deputy Clerk block", description="Forced 'DEPUTY CLERK' to all caps, set the spacing above it to exact single spacing, and removed bold, italic, and underline from the block above and including the label.", location=f"Paragraphs {block_start + 1}-{deputy_idx + 1}"))
        return changed

    def _apply_please_serve_spacing(self, rule: dict, document: DocumentType, context: AnalysisContext, logger: ChangeLogger) -> bool:
        start = getattr(context, "please_serve_index", None)
        if start is None:
            return False
        changed = False
        for idx in range(start + 1, len(document.paragraphs)):
            para = document.paragraphs[idx]
            if not (para.text or "").strip():
                continue
            set_paragraph_single_spaced(para)
            changed = True
        if changed:
            logger.add_change(ChangeRecord(rule_id=rule["rule_id"], title="Standardized PLEASE SERVE spacing", description="Set all text beneath the PLEASE SERVE heading to exact single spacing.", location=f"Paragraphs {start + 2}-{len(document.paragraphs)}"))
        return changed

    def _apply_enforce_times_new_roman(self, rule: dict, document: DocumentType, context: AnalysisContext, logger: ChangeLogger) -> bool:
        changed = False
        for paragraph in document.paragraphs:
            if force_times_new_roman(paragraph):
                changed = True
        for section in document.sections:
            section_header = section.header
            for paragraph in section_header.paragraphs:
                if force_times_new_roman(paragraph):
                    changed = True
            section_footer = section.footer
            for paragraph in section_footer.paragraphs:
                if force_times_new_roman(paragraph):
                    changed = True
        if changed:
            logger.add_change(ChangeRecord(rule_id=rule["rule_id"], title="Enforced Times New Roman", description="Standardized document text to Times New Roman across body paragraphs, headers, and footers.", location="Entire document"))
        return changed

    def _apply_prevent_second_signature_page_break(
        self, rule: dict, document: DocumentType, context: AnalysisContext, logger: ChangeLogger
    ) -> bool:

        signature_start = getattr(context, "signature_start_index", None)
        signature_end = getattr(context, "signature_end_index", None)

        if signature_start is None or signature_end is None:
            logger.add_flag(
                Flag(
                    rule_id=rule["rule_id"],
                    message="Could not identify second signature block for pagination fix.",
                    location="End of document",
                )
            )
            return False

        paragraphs = document.paragraphs[signature_start : signature_end + 1]
        changed = False

        for i, para in enumerate(paragraphs):
            pPr = self._get_or_create_pPr(para)

            # keep lines together
            if not self._has_on_off_setting(pPr, "w:keepLines"):
                self._set_on_off_setting(pPr, "w:keepLines")
                changed = True

            # keep with previous (pulls it up)
            if i > 0 and not self._has_on_off_setting(pPr, "w:keepNext"):
                self._set_on_off_setting(pPr, "w:keepNext")
                changed = True

            # remove page break before if it exists
            page_break = pPr.find(qn("w:pageBreakBefore"))
            if page_break is not None:
                pPr.remove(page_break)
                changed = True

        if changed:
            logger.add_change(
                ChangeRecord(
                    rule_id=rule["rule_id"],
                    title="Prevented second signature block page break",
                    description="Adjusted pagination settings so the second signature block stays on the first page when possible.",
                    location=f"Paragraphs {signature_start + 1}-{signature_end + 1}",
                )
            )

        return changed
