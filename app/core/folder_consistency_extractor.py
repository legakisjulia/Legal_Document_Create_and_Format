"""Deterministic extraction of header, signature, please-serve, and representation data."""
from __future__ import annotations

import re
from pathlib import Path
from typing import Iterable, List, Optional

from docx import Document
from docx.document import Document as DocumentType

from .folder_consistency_models import (
    ExtractedDocumentData,
    HeaderData,
    PleaseServeData,
    RepresentationData,
    SignatureBlockData,
)

CASE_NUMBER_PATTERNS = [
    re.compile(r"\bNO\.?\s*[:#-]?\s*([A-Z0-9\-]+)", re.IGNORECASE),
    re.compile(r"\bCASE\s+NO\.?\s*[:#-]?\s*([A-Z0-9\-]+)", re.IGNORECASE),
    re.compile(r"\bDOCKET\s+NO\.?\s*[:#-]?\s*([A-Z0-9\-]+)", re.IGNORECASE),
]

BAR_NUMBER_PATTERNS = [
    re.compile(r"\bBar\s+Roll\s+No\.?\s*[:#-]?\s*(\d+)\b", re.IGNORECASE),
    re.compile(r"\bLA\s+Bar\s+No\.?\s*[:#-]?\s*(\d+)\b", re.IGNORECASE),
    re.compile(r"\bBar\s+No\.?\s*[:#-]?\s*(\d+)\b", re.IGNORECASE),
]

ATTORNEY_ROLE_PATTERNS = [
    re.compile(r"\battorney\s+for\b", re.IGNORECASE),
    re.compile(r"\bcounsel\s+for\b", re.IGNORECASE),
]

REPRESENTATION_PATTERNS = [
    ("Plaintiff", re.compile(r"\b(attorney|counsel)\s+for\s+(the\s+)?plaintiff\b", re.IGNORECASE)),
    ("Defendant", re.compile(r"\b(attorney|counsel)\s+for\s+(the\s+)?defendant\b", re.IGNORECASE)),
]

COURT_LINE_HINTS = [
    "district court",
    "parish",
    "court",
    "judicial district",
    "eastern district",
    "united states",
]

CASE_NAME_HINTS = ["versus", " v. ", " v ", "plaintiff", "defendant"]

PLEASE_SERVE_HINTS = ["please serve", "certificate of service"]

RESPECTFULLY_HINT = "respectfully submitted"

FIRM_ALLCAPS_WHITELIST = {"LLC", "L.L.C.", "LLP", "L.L.P.", "PC", "P.C.", "PLC", "P.L.C."}


class FolderConsistencyExtractor:
    """Extracts consistency-sensitive fields from a single .docx file."""

    def extract_from_path(self, file_path: str) -> ExtractedDocumentData:
        document = Document(file_path)
        return self.extract_document(document, file_path)

    def extract_document(self, document: DocumentType, file_path: str) -> ExtractedDocumentData:
        paragraphs = list(document.paragraphs)
        data = ExtractedDocumentData(file_path=file_path, file_name=Path(file_path).name)
        data.header = self._extract_header(paragraphs)
        data.signature = self._extract_signature_block(paragraphs)
        data.please_serve = self._extract_please_serve_block(paragraphs)
        data.representation = self._extract_representation(paragraphs)
        return data

    def _extract_header(self, paragraphs) -> HeaderData:
        header = HeaderData()
        top_texts = [self._clean_text(p.text) for p in paragraphs[:25] if self._clean_text(p.text)]

        for text in top_texts:
            lowered = text.lower()
            if header.court_name is None and any(hint in lowered for hint in COURT_LINE_HINTS):
                header.court_name = text
            if header.case_name is None and any(hint in lowered for hint in CASE_NAME_HINTS):
                header.case_name = text
            if header.case_number is None:
                header.case_number = self._extract_case_number_from_text(text)

        return header

    def _extract_signature_block(self, paragraphs) -> SignatureBlockData:
        block = SignatureBlockData()
        start = None

        for idx, paragraph in enumerate(paragraphs):
            text = self._clean_text(paragraph.text)
            if not text:
                continue
            if RESPECTFULLY_HINT in text.lower():
                start = idx
                block.respectfully_index = idx
                break

        if start is None:
            return block

        end = len(paragraphs) - 1
        for idx in range(start + 1, len(paragraphs)):
            lowered = self._clean_text(paragraphs[idx].text).lower()
            if any(hint in lowered for hint in PLEASE_SERVE_HINTS):
                end = idx - 1
                break

        block.start_index = start
        block.end_index = max(start, end)

        texts = [self._clean_text(paragraphs[idx].text) for idx in range(block.start_index, block.end_index + 1)]
        block.attorney_names = self._extract_attorney_names(texts)
        block.bar_numbers = self._extract_bar_numbers(texts)
        block.firm_name = self._extract_firm_name(texts)
        return block

    def _extract_please_serve_block(self, paragraphs) -> PleaseServeData:
        block = PleaseServeData()
        start = None

        for idx, paragraph in enumerate(paragraphs):
            lowered = self._clean_text(paragraph.text).lower()
            if any(hint in lowered for hint in PLEASE_SERVE_HINTS):
                start = idx
                break

        if start is None:
            return block

        block.start_index = start
        block.end_index = len(paragraphs) - 1
        texts = [self._clean_text(paragraphs[idx].text) for idx in range(block.start_index, block.end_index + 1)]
        block.attorney_names = self._extract_attorney_names(texts)
        block.bar_numbers = self._extract_bar_numbers(texts)
        return block

    def _extract_representation(self, paragraphs) -> RepresentationData:
        representation = RepresentationData()
        evidence: List[str] = []

        for paragraph in paragraphs:
            text = self._clean_text(paragraph.text)
            if not text:
                continue
            for side, pattern in REPRESENTATION_PATTERNS:
                if pattern.search(text):
                    evidence.append(text)
                    if representation.side is None:
                        representation.side = side
                    elif representation.side != side:
                        # conflicting evidence; leave side unchanged, but capture evidence for flagging upstream
                        evidence.append(f"CONFLICT: {text}")

        representation.evidence = evidence
        return representation

    def _extract_case_number_from_text(self, text: str) -> Optional[str]:
        for pattern in CASE_NUMBER_PATTERNS:
            match = pattern.search(text)
            if match:
                return match.group(1).strip()
        return None

    def _extract_bar_numbers(self, texts: Iterable[str]) -> List[str]:
        found: List[str] = []
        for text in texts:
            for pattern in BAR_NUMBER_PATTERNS:
                for match in pattern.finditer(text):
                    value = match.group(1).strip()
                    if value and value not in found:
                        found.append(value)
        return found

    def _extract_attorney_names(self, texts: Iterable[str]) -> List[str]:
        found: List[str] = []
        for text in texts:
            cleaned = self._clean_text(text)
            if not cleaned:
                continue
            lowered = cleaned.lower()
            if RESPECTFULLY_HINT in lowered:
                continue
            if any(pattern.search(cleaned) for pattern in ATTORNEY_ROLE_PATTERNS):
                continue
            if any(pattern.search(cleaned) for pattern in BAR_NUMBER_PATTERNS):
                continue
            if self._looks_like_person_name(cleaned) and cleaned not in found:
                found.append(cleaned)
        return found

    def _extract_firm_name(self, texts: Iterable[str]) -> Optional[str]:
        candidates: List[str] = []
        for text in texts:
            cleaned = self._clean_text(text)
            if not cleaned:
                continue
            tokens = cleaned.split()
            if any(token.upper() in FIRM_ALLCAPS_WHITELIST for token in tokens):
                candidates.append(cleaned)
                continue
            if "law" in cleaned.lower() or "firm" in cleaned.lower():
                candidates.append(cleaned)

        if not candidates:
            return None

        candidates.sort(key=len, reverse=True)
        return candidates[0]

    def _looks_like_person_name(self, text: str) -> bool:
        if len(text) > 80 or len(text) < 5:
            return False
        if "," in text and not re.search(r"\b(Jr\.|Sr\.|III|IV)\b", text):
            return False
        if any(char.isdigit() for char in text):
            return False
        words = [w for w in re.split(r"\s+", text) if w]
        if len(words) < 2 or len(words) > 5:
            return False
        if not all(word[0].isupper() for word in words if word[0].isalpha()):
            return False
        return True

    def _clean_text(self, text: str) -> str:
        return re.sub(r"\s+", " ", (text or "")).strip()
