"""Document structure detection for the MVP."""
from __future__ import annotations

import re
from typing import List, Optional

from docx.document import Document as DocumentType
from docx.enum.text import WD_ALIGN_PARAGRAPH

from .models import AnalysisContext

SIGNATURE_HINTS = [
    "respectfully submitted",
    "/s/",
    "attorney for",
    "counsel for",
    "respectfully,"
]

CERTIFICATE_HINTS = [
    "certificate of service",
    "please serve",
    "i hereby certify",
    "certificate"
]

MOTION_PATTERNS = {
    "Discovery Requests": [r"discovery\s+requests?", r"requests?\s+for\s+production", r"interrogatories", r"requests?\s+for\s+admission"],
    "Judgment / Default Judgment": [r"default\s+judgment", r"judgment\b"],
    "Complaint / Petition": [r"\bcomplaint\b", r"\bpetition\b"],
    "Answer / Response": [r"\banswer\b", r"\bresponse\b", r"answer\s+to"],
    "Order to Show Cause / Writ of Attachment": [r"order\s+to\s+show\s+cause", r"writ\s+of\s+attachment"],
    "Proposed Order": [r"proposed\s+order"],
    "Subpoena / Subpoena Duces Tecum": [r"subpoena\s+duces\s+tecum", r"\bsubpoena\b"],
    "Affidavit / Declaration": [r"\baffidavit\b", r"\bdeclaration\b"],
    "Discovery Document / Answers to Interrogatories": [r"answers?\s+to\s+interrogatories", r"responses?\s+to\s+interrogatories"],
    "Written Stipulation": [r"written\s+stipulation", r"\bstipulation\b"],
    "Notice of Removal": [r"notice\s+of\s+removal"],
    "Motion to Dismiss": [r"motion\s+to\s+dismiss"],
    "Motion for Summary Judgment": [r"motion\s+for\s+summary\s+judgment"],
    "Motion to Strike": [r"motion\s+to\s+strike"],
    "Motion to Compel": [r"motion\s+to\s+compel"],
    "Motion for Preliminary Injunction / Temporary Restraining Order": [
        r"motion\s+for\s+preliminary\s+injunction",
        r"temporary\s+restraining\s+order",
    ],
    "Motion for Change of Venue": [r"motion\s+for\s+change\s+of\s+venue"],
    "Motion for Continuance": [r"motion\s+for\s+continuance"],
    "Motion to Set Status": [r"motion\s+to\s+set\s+status", r"rule\s+to\s+set\s+status", r"set\s+status\s+hearing"],
    "Motion to Intervene": [r"motion\s+to\s+intervene"],
    "Motion to Recuse": [r"motion\s+to\s+recuse"],
    "Motion to Reconsider / Alter / Amend Judgment": [
        r"motion\s+to\s+reconsider",
        r"alter\s+or\s+amend\s+judgment",
    ],
    "Peremptory Exception": [r"peremptory\s+exception", r"no\s+cause\s+of\s+action", r"prescription"],
    "Motion in Limine": [r"motion\s+in\s+limine"],
    "Motion to Bifurcate": [r"motion\s+to\s+bifurcate"],
    "Motion to Consolidate": [r"motion\s+to\s+consolidate"],
    "Motion to Expunge Lis Pendens": [r"motion\s+to\s+expunge\s+lis\s+pendens"],
    "Motion to Quash": [r"motion\s+to\s+quash"],
    "Motion to Suppress": [r"motion\s+to\s+suppress"],
    "Motion to Amend / Modify Sentence": [r"modify\s+sentence", r"amend\s+sentence"],
    "Motion for New Trial": [r"motion\s+for\s+new\s+trial"],
    "Motion for Expungement": [r"motion\s+for\s+expungement"],
    "Motion to Withdraw Appointment": [r"motion\s+to\s+withdraw\s+appointment"],
    "Motion to Vacate / Set Aside Sentence under 28 U.S.C. 2255": [r"2255", r"set\s+aside\s+sentence", r"vacate\s+sentence"],
    "Motion for Sentence Reduction": [r"motion\s+for\s+sentence\s+reduction"],
}

COURT_PATTERNS = [
    ("Orleans Parish Civil District Court", [r"civil\s+district\s+court\s+for\s+the\s+parish\s+of\s+orleans", r"orleans\s+parish"]),
    ("Eastern District of Louisiana", [r"eastern\s+district\s+of\s+louisiana", r"u\.s\.\s+district\s+court"]),
]


class StructureAnalyzer:
    """Infers motion type, court, and important structural sections."""

    CASE_INFO_LABELS = ("property:", "case no.:", "description:")

    def analyze(self, document: DocumentType) -> AnalysisContext:
        paragraphs = list(document.paragraphs)
        context = AnalysisContext()

        context.motion_type = self._detect_motion_type(paragraphs)
        context.court, context.court_confidence = self._detect_court(paragraphs)
        context.title_index, context.title_text = self._detect_title(paragraphs)
        context.caption_paragraph_indexes = self._detect_caption_indexes(paragraphs)

        (
            context.signature_start_index,
            context.signature_end_index,
            context.represented_party_line_index,
        ) = self._detect_signature_block(paragraphs)

        context.service_section_index = self._detect_service_section(paragraphs)
        context.case_info_paragraph_indexes = self._detect_case_info_header_indexes(paragraphs)
        context.please_serve_index = self._detect_please_serve_index(paragraphs)
        context.deputy_clerk_index = self._detect_deputy_clerk_index(paragraphs)

        # Additional indexes for pagination protection rule
        context.certificate_start_index = self.find_certificate_block_start(document)
        context.certificate_end_index = self.find_certificate_block_end(
            document,
            context.certificate_start_index,
        )

        return context

    def _full_text(self, paragraphs) -> str:
        return "\n".join(p.text for p in paragraphs if p.text and p.text.strip())

    def _detect_motion_type(self, paragraphs) -> Optional[str]:
        text = self._full_text(paragraphs).lower()
        for label, patterns in MOTION_PATTERNS.items():
            if any(re.search(pattern, text, re.IGNORECASE) for pattern in patterns):
                return label
        return None

    def _detect_court(self, paragraphs) -> tuple[Optional[str], float]:
        text = self._full_text(paragraphs).lower()
        for label, patterns in COURT_PATTERNS:
            matched = sum(bool(re.search(pattern, text, re.IGNORECASE)) for pattern in patterns)
            if matched:
                return label, min(1.0, 0.5 + 0.25 * matched)
        return None, 0.0

    def _detect_title(self, paragraphs) -> tuple[Optional[int], Optional[str]]:
        candidate_indexes: List[int] = []
        for idx, p in enumerate(paragraphs[:25]):
            text = (p.text or "").strip()
            if not text:
                continue
            if self._looks_like_title(p, text):
                candidate_indexes.append(idx)

        if candidate_indexes:
            best_idx = max(candidate_indexes, key=lambda i: len(paragraphs[i].text.strip()))
            return best_idx, paragraphs[best_idx].text.strip()
        return None, None

    def find_signature_block_start(self, document: DocumentType) -> Optional[int]:
        for i, para in enumerate(document.paragraphs):
            text = para.text.strip().lower()
            if not text:
                continue

            for hint in SIGNATURE_HINTS:
                if hint in text:
                    return i

        return None

    def find_certificate_block_start(self, document: DocumentType) -> Optional[int]:
        for i, para in enumerate(document.paragraphs):
            text = para.text.strip().lower()
            if not text:
                continue

            for hint in CERTIFICATE_HINTS:
                if hint in text:
                    return i

        return None

    def find_certificate_block_end(
        self,
        document: DocumentType,
        certificate_start_index: Optional[int],
    ) -> Optional[int]:
        if certificate_start_index is None:
            return None

        return len(document.paragraphs) - 1

    def _looks_like_title(self, paragraph, text: str) -> bool:
        lowered = text.lower()
        title_terms = [
            "motion",
            "exception",
            "memorandum",
            "application",
            "petition",
            "complaint",
            "answer",
            "response",
            "order",
            "proposed order",
            "subpoena",
            "affidavit",
            "declaration",
            "stipulation",
            "notice of removal",
            "discovery request",
            "interrogatories",
            "rule to show cause",
            "writ of attachment",
            "judgment",
        ]
        is_centered = paragraph.alignment == WD_ALIGN_PARAGRAPH.CENTER
        alpha_chars = [c for c in text if c.isalpha()]
        is_upperish = text == text.upper() or (
            sum(ch.isupper() for ch in text if ch.isalpha()) >= max(5, int(len(alpha_chars) * 0.7))
            if alpha_chars
            else False
        )
        return (is_centered or is_upperish) and any(term in lowered for term in title_terms)

    def _detect_caption_indexes(self, paragraphs) -> List[int]:
        indexes: List[int] = []
        for idx, p in enumerate(paragraphs[:20]):
            text = (p.text or "").strip()
            if not text:
                continue
            lower = text.lower()
            if any(token in lower for token in ["versus", "v.", "plaintiff", "defendant", "no.", "section"]):
                indexes.append(idx)
        return indexes

    def _detect_signature_block(self, paragraphs) -> tuple[Optional[int], Optional[int], Optional[int]]:
        start = None
        end = None
        represented_party_idx = None

        for idx in range(len(paragraphs) - 1, -1, -1):
            text = (paragraphs[idx].text or "").strip().lower()
            if not text:
                continue
            if any(marker in text for marker in ["respectfully submitted", "submitted by", "s/", "bar roll"]):
                start = idx
                break

        if start is not None:
            end = len(paragraphs) - 1
            for idx in range(start, len(paragraphs)):
                text = (paragraphs[idx].text or "").strip().lower()
                if any(marker in text for marker in ["certificate of service", "please serve"]):
                    end = idx - 1
                    break
            for idx in range(end, start - 1, -1):
                text = (paragraphs[idx].text or "").strip()
                if text and not text.lower().startswith(("certificate of service", "please serve")):
                    represented_party_idx = idx
                    break

        return start, end, represented_party_idx


    def _detect_case_info_header_indexes(self, paragraphs) -> List[int]:
        matches: List[int] = []
        for idx, paragraph in enumerate(paragraphs[:40]):
            text = (paragraph.text or "").strip().lower()
            if not text:
                continue
            if len(matches) == 0 and text.startswith("property:"):
                matches.append(idx)
                continue
            if len(matches) == 1 and idx == matches[-1] + 1 and text.startswith("case no.:"):
                matches.append(idx)
                continue
            if len(matches) == 2 and idx == matches[-1] + 1 and text.startswith("description:"):
                matches.append(idx)
                break
            if matches:
                matches = []
        return matches if len(matches) == 3 else []

    def _detect_please_serve_index(self, paragraphs) -> Optional[int]:
        for idx, paragraph in enumerate(paragraphs):
            text = (paragraph.text or "").strip().lower()
            if text.startswith("please serve"):
                return idx
        return None

    def _detect_deputy_clerk_index(self, paragraphs) -> Optional[int]:
        for idx, paragraph in enumerate(paragraphs):
            text = (paragraph.text or "").strip().lower()
            if "deputy clerk" in text:
                return idx
        return None

    def _detect_service_section(self, paragraphs) -> Optional[int]:
        for idx, p in enumerate(paragraphs):
            text = (p.text or "").strip().lower()
            if "certificate of service" in text or "please serve" in text:
                return idx
        return None


def get_supported_document_types() -> List[str]:
    """Return the supported document types exposed by the current analyzer."""
    return sorted(MOTION_PATTERNS.keys())
