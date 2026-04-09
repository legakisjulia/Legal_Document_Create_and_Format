"""Document drafting helpers built on top of the existing formatter pipeline."""
from __future__ import annotations

import os
import re
import subprocess
import tempfile
import time
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Dict, Iterable, List, Optional

from docx import Document
from docx.document import Document as DocumentType
from docx.enum.section import WD_SECTION_START
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt

from .analyzer import StructureAnalyzer, get_supported_document_types
from .corrections_store import CorrectionsStore


PARTY_ROLES = [
    "Plaintiff",
    "Defendant",
    "Petitioner",
    "Respondent",
    "Applicant",
    "Appellant",
    "Appellee",
    "Intervenor",
    "Relator",
    "Defendant-In-Rule",
    "Plaintiff-In-Rule",
]


@dataclass
class ContextValue:
    value: str
    source_count: int = 0
    confirmed: bool = True
    source_label: str = "document"


@dataclass
class PartyEntry:
    name: str
    role: str
    source_count: int = 0
    confirmed: bool = True
    source_label: str = "document"


@dataclass
class AttorneyEntry:
    name: str
    represents: str = ""
    firm_name: str = ""
    address: str = ""
    source_count: int = 0
    confirmed: bool = True
    source_label: str = "document"


@dataclass
class CaseContext:
    full_case_name: ContextValue = field(default_factory=lambda: ContextValue("", 0, False))
    case_number: ContextValue = field(default_factory=lambda: ContextValue("", 0, False))
    court_name: ContextValue = field(default_factory=lambda: ContextValue("", 0, False))
    division: ContextValue = field(default_factory=lambda: ContextValue("", 0, False))
    judge_name: ContextValue = field(default_factory=lambda: ContextValue("", 0, False))
    parties: List[PartyEntry] = field(default_factory=list)
    attorneys: List[AttorneyEntry] = field(default_factory=list)
    other_consistent_info: Dict[str, ContextValue] = field(default_factory=dict)
    source_documents: List[str] = field(default_factory=list)
    source_folder_paths: List[str] = field(default_factory=list)

    def has_unconfirmed_items(self) -> bool:
        scalar_values = [
            self.full_case_name,
            self.case_number,
            self.court_name,
            self.division,
            self.judge_name,
            *self.other_consistent_info.values(),
        ]
        if any(item.value and not item.confirmed for item in scalar_values):
            return True
        if any(not party.confirmed for party in self.parties):
            return True
        if any(not attorney.confirmed for attorney in self.attorneys):
            return True
        return False

    def provenance_summary(self) -> List[str]:
        lines: List[str] = []
        scalar_items = [
            ("Case name", self.full_case_name),
            ("Case number", self.case_number),
            ("Court", self.court_name),
            ("Division", self.division),
            ("Judge", self.judge_name),
        ]
        for label, item in scalar_items:
            if item.value:
                lines.append(f"{label}: {item.source_label}")
        if self.parties:
            labels = sorted({party.source_label for party in self.parties if party.source_label})
            lines.append(f"Parties: {', '.join(labels)}")
        if self.attorneys:
            labels = sorted({attorney.source_label for attorney in self.attorneys if attorney.source_label})
            lines.append(f"Attorneys: {', '.join(labels)}")
        for key, value in self.other_consistent_info.items():
            if value.value:
                lines.append(f"{key}: {value.source_label}")
        return lines


@dataclass
class PatternLibrary:
    document_type: str
    example_count: int
    limited_examples: bool
    section_headers: List[str] = field(default_factory=list)
    opening_language: str = ""
    closing_language: str = ""
    caption_style_notes: str = ""
    recurring_boilerplate: List[str] = field(default_factory=list)
    citation_examples: List[str] = field(default_factory=list)
    source_paths: List[str] = field(default_factory=list)


@dataclass
class DraftPreparationResult:
    case_context: CaseContext
    pattern_library: PatternLibrary
    applicable_corrections: List[dict]
    source_folder_paths: List[str]


@dataclass
class ClerkLookupResult:
    case_context: CaseContext
    error_message: str = ""
    attempted: bool = False
    used_case_number: str = ""


class DraftingService:
    """Extracts case context, learns loose patterns from prior files, and drafts new .docx files."""

    def __init__(self, base_dir: Optional[str] = None, corrections_store: Optional[CorrectionsStore] = None) -> None:
        self.base_dir = Path(base_dir) if base_dir else Path(__file__).resolve().parents[2]
        self.analyzer = StructureAnalyzer()
        self.corrections_store = corrections_store or CorrectionsStore()

    def get_supported_document_types(self) -> List[str]:
        return get_supported_document_types()

    def validate_folder_path(self, folder_path: str) -> Path:
        candidate = Path(folder_path.strip())
        if not candidate.exists():
            raise ValueError("The folder path was not found. Check the G: drive path and try again.")
        if not candidate.is_dir():
            raise ValueError("The path exists, but it is not a folder.")
        try:
            next(candidate.iterdir(), None)
        except PermissionError as exc:
            raise ValueError("The folder exists, but this app cannot access it right now.") from exc
        except OSError as exc:
            raise ValueError("The folder could not be read. Confirm that the G: drive is connected and accessible.") from exc
        return candidate

    def prepare_draft(self, folder_path: str, document_type: str) -> DraftPreparationResult:
        validated_folder = self.validate_folder_path(folder_path)
        source_folders = self._resolve_accessible_source_folders(validated_folder)
        docx_paths = self._list_docx_files(source_folders)
        if not docx_paths:
            raise ValueError("No .docx files were found in the accessible source folders for this case.")

        case_context = self._extract_case_context(docx_paths, source_folders)
        pattern_library = self._build_pattern_library(document_type=document_type, source_folders=source_folders)
        applicable_corrections = [
            {
                "id": entry.id,
                "timestamp": entry.timestamp,
                "document_type": entry.document_type,
                "correction_text": entry.correction_text,
                "workflow_origin": entry.workflow_origin,
            }
            for entry in self.corrections_store.get_relevant_corrections(document_type)
        ]
        return DraftPreparationResult(
            case_context=case_context,
            pattern_library=pattern_library,
            applicable_corrections=applicable_corrections,
            source_folder_paths=[str(path) for path in source_folders],
        )

    def case_context_requires_case_number_lookup(self, case_context: CaseContext) -> bool:
        return (
            not case_context.case_number.value.strip()
            or not case_context.parties
            or not case_context.judge_name.value.strip()
        )

    def enrich_case_context_from_remote_access(self, case_context: CaseContext, case_number: str) -> ClerkLookupResult:
        normalized_case_number = case_number.strip()
        if not normalized_case_number:
            return ClerkLookupResult(case_context=case_context, error_message="A case number is required before the Orleans Civil Clerk lookup can run.", attempted=False)

        if not case_context.case_number.value.strip():
            case_context.case_number = ContextValue(normalized_case_number, source_count=1, confirmed=False, source_label="manual entry")

        try:
            scraped_context = self._fetch_case_context_from_remote_access(normalized_case_number)
        except Exception as exc:
            return ClerkLookupResult(
                case_context=case_context,
                error_message=(
                    "The Orleans Civil Clerk Remote Access lookup could not be completed. "
                    f"Reason: {exc}"
                ),
                attempted=True,
                used_case_number=normalized_case_number,
            )

        merged_context = self._merge_case_contexts(case_context, scraped_context)
        return ClerkLookupResult(
            case_context=merged_context,
            attempted=True,
            used_case_number=normalized_case_number,
        )

    def default_output_name(self, document_type: str, case_name: str) -> str:
        safe_type = self._slugify(document_type)
        safe_case = self._slugify(case_name or "UnknownCase")
        return f"DRAFT_{safe_type}_{safe_case}_{datetime.now().strftime('%Y-%m-%d')}.docx"

    def create_draft_document(
        self,
        document_type: str,
        case_context: CaseContext,
        pattern_library: PatternLibrary,
        save_path: str,
    ) -> str:
        document = Document()
        self._apply_base_document_formatting(document)
        self._write_caption(document, case_context)
        self._write_title(document, document_type)
        self._write_opening(document, document_type, case_context, pattern_library)
        self._write_sections(document, pattern_library, case_context)
        self._write_signature_block(document, case_context)
        self._write_certificate_of_service(document, case_context)
        self._enforce_times_new_roman_everywhere(document)
        self._apply_post_generation_layout_rules(document)

        output_path = Path(save_path)
        output_path.parent.mkdir(parents=True, exist_ok=True)
        document.save(output_path)
        return str(output_path)

    def create_temp_draft_document(
        self,
        document_type: str,
        case_context: CaseContext,
        pattern_library: PatternLibrary,
        temp_dir: str,
    ) -> str:
        temp_path = Path(temp_dir) / self.default_output_name(document_type, case_context.full_case_name.value or "UnknownCase")
        return self.create_draft_document(document_type, case_context, pattern_library, str(temp_path))

    def _resolve_accessible_source_folders(self, folder: Path) -> List[Path]:
        folders: List[Path] = []
        sibling = self._find_pleadings_orders_sibling(folder)
        if sibling is not None:
            folders.append(sibling)
        if folder not in folders:
            folders.append(folder)
        accessible: List[Path] = []
        for candidate in folders:
            try:
                next(candidate.iterdir(), None)
                accessible.append(candidate)
            except (OSError, PermissionError):
                continue
        return accessible

    def _find_pleadings_orders_sibling(self, folder: Path) -> Optional[Path]:
        parent = folder.parent
        if not parent.exists() or not parent.is_dir():
            return None
        candidates: List[tuple[int, Path]] = []
        for item in parent.iterdir():
            if not item.is_dir() or item == folder:
                continue
            normalized = re.sub(r"\s+", " ", item.name.lower()).strip()
            score = 0
            if "pleading" in normalized:
                score += 1
            if "order" in normalized:
                score += 1
            if normalized in {"pleadings and orders", "pleadings & orders"}:
                score += 2
            if score:
                candidates.append((score, item))
        candidates.sort(key=lambda item: (-item[0], item[1].name.lower()))
        for _, candidate in candidates:
            try:
                if any(p.suffix.lower() == ".docx" and not p.name.startswith("~$") for p in candidate.iterdir()):
                    return candidate
            except (OSError, PermissionError):
                continue
        return None

    def _list_docx_files(self, source_folders: Iterable[Path]) -> List[Path]:
        files: List[Path] = []
        seen: set[str] = set()
        for folder in source_folders:
            try:
                folder_files = sorted(
                    p for p in folder.glob("*.docx") if p.is_file() and not p.name.startswith("~$")
                )
            except (OSError, PermissionError):
                continue
            for path in folder_files:
                resolved = str(path.resolve())
                if resolved not in seen:
                    files.append(path)
                    seen.add(resolved)
        return files

    def _extract_case_context(self, docx_paths: List[Path], source_folders: List[Path]) -> CaseContext:
        full_case_name_counter: Counter[str] = Counter()
        case_number_counter: Counter[str] = Counter()
        court_counter: Counter[str] = Counter()
        division_counter: Counter[str] = Counter()
        judge_counter: Counter[str] = Counter()
        party_counter: Counter[tuple[str, str]] = Counter()
        attorney_counter: Counter[tuple[str, str, str, str]] = Counter()
        other_info_counter: Dict[str, Counter[str]] = defaultdict(Counter)

        source_documents: List[str] = []
        total_docs = 0

        for path in docx_paths:
            try:
                document = Document(str(path))
            except Exception:
                continue
            total_docs += 1
            source_documents.append(path.name)
            paragraphs = [p.text.strip() for p in document.paragraphs if p.text and p.text.strip()]
            text = "\n".join(paragraphs)

            case_name = self._extract_case_name(paragraphs)
            case_number = self._extract_case_number(text)
            court_name = self._extract_court_name(paragraphs)
            division = self._extract_division(text)
            judge_name = self._extract_judge_name(text)
            parties = self._extract_parties(paragraphs)
            attorneys = self._extract_attorneys(paragraphs)
            other_info = self._extract_other_consistent_info(text)

            if case_name:
                full_case_name_counter[case_name] += 1
            if case_number:
                case_number_counter[case_number] += 1
            if court_name:
                court_counter[court_name] += 1
            if division:
                division_counter[division] += 1
            if judge_name:
                judge_counter[judge_name] += 1
            for party in parties:
                party_counter[(party.name, party.role)] += 1
            for attorney in attorneys:
                attorney_counter[(attorney.name, attorney.represents, attorney.firm_name, attorney.address)] += 1
            for key, value in other_info.items():
                if value:
                    other_info_counter[key][value] += 1

        context = CaseContext(
            full_case_name=self._pick_context_value(full_case_name_counter, total_docs),
            case_number=self._pick_context_value(case_number_counter, total_docs),
            court_name=self._pick_context_value(court_counter, total_docs),
            division=self._pick_context_value(division_counter, total_docs),
            judge_name=self._pick_context_value(judge_counter, total_docs),
            source_documents=source_documents,
            source_folder_paths=[str(path) for path in source_folders],
        )

        context.parties = [
            PartyEntry(
                name=name,
                role=role,
                source_count=count,
                confirmed=(count == total_docs and total_docs > 0),
                source_label="document",
            )
            for (name, role), count in party_counter.most_common()
        ]

        context.attorneys = [
            AttorneyEntry(
                name=name,
                represents=represents,
                firm_name=firm,
                address=address,
                source_count=count,
                confirmed=(count == total_docs and total_docs > 0),
                source_label="document",
            )
            for (name, represents, firm, address), count in attorney_counter.most_common()
        ]

        for key, counter in other_info_counter.items():
            if not counter:
                continue
            top_value, top_count = counter.most_common(1)[0]
            if top_count >= 3:
                context.other_consistent_info[key] = ContextValue(
                    value=top_value,
                    source_count=top_count,
                    confirmed=(top_count == total_docs and total_docs > 0),
                    source_label="document",
                )

        return context

    def _pick_context_value(self, counter: Counter[str], total_docs: int) -> ContextValue:
        if not counter:
            return ContextValue("", 0, False, "document")
        value, count = counter.most_common(1)[0]
        return ContextValue(value=value, source_count=count, confirmed=(count == total_docs and total_docs > 0), source_label="document")

    def _build_pattern_library(self, document_type: str, source_folders: Iterable[Path]) -> PatternLibrary:
        history_paths = self._collect_history_documents(document_type=document_type, source_folders=source_folders)
        header_counter: Counter[str] = Counter()
        opening_counter: Counter[str] = Counter()
        closing_counter: Counter[str] = Counter()
        caption_counter: Counter[str] = Counter()
        boilerplate_counter: Counter[str] = Counter()
        citation_counter: Counter[str] = Counter()

        for weight, path in history_paths:
            try:
                document = Document(str(path))
            except Exception:
                continue
            paragraphs = [p.text.strip() for p in document.paragraphs if p.text and p.text.strip()]
            if not paragraphs:
                continue
            context = self.analyzer.analyze(document)
            headers = self._extract_section_headers(paragraphs, context.title_index)
            opening = self._extract_opening_language(paragraphs, context)
            closing = self._extract_closing_language(paragraphs, context)
            caption_style = self._extract_caption_style(paragraphs, context)
            boilerplate = self._extract_recurring_boilerplate(paragraphs)
            citations = self._extract_citation_lines(paragraphs)

            for header in headers:
                header_counter[header] += weight
            if opening:
                opening_counter[opening] += weight
            if closing:
                closing_counter[closing] += weight
            if caption_style:
                caption_counter[caption_style] += weight
            for paragraph in boilerplate:
                boilerplate_counter[paragraph] += weight
            for citation in citations:
                citation_counter[citation] += weight

        return PatternLibrary(
            document_type=document_type,
            example_count=len(history_paths),
            limited_examples=len(history_paths) < 3,
            section_headers=[header for header, _ in header_counter.most_common(8)],
            opening_language=(opening_counter.most_common(1)[0][0] if opening_counter else ""),
            closing_language=(closing_counter.most_common(1)[0][0] if closing_counter else ""),
            caption_style_notes=(caption_counter.most_common(1)[0][0] if caption_counter else ""),
            recurring_boilerplate=[text for text, _ in boilerplate_counter.most_common(5)],
            citation_examples=[text for text, _ in citation_counter.most_common(5)],
            source_paths=[str(path) for _, path in history_paths],
        )

    def _collect_history_documents(self, document_type: str, source_folders: Iterable[Path]) -> List[tuple[int, Path]]:
        candidate_paths: Dict[str, Path] = {}
        outputs_dir = self.base_dir / "outputs"
        search_roots = [outputs_dir, *list(source_folders)]
        for root in search_roots:
            if not root.exists() or not root.is_dir():
                continue
            try:
                paths = list(root.glob("*.docx"))
            except (OSError, PermissionError):
                continue
            for path in paths:
                if path.name.startswith("~$"):
                    continue
                candidate_paths[str(path.resolve())] = path

        filtered: List[Path] = []
        for path in candidate_paths.values():
            try:
                document = Document(str(path))
            except Exception:
                continue
            detected_type = self.analyzer.analyze(document).motion_type
            if (detected_type or "").strip().lower() == document_type.strip().lower():
                filtered.append(path)

        filtered.sort(key=lambda item: item.stat().st_mtime if item.exists() else 0, reverse=True)
        weighted: List[tuple[int, Path]] = []
        for index, path in enumerate(filtered):
            weighted.append((max(1, len(filtered) - index), path))
        return weighted

    def _extract_case_name(self, paragraphs: List[str]) -> str:
        for line in paragraphs[:20]:
            normalized = re.sub(r"\s+", " ", line).strip()
            if re.search(r"\bversus\b|\bv\.?\b", normalized, re.IGNORECASE):
                normalized = re.sub(r"\bversus\b", "v.", normalized, flags=re.IGNORECASE)
                normalized = re.sub(r"\s+", " ", normalized).strip()
                return normalized
        joined = "\n".join(paragraphs[:20])
        match = re.search(r"([A-Z][A-Za-z0-9,.'()&\-\s]+?)\s+v\.?\s+([A-Z][A-Za-z0-9,.'()&\-\s]+)", joined, re.IGNORECASE)
        if match:
            return f"{match.group(1).strip()} v. {match.group(2).strip()}"
        caption_lines: List[str] = []
        for line in paragraphs[:20]:
            lower = line.lower()
            if any(token in lower for token in ["plaintiff", "defendant", "petitioner", "respondent"]) and len(line) < 120:
                caption_lines.append(line)
        if caption_lines:
            return " | ".join(caption_lines[:4])
        return ""

    def _extract_case_number(self, text: str) -> str:
        match = re.search(r"(?:case\s+no\.?|docket\s+no\.?|no\.?)\s*[:#]?\s*([A-Za-z0-9\-]+)", text, re.IGNORECASE)
        return match.group(1).strip() if match else ""

    def _extract_court_name(self, paragraphs: List[str]) -> str:
        for line in paragraphs[:20]:
            upper = line.upper()
            if "COURT" in upper and ("DISTRICT" in upper or "PARISH" in upper or "STATE OF" in upper):
                return re.sub(r"\s+", " ", line).strip()
        return ""

    def _extract_division(self, text: str) -> str:
        match = re.search(r"(?:division|section)\s*[:#]?\s*([A-Za-z0-9\-]+)", text, re.IGNORECASE)
        return match.group(1).strip() if match else ""

    def _extract_judge_name(self, text: str) -> str:
        patterns = [
            r"(?:judge|division [A-Za-z0-9\-]+)\s*[:\-]?\s*(Hon\.?\s+[A-Z][A-Za-z\.\s]+)",
            r"before\s+the\s+honorable\s+([A-Z][A-Za-z\.\s]+)",
            r"honorable\s+([A-Z][A-Za-z\.\s]+)",
        ]
        for pattern in patterns:
            match = re.search(pattern, text, re.IGNORECASE)
            if match:
                judge = re.sub(r"\s+", " ", match.group(1)).strip(" ,.;")
                if judge:
                    return judge
        return ""

    def _extract_parties(self, paragraphs: List[str]) -> List[PartyEntry]:
        parties: Dict[tuple[str, str], PartyEntry] = {}
        for line in paragraphs[:40]:
            normalized = re.sub(r"\s+", " ", line).strip()
            for role in PARTY_ROLES:
                pattern = rf"^(.*?)\b{re.escape(role)}\b.*$"
                match = re.search(pattern, normalized, re.IGNORECASE)
                if match:
                    name = match.group(1).strip(" ,.;:")
                    if name and len(name) > 2:
                        key = (name, role)
                        parties[key] = PartyEntry(name=name, role=role)
        return list(parties.values())

    def _extract_attorneys(self, paragraphs: List[str]) -> List[AttorneyEntry]:
        attorneys: List[AttorneyEntry] = []
        current_name = ""
        current_firm = ""
        current_address_parts: List[str] = []
        current_represents = ""

        def flush() -> None:
            if current_name:
                attorneys.append(
                    AttorneyEntry(
                        name=current_name,
                        represents=current_represents,
                        firm_name=current_firm,
                        address=", ".join(part for part in current_address_parts if part),
                    )
                )

        for line in paragraphs:
            normalized = re.sub(r"\s+", " ", line).strip()
            if not normalized:
                continue
            if re.search(r"bar\s+roll|attorney\s+for|counsel\s+for|respectfully submitted|/s/", normalized, re.IGNORECASE):
                if "attorney for" in normalized.lower() or "counsel for" in normalized.lower():
                    current_represents = normalized
                continue
            if self._looks_like_person_name(normalized):
                if current_name:
                    flush()
                    current_firm = ""
                    current_address_parts = []
                    current_represents = ""
                current_name = normalized
                continue
            if current_name and self._looks_like_firm_name(normalized) and not current_firm:
                current_firm = normalized
                continue
            if current_name and self._looks_like_address_line(normalized):
                current_address_parts.append(normalized)
                continue
        if current_name:
            flush()

        unique: Dict[tuple[str, str, str, str], AttorneyEntry] = {}
        for attorney in attorneys:
            key = (attorney.name, attorney.represents, attorney.firm_name, attorney.address)
            unique[key] = attorney
        return list(unique.values())

    def _extract_other_consistent_info(self, text: str) -> Dict[str, str]:
        details: Dict[str, str] = {}
        for label, pattern in {
            "Clerk": r"(?:deputy\s+clerk|clerk)\s*[:\-]?\s*([A-Z][A-Za-z\.\s]+)",
            "Hearing Date": r"(?:hearing\s+date|submission\s+date)\s*[:\-]?\s*([A-Za-z0-9,\-/\s]+)",
            "Division Judge": r"(?:division\s+judge|judge)\s*[:\-]?\s*([A-Z][A-Za-z\.\s]+)",
        }.items():
            match = re.search(pattern, text, re.IGNORECASE)
            if match:
                details[label] = re.sub(r"\s+", " ", match.group(1)).strip(" ,.;")
        return details

    def _extract_section_headers(self, paragraphs: List[str], title_index: Optional[int]) -> List[str]:
        headers: List[str] = []
        start_index = (title_index + 1) if title_index is not None else 0
        for line in paragraphs[start_index:]:
            if len(line) > 120:
                continue
            stripped = line.strip()
            if not stripped:
                continue
            if stripped == stripped.upper() and len(stripped.split()) <= 8:
                if not self._looks_like_firm_name(stripped):
                    headers.append(stripped)
                continue
            if re.match(r"^(I|II|III|IV|V|VI|VII|VIII|IX|X)\.", stripped):
                headers.append(stripped)
                continue
            if stripped.endswith(":") and len(stripped.split()) <= 10:
                headers.append(stripped)
        deduped: List[str] = []
        seen: set[str] = set()
        for header in headers:
            key = header.lower()
            if key not in seen:
                deduped.append(header)
                seen.add(key)
        return deduped

    def _extract_opening_language(self, paragraphs: List[str], context) -> str:
        if context.title_index is None:
            return ""
        start = context.title_index + 1
        end = context.signature_start_index or len(paragraphs)
        body = [p for p in paragraphs[start:end] if len(p.split()) > 6]
        return body[0] if body else ""

    def _extract_closing_language(self, paragraphs: List[str], context) -> str:
        start = context.title_index + 1 if context.title_index is not None else 0
        end = context.signature_start_index or len(paragraphs)
        body = [p for p in paragraphs[start:end] if len(p.split()) > 6]
        return body[-1] if body else ""

    def _extract_caption_style(self, paragraphs: List[str], context) -> str:
        if not context.caption_paragraph_indexes:
            return ""
        snippet = [paragraphs[idx] for idx in context.caption_paragraph_indexes[:5] if idx < len(paragraphs)]
        return " | ".join(snippet)

    def _extract_recurring_boilerplate(self, paragraphs: List[str]) -> List[str]:
        boilerplate: List[str] = []
        for paragraph in paragraphs:
            if len(paragraph.split()) < 7:
                continue
            if "respectfully submitted" in paragraph.lower() or "certificate of service" in paragraph.lower():
                boilerplate.append(paragraph)
            elif re.search(r"comes now|moves this honorable court|prays that", paragraph, re.IGNORECASE):
                boilerplate.append(paragraph)
        return boilerplate[:5]

    def _extract_citation_lines(self, paragraphs: List[str]) -> List[str]:
        lines: List[str] = []
        for paragraph in paragraphs:
            if re.search(r"\bv\.?\b.*\d+\s*(So\.|F\.|U\.S\.|WL)", paragraph):
                lines.append(paragraph)
        return lines[:5]

    def _apply_base_document_formatting(self, document: DocumentType) -> None:
        section = document.sections[0]
        section.page_width = Inches(8.5)
        section.page_height = Inches(14)
        section.top_margin = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin = Inches(1)
        section.right_margin = Inches(1)

        normal_style = document.styles["Normal"]
        normal_style.font.name = "Times New Roman"
        if normal_style._element.rPr is None:
            normal_style._element.get_or_add_rPr()
        normal_style._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
        normal_style.font.size = Pt(12)

    def _write_caption(self, document: DocumentType, context: CaseContext) -> None:
        if context.court_name.value:
            para = document.add_paragraph(context.court_name.value.upper())
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in para.runs:
                run.bold = True
        if context.division.value:
            para = document.add_paragraph(f"Division/Section: {context.division.value}")
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if context.judge_name.value:
            para = document.add_paragraph(f"Judge: {context.judge_name.value}")
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER

        plaintiff_name, defendant_name = self._resolve_case_header_parties(context)
        if plaintiff_name or defendant_name:
            plaintiff_para = document.add_paragraph(plaintiff_name or "[PLAINTIFF NAME]")
            plaintiff_para.paragraph_format.left_indent = Inches(0.5)
            versus_para = document.add_paragraph("V.")
            versus_para.paragraph_format.left_indent = Inches(1.0)
            defendant_para = document.add_paragraph(defendant_name or "[DEFENDANT NAME]")
            defendant_para.paragraph_format.left_indent = Inches(1.0)
        elif context.full_case_name.value:
            document.add_paragraph(context.full_case_name.value)

        if context.case_number.value:
            document.add_paragraph(f"Case No.: {context.case_number.value}")
        document.add_paragraph("")

    def _write_title(self, document: DocumentType, document_type: str) -> None:
        title = document.add_paragraph(document_type.upper())
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in title.runs:
            run.bold = True
            run.underline = True
        document.add_paragraph("")

    def _write_opening(self, document: DocumentType, document_type: str, case_context: CaseContext, pattern_library: PatternLibrary) -> None:
        opening = pattern_library.opening_language.strip()
        if not opening:
            case_name = case_context.full_case_name.value or "this matter"
            opening = (
                f"NOW INTO COURT, through undersigned counsel, comes the filing party in {case_name}, "
                f"who submits this {document_type} and states as follows:"
            )
        document.add_paragraph(opening)
        document.add_paragraph(
            "[ATTORNEY TO COMPLETE — INSERT CASE-SPECIFIC FACTS, PROCEDURAL HISTORY, AND ANY JURISDICTION-SPECIFIC "
            "LEGAL STANDARD REQUIRED FOR THIS FILING.]"
        )

    def _write_sections(self, document: DocumentType, pattern_library: PatternLibrary, case_context: CaseContext) -> None:
        headers = pattern_library.section_headers or [
            "FACTUAL BACKGROUND",
            "PROCEDURAL HISTORY",
            "ARGUMENT",
            "PRAYER FOR RELIEF",
        ]
        citation_block = (
            pattern_library.citation_examples[0]
            if pattern_library.citation_examples and self._case_name_appears_in_citation_source(case_context, pattern_library)
            else "[ATTORNEY TO COMPLETE — INSERT ANY NEEDED CASE CITATIONS OR AUTHORITIES. DO NOT RELY ON GENERATED CITATIONS.]"
        )
        for header in headers:
            para = document.add_paragraph(header)
            for run in para.runs:
                run.bold = True
            placeholder = self._placeholder_for_header(header)
            document.add_paragraph(placeholder)
            if "argument" in header.lower() or "law" in header.lower():
                document.add_paragraph(citation_block)

        if pattern_library.recurring_boilerplate:
            para = document.add_paragraph("RECURRENT BOILERPLATE")
            for run in para.runs:
                run.bold = True
            for text in pattern_library.recurring_boilerplate[:2]:
                document.add_paragraph(text)

    def _write_signature_block(self, document: DocumentType, case_context: CaseContext) -> None:
        document.add_paragraph("")
        intro_para = document.add_paragraph("Respectfully submitted,")
        intro_para.paragraph_format.keep_with_next = True
        signature_para = document.add_paragraph("_______________________________")
        signature_para.paragraph_format.keep_with_next = True
        if case_context.attorneys:
            attorney = case_context.attorneys[0]
            name_para = document.add_paragraph(attorney.name)
            name_para.paragraph_format.keep_with_next = True
            if attorney.firm_name:
                firm_para = document.add_paragraph(attorney.firm_name)
                firm_para.paragraph_format.keep_with_next = True
            if attorney.address:
                address_para = document.add_paragraph(attorney.address)
                address_para.paragraph_format.keep_with_next = True
            if attorney.represents:
                document.add_paragraph(attorney.represents)
        else:
            placeholder_name = document.add_paragraph("[ATTORNEY TO COMPLETE — INSERT COUNSEL NAME]")
            placeholder_name.paragraph_format.keep_with_next = True
            placeholder_firm = document.add_paragraph("[ATTORNEY TO COMPLETE — INSERT LAW FIRM NAME AND ADDRESS]")
            placeholder_firm.paragraph_format.keep_with_next = True
            document.add_paragraph("[ATTORNEY TO COMPLETE — IDENTIFY PARTY REPRESENTED]")

    def _write_certificate_of_service(self, document: DocumentType, case_context: CaseContext) -> None:
        document.add_paragraph("")
        heading = document.add_paragraph("CERTIFICATE OF SERVICE")
        heading.paragraph_format.keep_with_next = True
        for run in heading.runs:
            run.bold = True
        today_text = datetime.now().strftime("%B %d, %Y").replace(" 0", " ")
        body = document.add_paragraph(
            f"I hereby certify that a copy of the foregoing was served on all counsel of record on this {today_text}."
        )
        body.paragraph_format.keep_with_next = True
        cos_sig = document.add_paragraph("_______________________________")
        cos_sig.paragraph_format.keep_with_next = True
        if case_context.attorneys:
            document.add_paragraph(case_context.attorneys[0].name)
        else:
            document.add_paragraph("[ATTORNEY TO COMPLETE — INSERT COUNSEL NAME]")

    def _resolve_case_header_parties(self, context: CaseContext) -> tuple[str, str]:
        plaintiff = ""
        defendant = ""
        for party in context.parties:
            role = (party.role or "").lower()
            if not plaintiff and any(token in role for token in ["plaintiff", "petitioner", "appellant"]):
                plaintiff = party.name
            if not defendant and any(token in role for token in ["defendant", "respondent", "appellee"]):
                defendant = party.name
        if (not plaintiff or not defendant) and context.full_case_name.value:
            normalized = context.full_case_name.value.replace(" versus ", " v. ")
            match = re.split(r"\bv\.?\b", normalized, maxsplit=1, flags=re.IGNORECASE)
            if len(match) == 2:
                plaintiff = plaintiff or match[0].strip(" ,;")
                defendant = defendant or match[1].strip(" ,;")
        return plaintiff, defendant

    def _enforce_times_new_roman_everywhere(self, document: DocumentType) -> None:
        normal_style = document.styles["Normal"]
        normal_style.font.name = "Times New Roman"
        normal_style.font.size = Pt(12)
        if normal_style._element.rPr is None:
            normal_style._element.get_or_add_rPr()
        normal_style._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
        for paragraph in document.paragraphs:
            for run in paragraph.runs:
                run.font.name = "Times New Roman"
                run.font.size = Pt(12)
                rpr = run._element.get_or_add_rPr()
                rpr.rFonts.set(qn("w:ascii"), "Times New Roman")
                rpr.rFonts.set(qn("w:hAnsi"), "Times New Roman")
                rpr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
                rpr.rFonts.set(qn("w:cs"), "Times New Roman")

    def _apply_post_generation_layout_rules(self, document: DocumentType) -> None:
        paragraphs = document.paragraphs
        deputy_idx = None
        please_serve_idx = None
        case_info = []
        for idx, paragraph in enumerate(paragraphs):
            text = (paragraph.text or "").strip()
            lower = text.lower()
            if lower == "deputy clerk":
                deputy_idx = idx
            if lower.startswith("please serve"):
                please_serve_idx = idx
            if lower.startswith("property:") or lower.startswith("case no.:") or lower.startswith("description:"):
                case_info.append(idx)
            if text.startswith("________________"):
                for run in paragraph.runs:
                    run.bold = False
        if len(case_info) >= 3:
            for idx in case_info[:3]:
                paragraphs[idx].paragraph_format.line_spacing = 1.0
        if deputy_idx is not None:
            paragraphs[deputy_idx].text = "DEPUTY CLERK"
            paragraphs[deputy_idx].paragraph_format.line_spacing = 1.0
            if deputy_idx - 1 >= 0:
                paragraphs[deputy_idx - 1].paragraph_format.line_spacing = 1.0
            for idx in range(max(0, deputy_idx - 3), deputy_idx + 1):
                for run in paragraphs[idx].runs:
                    run.bold = False
                    run.italic = False
                    run.underline = False
        if please_serve_idx is not None:
            for idx in range(please_serve_idx + 1, len(paragraphs)):
                if (paragraphs[idx].text or "").strip():
                    paragraphs[idx].paragraph_format.line_spacing = 1.0
        cert_idx = None
        for idx, paragraph in enumerate(paragraphs):
            if "certificate of service" in (paragraph.text or "").strip().lower():
                cert_idx = idx
                break
        if cert_idx is not None:
            blank_run = 0
            for idx in range(cert_idx - 1, -1, -1):
                if (paragraphs[idx].text or "").strip():
                    break
                blank_run += 1
            if blank_run > 1:
                for idx in range(cert_idx - blank_run, cert_idx - 1):
                    paragraphs[idx].text = ""
            block_end = min(len(paragraphs) - 1, cert_idx + 3)
            for idx in range(cert_idx, block_end + 1):
                paragraphs[idx].paragraph_format.keep_together = True
                paragraphs[idx].paragraph_format.keep_with_next = idx < block_end
        sig_start = None
        for idx, paragraph in enumerate(paragraphs):
            if (paragraph.text or "").strip().lower().startswith("respectfully submitted"):
                sig_start = idx
                break
        if sig_start is not None:
            blank_run = 0
            for idx in range(sig_start - 1, -1, -1):
                if (paragraphs[idx].text or "").strip():
                    break
                blank_run += 1
            if blank_run > 1:
                for idx in range(sig_start - blank_run, sig_start - 1):
                    paragraphs[idx].text = ""
            block_end = min(len(paragraphs), sig_start + 6)
            for idx in range(sig_start, block_end):
                paragraphs[idx].paragraph_format.keep_together = True
                paragraphs[idx].paragraph_format.keep_with_next = idx < (block_end - 1)
            paragraphs[sig_start].paragraph_format.page_break_before = False

    def _case_name_appears_in_citation_source(self, case_context: CaseContext, pattern_library: PatternLibrary) -> bool:
        case_name = (case_context.full_case_name.value or "").lower()
        if not case_name:
            return False
        return any(case_name[:20] in citation.lower() for citation in pattern_library.citation_examples)

    def _placeholder_for_header(self, header: str) -> str:
        lowered = header.lower()
        if "fact" in lowered:
            return "[DESCRIBE FACTS SUPPORTING THIS SECTION, INCLUDING DATES, EVENTS, AND RECORD REFERENCES.]"
        if "procedur" in lowered:
            return "[DESCRIBE THE PROCEDURAL HISTORY, PRIOR FILINGS, AND RELEVANT HEARING OR SUBMISSION DATES.]"
        if "argument" in lowered or "law" in lowered:
            return "[INSERT ARGUMENT HERE — IDENTIFY EACH ELEMENT, THE SUPPORTING FACTS, AND THE CONTROLLING LEGAL STANDARD.]"
        if "relief" in lowered or "prayer" in lowered:
            return "[STATE THE EXACT RELIEF REQUESTED, INCLUDING ANY DEADLINES, AMOUNTS, OR SPECIFIC ORDERS SOUGHT.]"
        if "exhibit" in lowered:
            return "[ATTACH EXHIBIT A — DESCRIBE EXHIBIT AND EXPLAIN WHY IT IS NEEDED.]"
        return "[ATTORNEY TO COMPLETE — INSERT THE CASE-SPECIFIC CONTENT REQUIRED FOR THIS SECTION.]"

    def _looks_like_person_name(self, text: str) -> bool:
        if len(text.split()) not in {2, 3, 4}:
            return False
        if any(char.isdigit() for char in text):
            return False
        return all(part[:1].isupper() for part in text.split() if part)

    def _looks_like_firm_name(self, text: str) -> bool:
        keywords = ["LLC", "LLP", "APLC", "LAW", "FIRM", "OFFICE", "ATTORNEYS"]
        upper = text.upper()
        return any(keyword in upper for keyword in keywords)

    def _looks_like_address_line(self, text: str) -> bool:
        return bool(re.search(r"\d", text)) and (
            "," in text or re.search(r"\b(street|road|avenue|suite|floor|la\b|louisiana)\b", text, re.IGNORECASE)
        )

    def _slugify(self, value: str) -> str:
        cleaned = re.sub(r"[^A-Za-z0-9]+", "_", value.strip())
        cleaned = cleaned.strip("_")
        return cleaned[:80] or "Document"
