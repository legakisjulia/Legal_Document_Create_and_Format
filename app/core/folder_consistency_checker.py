"""Folder-based deterministic consistency checker for legal .docx files."""
from __future__ import annotations

from collections import Counter
from pathlib import Path
from typing import Iterable, List, Optional

from docx import Document
from docx.document import Document as DocumentType

from .folder_consistency_extractor import FolderConsistencyExtractor
from .folder_consistency_models import (
    CheckResult,
    Correction,
    ExpectedValues,
    ExtractedDocumentData,
    ReviewFlag,
)


class FolderConsistencyChecker:
    def __init__(self) -> None:
        self.extractor = FolderConsistencyExtractor()

    def run(self, target_path: str) -> CheckResult:
        target_file = Path(target_path)
        folder = target_file.parent

        reference_folder = self._find_reference_folder(target_file)

        if reference_folder is not None:
            all_docx_files = sorted(
                [p for p in reference_folder.glob("*.docx") if not p.name.startswith("~$") and p.is_file()]
            )
        else:
            all_docx_files = sorted(
                [p for p in folder.glob("*.docx") if not p.name.startswith("~$") and p.is_file()]
            )

        reference_files = [p for p in all_docx_files if p.resolve() != target_file.resolve()]
        if not reference_files:
            raise ValueError("No reference .docx files were found for the target document.")

        target_doc = Document(str(target_file))
        target_data = self.extractor.extract_document(target_doc, str(target_file))
        reference_data = [self.extractor.extract_from_path(str(path)) for path in reference_files]
        expected = self._build_expected_values(reference_data)

        corrections: List[Correction] = []
        flags: List[ReviewFlag] = []

        self._check_header(target_doc, target_data, expected, corrections, flags)
        self._check_signature_block(target_doc, target_data, expected, corrections, flags)
        self._check_representation(target_data, expected, flags)
        self._check_please_serve(target_data, expected, flags)

        corrected_output_path = str(folder / f"{target_file.stem}_consistency_checked.docx")
        report_output_path = str(folder / f"{target_file.stem}_consistency_report.docx")
        target_doc.save(corrected_output_path)

        return CheckResult(
            corrected_output_path=corrected_output_path,
            report_output_path=report_output_path,
            corrections=corrections,
            flags=flags,
            expected=expected,
        )

    def _find_reference_folder(self, target_file: Path) -> Optional[Path]:
        parent_dir = target_file.parent.parent
        if not parent_dir.exists() or not parent_dir.is_dir():
            return target_file.parent

        sibling_folders = []
        for item in parent_dir.iterdir():
            if item.is_dir():
                sibling_folders.append(item)

        matching_folders = []
        for folder in sibling_folders:
            folder_name = folder.name.lower()
            if "pleading" in folder_name or "order" in folder_name:
                matching_folders.append(folder)

        prioritized_folders = []
        for folder in matching_folders:
            folder_name = folder.name.lower()
            score = 0
            if "pleading" in folder_name:
                score += 1
            if "order" in folder_name:
                score += 1
            prioritized_folders.append((score, folder))

        prioritized_folders.sort(key=lambda item: (-item[0], item[1].name.lower()))

        for _, candidate_folder in prioritized_folders:
            try:
                candidate_docx_files = [
                    p for p in candidate_folder.glob("*.docx")
                    if not p.name.startswith("~$") and p.is_file()
                ]
                if candidate_docx_files:
                    return candidate_folder
            except OSError:
                continue

        return target_file.parent

    def _build_expected_values(self, reference_data: Iterable[ExtractedDocumentData]) -> ExpectedValues:
        refs = list(reference_data)
        return ExpectedValues(
            court_name=self._majority_value([d.header.court_name for d in refs]),
            case_name=self._majority_value([d.header.case_name for d in refs]),
            case_number=self._majority_value([d.header.case_number for d in refs]),
            attorney_names=self._majority_list([d.signature.attorney_names for d in refs]),
            bar_numbers=self._majority_list([d.signature.bar_numbers for d in refs]),
            firm_name=self._majority_value([d.signature.firm_name for d in refs]),
            representation_side=self._majority_value([d.representation.side for d in refs]),
        )

    def _check_header(
        self,
        document: DocumentType,
        target: ExtractedDocumentData,
        expected: ExpectedValues,
        corrections: List[Correction],
        flags: List[ReviewFlag],
    ) -> None:
        header_map = [
            ("court_name", "Document Header", "court name"),
            ("case_name", "Document Header", "case name"),
            ("case_number", "Document Header", "case number"),
        ]
        top_indexes = range(min(25, len(document.paragraphs)))

        for attr_name, section, label in header_map:
            current_value = getattr(target.header, attr_name)
            expected_value = getattr(expected, attr_name)
            if not expected_value:
                flags.append(ReviewFlag(section=section, message=f"Could not determine expected {label} from reference documents."))
                continue
            if current_value == expected_value:
                continue
            if current_value and self._all_references_agree(expected_value, current_value):
                idx = self._find_paragraph_containing_value(document, current_value, top_indexes)
                if idx is not None:
                    before = document.paragraphs[idx].text
                    document.paragraphs[idx].text = before.replace(current_value, expected_value, 1)
                    corrections.append(
                        Correction(
                            section=section,
                            message=f"Corrected {label} to match the rest of the folder.",
                            location=f"Paragraph {idx + 1}",
                            before=before,
                            after=document.paragraphs[idx].text,
                        )
                    )
                else:
                    flags.append(ReviewFlag(section=section, message=f"Detected inconsistent {label}, but could not find a safe paragraph-level replacement target."))
            else:
                flags.append(ReviewFlag(section=section, message=f"{label.title()} differs from reference documents, but confidence was not high enough to auto-correct."))

    def _check_signature_block(
        self,
        document: DocumentType,
        target: ExtractedDocumentData,
        expected: ExpectedValues,
        corrections: List[Correction],
        flags: List[ReviewFlag],
    ) -> None:
        sig = target.signature
        if sig.start_index is None or sig.end_index is None:
            flags.append(ReviewFlag(section="Signature Block", message="Could not confidently identify the signature block in the target document."))
            return

        paragraphs = document.paragraphs
        signature_range = range(sig.start_index, sig.end_index + 1)

        if expected.firm_name:
            if sig.firm_name != expected.firm_name:
                idx = self._find_paragraph_containing_value(document, sig.firm_name, signature_range) if sig.firm_name else None
                if idx is not None:
                    before = paragraphs[idx].text
                    paragraphs[idx].text = before.replace(sig.firm_name, expected.firm_name, 1)
                    corrections.append(
                        Correction(
                            section="Signature Block",
                            message="Corrected firm name to match the reference documents.",
                            location=f"Paragraph {idx + 1}",
                            before=before,
                            after=paragraphs[idx].text,
                        )
                    )
                else:
                    flags.append(ReviewFlag(section="Signature Block", message="Firm name differs from the folder consensus, but no safe replacement target was found."))

        if expected.attorney_names:
            current_names = list(sig.attorney_names)
            missing_names = [name for name in expected.attorney_names if name not in current_names]
            extra_names = [name for name in current_names if name not in expected.attorney_names]
            if missing_names or extra_names:
                flags.append(
                    ReviewFlag(
                        section="Signature Block",
                        message=(
                            "Attorney names in the signature block do not match the folder consensus exactly. "
                            f"Missing: {', '.join(missing_names) if missing_names else 'None'}. "
                            f"Unexpected: {', '.join(extra_names) if extra_names else 'None'}."
                        ),
                        location=f"Paragraphs {sig.start_index + 1}-{sig.end_index + 1}",
                    )
                )

        if expected.bar_numbers:
            current_bars = list(sig.bar_numbers)
            if sorted(current_bars) != sorted(expected.bar_numbers):
                flags.append(
                    ReviewFlag(
                        section="Signature Block",
                        message=(
                            "Bar numbers in the signature block do not match the folder consensus exactly. "
                            f"Expected: {', '.join(expected.bar_numbers)} | Found: {', '.join(current_bars) if current_bars else 'None'}"
                        ),
                        location=f"Paragraphs {sig.start_index + 1}-{sig.end_index + 1}",
                    )
                )

        if sig.respectfully_index is None:
            flags.append(ReviewFlag(section="Signature Block", message='The signature block does not contain a clear "Respectfully submitted" line.'))

    def _check_representation(
        self,
        target: ExtractedDocumentData,
        expected: ExpectedValues,
        flags: List[ReviewFlag],
    ) -> None:
        if not expected.representation_side:
            flags.append(ReviewFlag(section="Party Representation", message="Could not determine whether the folder consistently represents Plaintiff or Defendant."))
            return

        if target.representation.side != expected.representation_side:
            flags.append(
                ReviewFlag(
                    section="Party Representation",
                    message=(
                        f"Target document appears to represent {target.representation.side or 'an uncertain side'}, "
                        f"but the rest of the folder indicates {expected.representation_side}. No auto-correction was made."
                    ),
                )
            )

    def _check_please_serve(
        self,
        target: ExtractedDocumentData,
        expected: ExpectedValues,
        flags: List[ReviewFlag],
    ) -> None:
        current_names = target.please_serve.attorney_names
        current_bars = target.please_serve.bar_numbers

        if target.please_serve.start_index is None:
            flags.append(ReviewFlag(section="Please Serve", message="No Please Serve / Certificate of Service block was detected."))
            return

        missing_names = [name for name in expected.attorney_names if name not in current_names]
        missing_bars = [bar for bar in expected.bar_numbers if bar not in current_bars]

        if missing_names or missing_bars:
            message_parts = []
            if missing_names:
                message_parts.append(f"missing attorney names: {', '.join(missing_names)}")
            if missing_bars:
                message_parts.append(f"missing bar numbers: {', '.join(missing_bars)}")
            flags.append(
                ReviewFlag(
                    section="Please Serve",
                    message="Please Serve block may be incomplete; " + "; ".join(message_parts) + ".",
                    location=f"Paragraphs {target.please_serve.start_index + 1}-{target.please_serve.end_index + 1}",
                )
            )

    def _majority_value(self, values: Iterable[Optional[str]]) -> Optional[str]:
        cleaned = [value.strip() for value in values if value and value.strip()]
        if not cleaned:
            return None
        counts = Counter(cleaned)
        value, count = counts.most_common(1)[0]
        if count >= 2 or len(counts) == 1:
            return value
        return None

    def _majority_list(self, values: Iterable[List[str]]) -> List[str]:
        cleaned_lists = [tuple(item.strip() for item in value if item and item.strip()) for value in values if value]
        if not cleaned_lists:
            return []
        counts = Counter(cleaned_lists)
        value, count = counts.most_common(1)[0]
        if count >= 2 or len(counts) == 1:
            return list(value)
        flattened = Counter()
        for item_list in cleaned_lists:
            for item in item_list:
                flattened[item] += 1
        return [item for item, qty in flattened.items() if qty >= 2]

    def _all_references_agree(self, expected_value: str, current_value: str) -> bool:
        return bool(expected_value) and expected_value != current_value

    def _find_paragraph_containing_value(self, document: DocumentType, value: Optional[str], indexes: Iterable[int]) -> Optional[int]:
        if not value:
            return None
        for idx in indexes:
            if 0 <= idx < len(document.paragraphs):
                if value in document.paragraphs[idx].text:
                    return idx
        return None
