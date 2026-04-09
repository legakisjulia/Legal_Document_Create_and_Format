"""High-level processing orchestration for the desktop app."""
from __future__ import annotations

import json
from pathlib import Path
from typing import Optional

from .analyzer import StructureAnalyzer
from .change_logger import ChangeLogger
from .corrections_store import CorrectionsStore
from .models import ProcessingResult
from .parser import DocxParser
from .rule_engine import RuleEngine


class DocumentProcessor:
    """Coordinates parsing, analysis, rule application, and file output.

    Supports both:
    - the current app flow: process(file_path) -> ProcessingResult
    - a legacy-style flow: process(input_path, output_path, log_path)
    """

    def __init__(self, rules_dir: Optional[str] = None, output_dir: Optional[str] = None) -> None:
        self.parser = DocxParser()
        self.analyzer = StructureAnalyzer()

        default_base = Path(__file__).resolve().parent.parent
        self.rules_dir = Path(rules_dir) if rules_dir else default_base / "rules"

        # Optional override only. If None, outputs go next to the source document.
        self.output_dir = Path(output_dir) if output_dir else None

        self.rule_engine = RuleEngine(rules_dir=str(self.rules_dir))
        self.corrections_store = CorrectionsStore()

    def load_rules(self) -> list[dict]:
        """Load structural rules from JSON for compatibility/debug access.

        The RuleEngine already loads rules internally from rules_dir. This method is kept so
        older calling code that expects explicit rule loading still has a clean entry point.
        """
        structural_rules_path = self.rules_dir / "structural_rules.json"
        if not structural_rules_path.exists():
            return self.rule_engine.rule_definitions

        with structural_rules_path.open("r", encoding="utf-8") as f:
            data = json.load(f)

        if isinstance(data, list):
            return data
        return []

    def process(
        self,
        file_path: str,
        output_path: Optional[str] = None,
        log_path: Optional[str] = None,
    ) -> ProcessingResult:
        document = self.parser.load(file_path)
        context = self.analyzer.analyze(document)
        logger = ChangeLogger()

        context.active_corrections = [
            {
                "id": entry.id,
                "timestamp": entry.timestamp,
                "document_type": entry.document_type,
                "correction_text": entry.correction_text,
                "workflow_origin": entry.workflow_origin,
            }
            for entry in self.corrections_store.get_relevant_corrections(context.motion_type)
        ]
        context.metadata["saved_corrections_instruction_block"] = self.corrections_store.build_instruction_block(
            context.motion_type
        )

        applied_rules = self.rule_engine.apply_rules(document, context, logger)

        source_path = Path(file_path)

        # Default output location = same folder as the source document
        base_output_dir = self.output_dir if self.output_dir is not None else source_path.parent

        corrected_path = Path(output_path) if output_path else base_output_dir / f"{source_path.stem}_corrected.docx"
        changelog_path = Path(log_path) if log_path else base_output_dir / f"{source_path.stem}_changelog.txt"

        corrected_path.parent.mkdir(parents=True, exist_ok=True)
        changelog_path.parent.mkdir(parents=True, exist_ok=True)

        document.save(corrected_path)
        logger.write_plain_english_log(
            output_path=str(changelog_path),
            source_name=source_path.name,
            motion_type=context.motion_type,
            court=context.court,
            applied_rules=applied_rules,
        )

        return ProcessingResult(
            corrected_path=str(corrected_path),
            changelog_path=str(changelog_path),
            motion_type=context.motion_type,
            court=context.court,
            applied_rules=applied_rules,
            changes=logger.changes,
            flags=logger.flags,
            active_corrections=context.active_corrections,
        )
