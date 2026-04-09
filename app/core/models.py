"""Shared data models for the document review pipeline."""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional


@dataclass
class Flag:
    """A human-review item raised by the rule engine."""

    rule_id: str
    message: str
    severity: str = "warning"
    location: Optional[str] = None


@dataclass
class ChangeRecord:
    """A single recorded modification or non-modifying note."""

    rule_id: str
    title: str
    description: str
    location: Optional[str] = None
    before: Optional[str] = None
    after: Optional[str] = None


@dataclass
class AnalysisContext:
    """Structured document context used by rules."""

    motion_type: Optional[str] = None
    court: Optional[str] = None
    court_confidence: float = 0.0
    title_index: Optional[int] = None
    title_text: Optional[str] = None
    signature_start_index: Optional[int] = None
    signature_end_index: Optional[int] = None
    service_section_index: Optional[int] = None
    represented_party_line_index: Optional[int] = None
    caption_paragraph_indexes: List[int] = field(default_factory=list)
    case_info_paragraph_indexes: List[int] = field(default_factory=list)
    deputy_clerk_index: Optional[int] = None
    please_serve_index: Optional[int] = None
    certificate_start_index: Optional[int] = None
    certificate_end_index: Optional[int] = None
    metadata: Dict[str, Any] = field(default_factory=dict)
    active_corrections: List[Dict[str, Any]] = field(default_factory=list)


@dataclass
class ProcessingResult:
    """Final output from processing a single document."""

    corrected_path: str
    changelog_path: str
    motion_type: Optional[str]
    court: Optional[str]
    applied_rules: List[str]
    changes: List[ChangeRecord]
    flags: List[Flag]
    active_corrections: List[Dict[str, Any]]
