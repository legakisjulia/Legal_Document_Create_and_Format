"""Data models for folder-based legal .docx consistency checking."""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Dict, List, Optional


@dataclass
class HeaderData:
    court_name: Optional[str] = None
    case_name: Optional[str] = None
    case_number: Optional[str] = None


@dataclass
class SignatureBlockData:
    start_index: Optional[int] = None
    end_index: Optional[int] = None
    respectfully_index: Optional[int] = None
    attorney_names: List[str] = field(default_factory=list)
    bar_numbers: List[str] = field(default_factory=list)
    firm_name: Optional[str] = None


@dataclass
class PleaseServeData:
    start_index: Optional[int] = None
    end_index: Optional[int] = None
    attorney_names: List[str] = field(default_factory=list)
    bar_numbers: List[str] = field(default_factory=list)


@dataclass
class RepresentationData:
    side: Optional[str] = None
    evidence: List[str] = field(default_factory=list)


@dataclass
class ExtractedDocumentData:
    file_path: str
    file_name: str
    header: HeaderData = field(default_factory=HeaderData)
    signature: SignatureBlockData = field(default_factory=SignatureBlockData)
    please_serve: PleaseServeData = field(default_factory=PleaseServeData)
    representation: RepresentationData = field(default_factory=RepresentationData)


@dataclass
class ExpectedValues:
    court_name: Optional[str] = None
    case_name: Optional[str] = None
    case_number: Optional[str] = None
    attorney_names: List[str] = field(default_factory=list)
    bar_numbers: List[str] = field(default_factory=list)
    firm_name: Optional[str] = None
    representation_side: Optional[str] = None


@dataclass
class Correction:
    section: str
    message: str
    location: Optional[str] = None
    before: Optional[str] = None
    after: Optional[str] = None


@dataclass
class ReviewFlag:
    section: str
    message: str
    location: Optional[str] = None


@dataclass
class CheckResult:
    corrected_output_path: str
    report_output_path: str
    corrections: List[Correction] = field(default_factory=list)
    flags: List[ReviewFlag] = field(default_factory=list)
    expected: ExpectedValues = field(default_factory=ExpectedValues)
