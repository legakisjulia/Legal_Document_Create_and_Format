"""Persistent storage for user feedback corrections."""
from __future__ import annotations

import json
from dataclasses import asdict, dataclass
from datetime import datetime
from pathlib import Path
from typing import List, Optional
from uuid import uuid4


@dataclass
class CorrectionEntry:
    """A single saved user correction."""

    id: str
    timestamp: str
    document_type: Optional[str]
    correction_text: str
    workflow_origin: str = "processing"


class CorrectionsStore:
    """Reads and writes persistent corrections in corrections.json."""

    def __init__(self, file_path: Optional[str] = None) -> None:
        if file_path:
            self.path = Path(file_path)
        else:
            self.path = Path(__file__).resolve().parents[2] / "corrections.json"

    def ensure_file_exists(self) -> None:
        self.path.parent.mkdir(parents=True, exist_ok=True)
        if not self.path.exists():
            self.path.write_text("[]", encoding="utf-8")

    def _read_raw(self) -> list[dict]:
        self.ensure_file_exists()
        try:
            data = json.loads(self.path.read_text(encoding="utf-8"))
        except json.JSONDecodeError:
            data = []
        if isinstance(data, list):
            return [item for item in data if isinstance(item, dict)]
        return []

    def _write_raw(self, rows: list[dict]) -> None:
        self.ensure_file_exists()
        self.path.write_text(json.dumps(rows, indent=2, ensure_ascii=False), encoding="utf-8")

    def list_corrections(self) -> List[CorrectionEntry]:
        return [
            CorrectionEntry(
                id=str(item.get("id") or uuid4()),
                timestamp=str(item.get("timestamp") or ""),
                document_type=item.get("document_type"),
                correction_text=str(item.get("correction_text") or "").strip(),
                workflow_origin=str(item.get("workflow_origin") or item.get("origin") or "processing"),
            )
            for item in self._read_raw()
        ]

    def add_correction(
        self,
        correction_text: str,
        document_type: Optional[str] = None,
        workflow_origin: str = "processing",
    ) -> CorrectionEntry:
        entry = CorrectionEntry(
            id=str(uuid4()),
            timestamp=datetime.now().isoformat(timespec="seconds"),
            document_type=(document_type or None),
            correction_text=correction_text.strip(),
            workflow_origin=workflow_origin or "processing",
        )
        rows = self._read_raw()
        rows.append(asdict(entry))
        self._write_raw(rows)
        return entry

    def delete_correction(self, correction_id: str) -> bool:
        rows = self._read_raw()
        filtered = [row for row in rows if str(row.get("id")) != str(correction_id)]
        changed = len(filtered) != len(rows)
        if changed:
            self._write_raw(filtered)
        return changed

    def get_relevant_corrections(self, document_type: Optional[str]) -> List[CorrectionEntry]:
        normalized = (document_type or "").strip().lower()
        matches: List[CorrectionEntry] = []
        for entry in self.list_corrections():
            entry_type = (entry.document_type or "").strip().lower()
            if not entry_type:
                matches.append(entry)
                continue
            if normalized and entry_type == normalized:
                matches.append(entry)
        return matches

    def build_instruction_block(self, document_type: Optional[str]) -> str:
        relevant = self.get_relevant_corrections(document_type)
        if not relevant:
            return ""
        lines = [
            "Apply these saved user corrections while generating this document:",
        ]
        for idx, entry in enumerate(relevant, start=1):
            scope = entry.document_type or "General"
            lines.append(f"{idx}. [{scope}] ({entry.workflow_origin}) {entry.correction_text}")
        return "\n".join(lines)
