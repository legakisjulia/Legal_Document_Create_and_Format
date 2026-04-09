"""Utilities for collecting and writing human-readable change logs."""
from __future__ import annotations

from pathlib import Path
from typing import Iterable, List

from .models import ChangeRecord, Flag


class ChangeLogger:
    """Collects structured change records and writes a plain-English log."""

    def __init__(self) -> None:
        self._changes: List[ChangeRecord] = []
        self._flags: List[Flag] = []

    @property
    def changes(self) -> List[ChangeRecord]:
        return self._changes

    @property
    def flags(self) -> List[Flag]:
        return self._flags

    def add_change(self, change: ChangeRecord) -> None:
        self._changes.append(change)

    def add_flag(self, flag: Flag) -> None:
        self._flags.append(flag)

    def write_plain_english_log(
        self,
        output_path: str,
        source_name: str,
        motion_type: str | None,
        court: str | None,
        applied_rules: Iterable[str],
    ) -> str:
        path = Path(output_path)
        path.parent.mkdir(parents=True, exist_ok=True)

        lines: List[str] = []
        lines.append(f"Document reviewed: {source_name}")
        lines.append(f"Detected document type: {motion_type or 'Uncertain'}")
        lines.append(f"Detected court: {court or 'Uncertain'}")
        lines.append(f"Applied rules: {', '.join(applied_rules) if applied_rules else 'None'}")
        lines.append("")
        lines.append("CHANGES MADE")
        lines.append("-" * 60)

        if not self._changes:
            lines.append("No automatic changes were made.")
        else:
            for idx, change in enumerate(self._changes, start=1):
                lines.append(f"{idx}. {change.title}")
                lines.append(f"   {change.description}")
                if change.location:
                    lines.append(f"   Location: {change.location}")
                if change.before is not None and change.after is not None and change.before != change.after:
                    lines.append(f"   Before: {change.before}")
                    lines.append(f"   After:  {change.after}")
                lines.append("")

        lines.append("FLAGS FOR HUMAN REVIEW")
        lines.append("-" * 60)
        if not self._flags:
            lines.append("No human-review flags were raised.")
        else:
            for idx, flag in enumerate(self._flags, start=1):
                location = f" (Location: {flag.location})" if flag.location else ""
                lines.append(f"{idx}. [{flag.severity.upper()}] {flag.message}{location}")

        path.write_text("\n".join(lines), encoding="utf-8")
        return str(path)
