"""Document loading and low-level helpers."""
from __future__ import annotations

from pathlib import Path
from typing import List

from docx import Document
from docx.document import Document as DocumentType
from docx.text.paragraph import Paragraph


class DocxParser:
    """Loads a .docx file and exposes paragraph-level access."""

    def load(self, file_path: str) -> DocumentType:
        path = Path(file_path)
        if path.suffix.lower() != ".docx":
            raise ValueError("Only .docx files are supported in the MVP.")
        return Document(file_path)

    @staticmethod
    def paragraphs(document: DocumentType) -> List[Paragraph]:
        return list(document.paragraphs)
