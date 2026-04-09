"""Write a .docx consistency report using python-docx only."""
from __future__ import annotations

from docx import Document

from .folder_consistency_models import CheckResult


class FolderConsistencyReportWriter:
    def write_report(self, result: CheckResult, target_file_name: str) -> str:
        doc = Document()
        doc.add_heading("DOCX Consistency Review Report", level=1)
        doc.add_paragraph(f"Target document: {target_file_name}")

        expected = result.expected
        doc.add_heading("Reference Consensus", level=2)
        self._add_bullet(doc, f"Court name: {expected.court_name or 'Uncertain'}")
        self._add_bullet(doc, f"Case name: {expected.case_name or 'Uncertain'}")
        self._add_bullet(doc, f"Case number: {expected.case_number or 'Uncertain'}")
        self._add_bullet(doc, f"Firm name: {expected.firm_name or 'Uncertain'}")
        self._add_bullet(doc, f"Representation side: {expected.representation_side or 'Uncertain'}")
        self._add_bullet(doc, "Attorney names: " + (", ".join(expected.attorney_names) if expected.attorney_names else "Uncertain"))
        self._add_bullet(doc, "Bar numbers: " + (", ".join(expected.bar_numbers) if expected.bar_numbers else "Uncertain"))

        corrections_by_section = {
            "Document Header": [],
            "Signature Block": [],
            "Party Representation": [],
            "Please Serve": [],
        }
        for item in result.corrections:
            corrections_by_section.setdefault(item.section, []).append(item)

        flags_by_section = {
            "Document Header": [],
            "Signature Block": [],
            "Party Representation": [],
            "Please Serve": [],
        }
        for item in result.flags:
            flags_by_section.setdefault(item.section, []).append(item)

        doc.add_heading("Corrections Made", level=2)
        any_corrections = False
        for section, items in corrections_by_section.items():
            if not items:
                continue
            any_corrections = True
            doc.add_heading(section, level=3)
            for item in items:
                p = doc.add_paragraph(style="List Bullet")
                p.add_run(item.message)
                if item.location:
                    p.add_run(f" Location: {item.location}.")
                if item.before is not None and item.after is not None:
                    p.add_run(f" Before: {item.before}")
                    p.add_run(f" | After: {item.after}")
        if not any_corrections:
            doc.add_paragraph("No automatic corrections were made.")

        doc.add_heading("Flags for Review", level=2)
        any_flags = False
        for section, items in flags_by_section.items():
            if not items:
                continue
            any_flags = True
            doc.add_heading(section, level=3)
            for item in items:
                p = doc.add_paragraph(style="List Bullet")
                p.add_run(item.message)
                if item.location:
                    p.add_run(f" Location: {item.location}.")
        if not any_flags:
            doc.add_paragraph("No flags were raised.")

        doc.save(result.report_output_path)
        return result.report_output_path

    def _add_bullet(self, doc: Document, text: str) -> None:
        doc.add_paragraph(text, style="List Bullet")
