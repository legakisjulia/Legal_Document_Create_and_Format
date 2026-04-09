"""Entry-point helpers for the folder-based consistency checker."""
from __future__ import annotations

from .folder_consistency_checker import FolderConsistencyChecker
from .folder_consistency_report import FolderConsistencyReportWriter


def run_folder_consistency_check(target_path: str) -> dict:
    checker = FolderConsistencyChecker()
    result = checker.run(target_path)
    report_writer = FolderConsistencyReportWriter()
    report_writer.write_report(result, target_file_name=target_path)
    return {
        "corrected_output_path": result.corrected_output_path,
        "report_output_path": result.report_output_path,
        "corrections": result.corrections,
        "flags": result.flags,
        "expected": result.expected,
    }
