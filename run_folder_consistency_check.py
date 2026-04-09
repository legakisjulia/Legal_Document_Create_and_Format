"""Windows-friendly script runner for folder-based legal .docx consistency checking.

Usage:
    python run_folder_consistency_check.py "G:\\Clients\\Smith v Jones\\motion.docx"
"""
from __future__ import annotations

import sys
from pathlib import Path

from app.core.folder_consistency_runner import run_folder_consistency_check


def main() -> int:
    if len(sys.argv) != 2:
        print('Usage: python run_folder_consistency_check.py "G:\\Clients\\Smith v Jones\\motion.docx"')
        return 1

    target_path = sys.argv[1]
    target_file = Path(target_path)

    if not target_file.exists():
        print(f"File not found: {target_path}")
        return 1
    if target_file.suffix.lower() != ".docx":
        print("Target file must be a .docx document.")
        return 1

    try:
        outputs = run_folder_consistency_check(str(target_file))
    except Exception as exc:
        print(f"Error: {exc}")
        return 1

    print("Consistency check complete.")
    print(f"Corrected document: {outputs['corrected_output_path']}")
    print(f"Report document:    {outputs['report_output_path']}")
    print(f"Corrections:        {len(outputs['corrections'])}")
    print(f"Flags:              {len(outputs['flags'])}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
