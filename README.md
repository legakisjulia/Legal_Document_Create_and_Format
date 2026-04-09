# Louisiana Legal Formatter MVP

Local desktop app for reviewing `.docx` legal motions, applying safe rule-based formatting corrections, and generating a plain-English change log.

## What the MVP does
- Drag-and-drop `.docx` input
- Detects likely motion title, court, and signature block structure
- Applies safe deterministic formatting corrections
- Writes:
  - corrected `.docx`
  - plain-English `.txt` change log
- Flags uncertain issues instead of guessing

## Setup

### 1. Create and activate a virtual environment

**macOS / Linux**
```bash
python3 -m venv .venv
source .venv/bin/activate
```

**Windows PowerShell**
```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
```

### 2. Install dependencies
```bash
pip install -r requirements.txt
```

### 3. Run the app
```bash
python main.py
```

## Output location
Processed files are written to:
```text
outputs/
```

## Implemented MVP rules
1. `motion_title_formatting`
   - Detects a likely motion title paragraph near the top of the document
   - Converts it to ALL CAPS, bold, underlined, centered

2. `body_double_spacing`
   - Applies double spacing to body paragraphs
   - Exempts caption/title/signature/service sections

3. `smart_quotes_conversion`
   - Converts straight quotes to smart quotes when conservative safety checks pass

4. `signature_block_formatting`
   - Looks for a signature block near the end of the document
   - Normalizes the law-firm line and applies small caps where supported
   - Italicizes the represented-party line when confidently found

5. `court_paper_size_flag`
   - Flags likely paper-size expectations based on detected court
   - Does not force section-size changes in the MVP

## How to add a new rule
1. Add a new entry to one of the JSON files in `app/rules/`
2. Add a Python handler in `app/core/rule_engine.py`
3. Register it in `self.rule_handlers`

### Example: add a certificate-of-service check
**Rule definition**
```json
{
  "rule_id": "certificate_of_service_presence",
  "category": "structural",
  "description": "Flag when a certificate of service or Please Serve section is missing.",
  "detection": "missing_service_section",
  "action": "flag",
  "confidence_threshold": 0.8,
  "change_log_template": "Flagged missing service language."
}
```

**Handler location**
Add a new method in `app/core/rule_engine.py` and register it:
```python
self.rule_handlers["certificate_of_service_presence"] = self._apply_certificate_of_service_presence
```

## Where court-specific logic goes
Court-specific detection lives in:
```text
app/core/analyzer.py
```

Court-specific rule definitions live in:
```text
app/rules/court_rules.json
```

Court-specific edit/flag behavior lives in:
```text
app/core/rule_engine.py
```

## Important MVP limitation
This MVP uses `python-docx`, which is reliable for paragraph/run formatting but not perfect for every advanced Word layout feature. For safety, the MVP avoids aggressive section-level or page-break-heavy edits and prefers flagging uncertain issues.


## Before another user runs this
This project is intended to be customized for the user's own drafting workflow.

They should review and change these items before first use:
- `app/rules/*.json`: adjust court-specific and formatting rules to match their jurisdiction and document standards.
- `app/core/drafting.py`: review document-type templates, caption text, and any hardcoded drafting language.
- `app/ui/main_window.py`: review visible document-type labels and UI wording.
- `corrections.json`: keep this local. It may contain user-entered drafting corrections and should not be committed with real data.
- `outputs/`: generated documents and changelogs are created here at runtime and should stay out of version control.

## Safe GitHub publishing guidance
This GitHub-ready package removes generated output files, cache files, and sample `.docx` artifacts so legal work product is not published by accident.

Before publishing future changes, make sure you do **not** commit:
- real client documents
- generated corrected documents
- changelog text files created from real matters
- populated `corrections.json` files
- local secrets such as `.env`, OAuth tokens, API keys, or credentials files

## Running this on a new machine
1. Clone the repository.
2. Create and activate a virtual environment.
3. Install `requirements.txt`.
4. Review the files listed above and tailor them to the new user's court, templates, and drafting rules.
5. Run `python main.py`.
