"""Main desktop window for the MVP application."""
from __future__ import annotations

import shutil
import sys
import tempfile
from pathlib import Path

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QFormLayout,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QTabWidget,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

from app.core.corrections_store import CorrectionsStore
from app.core.drafting import AttorneyEntry, CaseContext, ContextValue, DraftingService, PartyEntry
from app.core.processor import DocumentProcessor
from app.ui.components.drop_area import DropArea


BASE_DIR = Path(__file__).resolve().parents[2]
RULES_DIR = BASE_DIR / "app" / "rules"


class CaseContextDialog(QDialog):
    """Editable confirmation dialog for extracted case context."""

    def __init__(self, case_context: CaseContext, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Confirm extracted case context")
        self.resize(760, 640)
        self.case_context = case_context

        layout = QVBoxLayout(self)

        explainer = QLabel(
            "Review the extracted case context below. Edit anything that is missing or incorrect. "
            "The draft will not be generated until you confirm this summary. Fields marked as unconfirmed were not found consistently across the source materials or were merged from the clerk website and still require your confirmation."
        )
        explainer.setWordWrap(True)
        explainer.setStyleSheet("color: #475467;")
        layout.addWidget(explainer)

        form = QFormLayout()
        form.setSpacing(10)

        self.case_name_edit = QLineEdit(case_context.full_case_name.value)
        self.case_number_edit = QLineEdit(case_context.case_number.value)
        self.court_name_edit = QLineEdit(case_context.court_name.value)
        self.division_edit = QLineEdit(case_context.division.value)
        self.judge_edit = QLineEdit(case_context.judge_name.value)

        self.parties_edit = QTextEdit()
        self.parties_edit.setPlainText(
            "\n".join(f"{party.role}: {party.name}" for party in case_context.parties)
        )
        self.parties_edit.setFixedHeight(110)

        self.attorneys_edit = QTextEdit()
        self.attorneys_edit.setPlainText(
            "\n".join(
                f"{attorney.name} | represents={attorney.represents} | firm={attorney.firm_name} | address={attorney.address}"
                for attorney in case_context.attorneys
            )
        )
        self.attorneys_edit.setFixedHeight(130)

        self.other_info_edit = QTextEdit()
        self.other_info_edit.setPlainText(
            "\n".join(f"{key}: {value.value}" for key, value in case_context.other_consistent_info.items())
        )
        self.other_info_edit.setFixedHeight(100)

        form.addRow("Full case name", self.case_name_edit)
        form.addRow("Case number", self.case_number_edit)
        form.addRow("Court name", self.court_name_edit)
        form.addRow("Division / section", self.division_edit)
        form.addRow("Judge", self.judge_edit)
        form.addRow("Parties (one per line: Role: Name)", self.parties_edit)
        form.addRow("Attorneys (one per line)", self.attorneys_edit)
        form.addRow("Other info (one per line: Key: Value)", self.other_info_edit)
        layout.addLayout(form)

        source_label = QLabel(
            "Source documents:\n- " + "\n- ".join(case_context.source_documents)
            if case_context.source_documents
            else "Source documents: none"
        )
        source_label.setWordWrap(True)
        source_label.setStyleSheet("background: #f8fafc; border: 1px solid #d0d5dd; border-radius: 8px; padding: 10px;")
        layout.addWidget(source_label)

        confirmation_blurb = QLabel(
            "If the extracted case information looks right, click the confirm button below to continue directly into document generation."
        )
        confirmation_blurb.setWordWrap(True)
        confirmation_blurb.setStyleSheet(
            "background: #f8fafc; border: 1px solid #d0d5dd; border-radius: 8px; padding: 10px; color: #344054;"
        )
        layout.addWidget(confirmation_blurb)

        buttons = QDialogButtonBox()
        self.confirm_button = QPushButton("Confirm and Generate Draft")
        self.confirm_button.setDefault(True)
        cancel_button = QPushButton("Cancel")
        buttons.addButton(self.confirm_button, QDialogButtonBox.AcceptRole)
        buttons.addButton(cancel_button, QDialogButtonBox.RejectRole)
        self.confirm_button.clicked.connect(self.accept)
        cancel_button.clicked.connect(self.reject)
        layout.addWidget(buttons)

    def confirmed_case_context(self) -> CaseContext:
        parties: list[PartyEntry] = []
        for line in self.parties_edit.toPlainText().splitlines():
            if ":" not in line:
                continue
            role, name = line.split(":", 1)
            role = role.strip()
            name = name.strip()
            if role and name:
                parties.append(PartyEntry(name=name, role=role, confirmed=True))

        attorneys: list[AttorneyEntry] = []
        for line in self.attorneys_edit.toPlainText().splitlines():
            line = line.strip()
            if not line:
                continue
            segments = [segment.strip() for segment in line.split("|")]
            name = segments[0] if segments else ""
            kwargs = {"represents": "", "firm_name": "", "address": ""}
            for segment in segments[1:]:
                if "=" not in segment:
                    continue
                key, value = segment.split("=", 1)
                key = key.strip().lower()
                value = value.strip()
                if key == "represents":
                    kwargs["represents"] = value
                elif key == "firm":
                    kwargs["firm_name"] = value
                elif key == "address":
                    kwargs["address"] = value
            if name:
                attorneys.append(AttorneyEntry(name=name, confirmed=True, **kwargs))

        other_info: dict[str, ContextValue] = {}
        for line in self.other_info_edit.toPlainText().splitlines():
            if ":" not in line:
                continue
            key, value = line.split(":", 1)
            key = key.strip()
            value = value.strip()
            if key and value:
                other_info[key] = ContextValue(value=value, confirmed=True)

        return CaseContext(
            full_case_name=ContextValue(self.case_name_edit.text().strip(), confirmed=True),
            case_number=ContextValue(self.case_number_edit.text().strip(), confirmed=True),
            court_name=ContextValue(self.court_name_edit.text().strip(), confirmed=True),
            division=ContextValue(self.division_edit.text().strip(), confirmed=True),
            judge_name=ContextValue(self.judge_edit.text().strip(), confirmed=True),
            parties=parties,
            attorneys=attorneys,
            other_consistent_info=other_info,
            source_documents=list(self.case_context.source_documents),
            source_folder_paths=list(self.case_context.source_folder_paths),
        )


class MainWindow(QMainWindow):
    """Top-level application window."""

    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle("Louisiana Legal Formatter MVP")
        self.resize(1180, 760)
        self.statusBar().showMessage("Ready")

        self.processor = DocumentProcessor(rules_dir=str(RULES_DIR))
        self.corrections_store = CorrectionsStore()
        self.drafting_service = DraftingService(base_dir=str(BASE_DIR), corrections_store=self.corrections_store)
        self.current_file_path: str | None = None
        self.last_result = None
        self.last_feedback_document_type: str | None = None
        self.last_feedback_origin: str = "processing"

        self._build_ui()
        self._refresh_corrections_list()
        self._set_feedback_label_text()

    def _build_ui(self) -> None:
        root = QWidget()
        self.setCentralWidget(root)

        layout = QHBoxLayout(root)
        layout.setContentsMargins(18, 18, 18, 18)
        layout.setSpacing(16)

        left_panel = QWidget()
        left_layout = QVBoxLayout(left_panel)
        left_layout.setSpacing(12)

        header = QLabel("Louisiana Legal Document Formatter")
        header.setStyleSheet("font-size: 22px; font-weight: 700;")
        subheader = QLabel(
            "Local rule-based .docx reviewer. The app can correct existing documents and draft new ones from folder context and prior examples."
        )
        subheader.setWordWrap(True)
        subheader.setStyleSheet("color: #475467;")

        workflow_label = QLabel("Existing document review")
        workflow_label.setStyleSheet("font-size: 15px; font-weight: 600;")

        self.drop_area = DropArea()
        self.drop_area.file_dropped.connect(self._on_file_selected)

        self.selected_file_label = QLabel("No file selected.")
        self.selected_file_label.setWordWrap(True)
        self.selected_file_label.setStyleSheet("font-size: 13px; color: #475467;")

        browse_button = QPushButton("Browse for .docx")
        browse_button.clicked.connect(self._browse_file)

        self.process_button = QPushButton("Analyze & Correct")
        self.process_button.clicked.connect(self._process_current_file)
        self.process_button.setEnabled(False)

        draft_label = QLabel("Draft a new document")
        draft_label.setStyleSheet("font-size: 15px; font-weight: 600;")

        self.document_type_combo = QComboBox()
        self.document_type_combo.addItems(self.drafting_service.get_supported_document_types())
        self.folder_path_edit = QLineEdit()
        self.folder_path_edit.setPlaceholderText(r"Example: G:\Shared Clients\Client Name\Current Folder")
        self.browse_folder_button = QPushButton("Browse Folder")
        self.browse_folder_button.clicked.connect(self._browse_folder)

        self.draft_button = QPushButton("Draft Document")
        self.draft_button.clicked.connect(self._draft_document)

        folder_row = QHBoxLayout()
        folder_row.addWidget(self.folder_path_edit, 1)
        folder_row.addWidget(self.browse_folder_button)

        self.feedback_label = QLabel()
        self.feedback_label.setStyleSheet("font-size: 14px; font-weight: 600;")

        self.feedback_box = QTextEdit()
        self.feedback_box.setPlaceholderText(
            "Type what the app got wrong. Example: Do not bold the line above Deputy Clerk in judgments."
        )
        self.feedback_box.setFixedHeight(120)

        self.general_correction_checkbox = QCheckBox("Apply this correction to all document types")
        self.submit_correction_button = QPushButton("Submit Correction")
        self.submit_correction_button.clicked.connect(self._submit_correction)
        self.submit_correction_button.setEnabled(False)

        left_layout.addWidget(header)
        left_layout.addWidget(subheader)
        left_layout.addSpacing(4)
        left_layout.addWidget(workflow_label)
        left_layout.addWidget(self.drop_area)
        left_layout.addWidget(self.selected_file_label)
        left_layout.addWidget(browse_button)
        left_layout.addWidget(self.process_button)
        left_layout.addSpacing(12)
        left_layout.addWidget(draft_label)
        left_layout.addWidget(QLabel("Document type"))
        left_layout.addWidget(self.document_type_combo)
        left_layout.addWidget(QLabel("G: drive folder path"))
        left_layout.addLayout(folder_row)
        left_layout.addWidget(self.draft_button)
        left_layout.addSpacing(12)
        left_layout.addWidget(self.feedback_label)
        left_layout.addWidget(self.feedback_box)
        left_layout.addWidget(self.general_correction_checkbox)
        left_layout.addWidget(self.submit_correction_button)
        left_layout.addStretch(1)

        right_panel = QWidget()
        right_layout = QVBoxLayout(right_panel)
        right_layout.setSpacing(12)

        self.summary_label = QLabel("No document processed yet.")
        self.summary_label.setAlignment(Qt.AlignTop)
        self.summary_label.setWordWrap(True)
        self.summary_label.setStyleSheet(
            "background: #f8fafc; border: 1px solid #d0d5dd; border-radius: 8px; padding: 12px;"
        )

        self.tabs = QTabWidget()
        self.changes_view = QTextEdit()
        self.changes_view.setReadOnly(True)
        self.flags_view = QTextEdit()
        self.flags_view.setReadOnly(True)
        self.corrections_list = QListWidget()
        self.delete_correction_button = QPushButton("Delete Selected Correction")
        self.delete_correction_button.clicked.connect(self._delete_selected_correction)

        corrections_tab = QWidget()
        corrections_layout = QVBoxLayout(corrections_tab)
        corrections_layout.addWidget(self.corrections_list)
        corrections_layout.addWidget(self.delete_correction_button)

        self.tabs.addTab(self.changes_view, "Changes")
        self.tabs.addTab(self.flags_view, "Flags")
        self.tabs.addTab(corrections_tab, "Corrections")

        right_layout.addWidget(self.summary_label)
        right_layout.addWidget(self.tabs)

        layout.addWidget(left_panel, 1)
        layout.addWidget(right_panel, 1)

    def _set_feedback_label_text(self) -> None:
        if self.last_feedback_origin == "drafting":
            self.feedback_label.setText("Feedback / correction for the draft you just received")
        else:
            self.feedback_label.setText("Feedback / correction for the last processed document")

    def _browse_file(self) -> None:
        file_path, _ = QFileDialog.getOpenFileName(self, "Select .docx file", str(Path.home()), "Word Documents (*.docx)")
        if file_path:
            self._on_file_selected(file_path)

    def _browse_folder(self) -> None:
        folder_path = QFileDialog.getExistingDirectory(self, "Select case folder", self.folder_path_edit.text() or str(Path.home()))
        if folder_path:
            self.folder_path_edit.setText(folder_path)

    def _on_file_selected(self, file_path: str) -> None:
        self.current_file_path = file_path
        self.selected_file_label.setText(f"Selected file: {file_path}")
        self.process_button.setEnabled(True)

    def _process_current_file(self) -> None:
        if not self.current_file_path:
            QMessageBox.warning(self, "No file", "Please choose a .docx file first.")
            return

        try:
            result = self.processor.process(self.current_file_path)
        except Exception as exc:  # pragma: no cover - UI safeguard
            QMessageBox.critical(self, "Processing error", str(exc))
            return

        self.last_result = result
        self.last_feedback_document_type = result.motion_type
        self.last_feedback_origin = "processing"
        self.submit_correction_button.setEnabled(True)
        self._set_feedback_label_text()

        summary_lines = [
            f"File processed: {Path(self.current_file_path).name}",
            f"Detected document type: {result.motion_type or 'Uncertain'}",
            f"Detected court: {result.court or 'Uncertain'}",
            f"Loaded saved corrections: {len(result.active_corrections)}",
            f"Applied rules: {', '.join(result.applied_rules) if result.applied_rules else 'None'}",
            f"Corrected document: {result.corrected_path}",
            f"Change log: {result.changelog_path}",
        ]
        self.summary_label.setText("\n".join(summary_lines))
        self._populate_result_views(result)
        self._refresh_corrections_list()

        QMessageBox.information(
            self,
            "Finished",
            (
                "Processing complete.\n\n"
                f"Corrected document saved to:\n{result.corrected_path}\n\n"
                f"Change log saved to:\n{result.changelog_path}"
            ),
        )

    def _prompt_for_case_number(self, current_value: str = "") -> str:
        case_number, accepted = QInputDialog.getText(
            self,
            "Case number required",
            (
                "The current folder documents did not provide enough identifying information to continue on their own. "
                "Enter the case number so the app can try the Orleans Civil Clerk lookup before drafting."
            ),
            text=current_value,
        )
        return case_number.strip() if accepted else ""

    def _maybe_enrich_case_context(self, case_context: CaseContext) -> tuple[CaseContext, str]:
        if not self.drafting_service.case_context_requires_case_number_lookup(case_context):
            return case_context, ""

        case_number = case_context.case_number.value.strip()
        if not case_number:
            case_number = self._prompt_for_case_number()
            if not case_number:
                return case_context, "Case number entry was cancelled. You can still review and fill in the case context manually."
            case_context.case_number = ContextValue(case_number, source_count=1, confirmed=False, source_label="manual entry")

        clerk_result = self.drafting_service.enrich_case_context_from_remote_access(case_context, case_number)
        if clerk_result.error_message:
            return clerk_result.case_context, (
                clerk_result.error_message
                + "\n\nThe draft workflow will fall back to the manual confirmation screen with whatever information is already available."
            )
        return clerk_result.case_context, ""

    def _draft_document(self) -> None:
        folder_path = self.folder_path_edit.text().strip()
        document_type = self.document_type_combo.currentText().strip()
        if not folder_path:
            QMessageBox.warning(self, "Folder required", "Enter the G: drive folder path before drafting.")
            return
        if not document_type:
            QMessageBox.warning(self, "Document type required", "Choose a document type before drafting.")
            return

        try:
            prep = self.drafting_service.prepare_draft(folder_path=folder_path, document_type=document_type)
        except Exception as exc:
            QMessageBox.critical(self, "Drafting error", str(exc))
            return

        case_context_for_dialog, clerk_warning = self._maybe_enrich_case_context(prep.case_context)
        if clerk_warning:
            QMessageBox.warning(self, "Clerk lookup status", clerk_warning)

        dialog = CaseContextDialog(case_context_for_dialog, self)
        if dialog.exec() != QDialog.Accepted:
            return
        confirmed_context = dialog.confirmed_case_context()

        if prep.pattern_library.limited_examples:
            QMessageBox.information(
                self,
                "Limited pattern library",
                (
                    f"Only {prep.pattern_library.example_count} prior example(s) were found for {document_type}. "
                    "The draft will still be generated, but the learned structure may be less reliable."
                ),
            )

        default_output = str(Path(folder_path) / self.drafting_service.default_output_name(document_type, confirmed_context.full_case_name.value))
        save_path, _ = QFileDialog.getSaveFileName(
            self,
            "Save drafted document",
            default_output,
            "Word Documents (*.docx)",
        )
        if not save_path:
            return
        if not save_path.lower().endswith(".docx"):
            save_path += ".docx"

        final_path = Path(save_path)
        if final_path.exists():
            overwrite = QMessageBox.question(
                self,
                "Overwrite existing file?",
                f"{final_path.name} already exists. Overwrite it?",
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.No,
            )
            if overwrite != QMessageBox.Yes:
                return

        with tempfile.TemporaryDirectory() as temp_dir:
            try:
                temp_draft_path = self.drafting_service.create_temp_draft_document(
                    document_type=document_type,
                    case_context=confirmed_context,
                    pattern_library=prep.pattern_library,
                    temp_dir=temp_dir,
                )
                temp_corrected_path = str(Path(temp_dir) / f"{final_path.stem}_corrected.docx")
                temp_log_path = str(Path(temp_dir) / f"{final_path.stem}_changelog.txt")
                result = self.processor.process(temp_draft_path, output_path=temp_corrected_path, log_path=temp_log_path)
            except Exception as exc:
                QMessageBox.critical(self, "Draft generation failed", str(exc))
                return

            if result.flags:
                proceed = self._ask_user_to_proceed_with_flags(result)
                if not proceed:
                    return

            final_path.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(result.corrected_path, final_path)
            final_log_path = final_path.with_name(f"{final_path.stem}_changelog.txt")
            shutil.copy2(result.changelog_path, final_log_path)
            result.corrected_path = str(final_path)
            result.changelog_path = str(final_log_path)

        self.last_result = result
        self.last_feedback_document_type = document_type
        self.last_feedback_origin = "drafting"
        self.submit_correction_button.setEnabled(True)
        self._set_feedback_label_text()

        summary_lines = [
            f"Draft created: {final_path.name}",
            f"Document type: {document_type}",
            f"Confirmed case name: {confirmed_context.full_case_name.value or 'Not provided'}",
            f"Source folders used: {', '.join(prep.source_folder_paths)}",
            f"Source documents reviewed: {len(confirmed_context.source_documents)}",
            f"Case context sources: {', '.join(confirmed_context.provenance_summary()) if confirmed_context.provenance_summary() else 'Manual confirmation only'}",
            f"History examples used: {prep.pattern_library.example_count}",
            f"Pattern library limited: {'Yes' if prep.pattern_library.limited_examples else 'No'}",
            f"Saved corrections applied: {len(prep.applicable_corrections)}",
            f"Draft saved to: {result.corrected_path}",
            f"Change log saved to: {result.changelog_path}",
        ]
        self.summary_label.setText("\n".join(summary_lines))
        self._populate_result_views(result, prep=prep, confirmed_context=confirmed_context)
        self._refresh_corrections_list()

        QMessageBox.information(
            self,
            "Draft saved",
            (
                "The draft was generated, corrected with the existing rules engine, and saved.\n\n"
                f"Draft: {result.corrected_path}\n"
                f"Change log: {result.changelog_path}\n\n"
                "You can now use the feedback box to save drafting-specific corrections for future drafts of this document type."
            ),
        )

    def _ask_user_to_proceed_with_flags(self, result) -> bool:
        message = QMessageBox(self)
        message.setIcon(QMessageBox.Warning)
        message.setWindowTitle("Review unresolved correction flags")
        message.setText(
            "Some issues from the automatic corrections pass could not be resolved automatically. "
            "Review the plain-English details below and choose whether to save the draft anyway."
        )
        details = []
        for flag in result.flags:
            line = f"- [{flag.severity.upper()}] {flag.message}"
            if flag.location:
                line += f" ({flag.location})"
            details.append(line)
        message.setDetailedText("\n".join(details))
        message.setStandardButtons(QMessageBox.Yes | QMessageBox.No)
        message.button(QMessageBox.Yes).setText("Save Anyway")
        message.button(QMessageBox.No).setText("Cancel Save")
        return message.exec() == QMessageBox.Yes

    def _populate_result_views(self, result, prep=None, confirmed_context: CaseContext | None = None) -> None:
        changes_text = []
        if prep is not None and confirmed_context is not None:
            changes_text.append("Drafting context summary")
            changes_text.append(f"• Confirmed case name: {confirmed_context.full_case_name.value or 'Not provided'}")
            changes_text.append(f"• Confirmed case number: {confirmed_context.case_number.value or 'Not provided'}")
            changes_text.append(f"• Pattern headers: {', '.join(prep.pattern_library.section_headers) if prep.pattern_library.section_headers else 'Fallback defaults used'}")
            changes_text.append(f"• Opening pattern: {prep.pattern_library.opening_language or 'Fallback opening used'}")
            changes_text.append(f"• Closing pattern: {prep.pattern_library.closing_language or 'No closing pattern found'}")
            changes_text.append("")

        if result.changes:
            for change in result.changes:
                changes_text.append(f"• {change.title}\n{change.description}")
                if change.location:
                    changes_text.append(f"Location: {change.location}")
                if change.before is not None and change.after is not None and change.before != change.after:
                    changes_text.append(f"Before: {change.before}")
                    changes_text.append(f"After: {change.after}")
                changes_text.append("")
        else:
            changes_text.append("No automatic changes were made.")
        self.changes_view.setPlainText("\n".join(changes_text))

        flags_text = []
        if prep is not None and confirmed_context is not None:
            flags_text.append("Case context confirmation notes")
            flags_text.append(
                "• Unconfirmed extracted items were presented to the user before drafting and were only used after manual confirmation."
            )
            if prep.pattern_library.limited_examples:
                flags_text.append(
                    f"• Pattern library warning: only {prep.pattern_library.example_count} example(s) were available for this document type."
                )
            flags_text.append("")

        if result.flags:
            for flag in result.flags:
                line = f"• [{flag.severity.upper()}] {flag.message}"
                if flag.location:
                    line += f"\nLocation: {flag.location}"
                flags_text.append(line)
                flags_text.append("")
        else:
            flags_text.append("No human-review flags were raised.")
        self.flags_view.setPlainText("\n".join(flags_text))

    def _submit_correction(self) -> None:
        correction_text = self.feedback_box.toPlainText().strip()
        if not correction_text:
            QMessageBox.warning(self, "No correction entered", "Type a correction before submitting it.")
            return

        document_type = None
        if not self.general_correction_checkbox.isChecked():
            document_type = self.last_feedback_document_type

        workflow_origin = self.last_feedback_origin or "processing"
        self.corrections_store.add_correction(
            correction_text=correction_text,
            document_type=document_type,
            workflow_origin=workflow_origin,
        )
        self.feedback_box.clear()
        self.general_correction_checkbox.setChecked(False)
        self._refresh_corrections_list()

        target = document_type or "General"
        if workflow_origin == "drafting":
            QMessageBox.information(
                self,
                "Correction saved",
                f"Saved drafting feedback for: {target}. It will apply to future drafts of this document type.",
            )
        else:
            QMessageBox.information(self, "Correction saved", f"Saved correction for: {target}")

    def _refresh_corrections_list(self) -> None:
        self.corrections_list.clear()
        for correction in self.corrections_store.list_corrections():
            scope = correction.document_type or "General"
            origin = correction.workflow_origin or "processing"
            item = QListWidgetItem(
                f"[{scope}] ({origin}) {correction.timestamp}\n{correction.correction_text}"
            )
            item.setData(Qt.UserRole, correction.id)
            self.corrections_list.addItem(item)

    def _delete_selected_correction(self) -> None:
        item = self.corrections_list.currentItem()
        if item is None:
            QMessageBox.warning(self, "No correction selected", "Select a correction to delete.")
            return

        correction_id = item.data(Qt.UserRole)
        deleted = self.corrections_store.delete_correction(correction_id)
        if deleted:
            self._refresh_corrections_list()
            QMessageBox.information(self, "Deleted", "The selected correction was deleted.")
        else:
            QMessageBox.warning(self, "Not found", "That correction could not be deleted.")


def run_app() -> None:
    app = QApplication(sys.argv)
    window = MainWindow()
    window.show()
    sys.exit(app.exec())
