"""Drag-and-drop widget for selecting a .docx file."""
from __future__ import annotations

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QDragEnterEvent, QDropEvent
from PySide6.QtWidgets import QFrame, QLabel, QVBoxLayout


class DropArea(QFrame):
    """A large drag target that accepts a single local .docx file."""

    file_dropped = Signal(str)

    def __init__(self) -> None:
        super().__init__()
        self.setAcceptDrops(True)
        self.setFrameShape(QFrame.StyledPanel)
        self.setStyleSheet(
            """
            QFrame {
                border: 2px dashed #667085;
                border-radius: 12px;
                background: #f8fafc;
                min-height: 180px;
            }
            QLabel {
                color: #344054;
                font-size: 15px;
            }
            """
        )

        layout = QVBoxLayout(self)
        layout.setAlignment(Qt.AlignCenter)

        self.label = QLabel("Drag and drop a .docx document here")
        self.label.setAlignment(Qt.AlignCenter)
        self.sub_label = QLabel("The MVP processes one document at a time and writes outputs locally.")
        self.sub_label.setAlignment(Qt.AlignCenter)
        layout.addWidget(self.label)
        layout.addWidget(self.sub_label)

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:  # noqa: N802
        if event.mimeData().hasUrls():
            for url in event.mimeData().urls():
                if url.isLocalFile() and url.toLocalFile().lower().endswith(".docx"):
                    event.acceptProposedAction()
                    return
        event.ignore()

    def dropEvent(self, event: QDropEvent) -> None:  # noqa: N802
        for url in event.mimeData().urls():
            local_path = url.toLocalFile()
            if local_path.lower().endswith(".docx"):
                self.file_dropped.emit(local_path)
                event.acceptProposedAction()
                return
        event.ignore()
