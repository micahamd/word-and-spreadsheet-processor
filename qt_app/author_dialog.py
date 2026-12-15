"""PySide6 dialog for editing the local reviewer/author profile."""

from __future__ import annotations

from typing import Optional, Tuple

from PySide6.QtWidgets import (
    QDialog,
    QDialogButtonBox,
    QFormLayout,
    QFrame,
    QLabel,
    QLineEdit,
    QMessageBox,
    QVBoxLayout,
    QWidget,
)

import comments_manager
from qt_app.diff_preview_dialog import _palette


class AuthorProfileDialog(QDialog):
    """Edit the display name, initials, and optional email used for authorship."""

    def __init__(
        self,
        name: str = "",
        initials: str = "",
        email: str = "",
        *,
        dark: bool = False,
        accent: str = "#5b21b6",
        parent: Optional[QWidget] = None,
    ) -> None:
        super().__init__(parent)
        self._dark = bool(dark)
        self._accent = str(accent or "#5b21b6").strip() or "#5b21b6"
        pal = _palette(self._dark, accent=self._accent)

        clean_name = str(name or "").strip()
        clean_initials = str(initials or "").strip()[:4]
        clean_email = str(email or "").strip()
        auto_initials = comments_manager.make_initials(clean_name) if clean_name else ""
        self._initials_manually_edited = bool(
            clean_initials and clean_initials.upper() != auto_initials.upper()
        )

        self.setWindowTitle("Author Profile")
        self.resize(460, 270)
        self.setMinimumWidth(400)

        self.setStyleSheet(
            f"QDialog {{ background-color: {pal['dialog_bg']}; color: {pal['dialog_fg']}; }}"
            f"QLabel {{ color: {pal['dialog_fg']}; background: transparent; }}"
            f"QLineEdit {{ background-color: {pal['browser_bg']}; color: {pal['browser_fg']}; "
            f"border: 1px solid {pal['browser_border']}; border-radius: 5px; padding: 5px 8px; }}"
            f"QLineEdit:focus {{ border-color: {pal['btn_primary_bg']}; }}"
            f"QPushButton {{ background-color: {pal['btn_bg']}; color: {pal['btn_fg']}; "
            f"border: 1px solid {pal['btn_border']}; border-radius: 5px; padding: 6px 14px; font-weight: 500; }}"
            f"QPushButton:hover {{ background-color: {pal['btn_hover']}; }}"
        )

        root = QVBoxLayout(self)
        root.setContentsMargins(16, 16, 16, 16)
        root.setSpacing(12)

        intro = QLabel(
            "Configure the author identity stamped on comments, Track Changes, and Word exports.",
            self,
        )
        intro.setWordWrap(True)
        intro.setStyleSheet(f"color: {pal['banner_muted']};")
        root.addWidget(intro)

        form = QFormLayout()
        form.setSpacing(10)

        self.name_edit = QLineEdit(clean_name, self)
        self.name_edit.setPlaceholderText("e.g., Jane Doe")
        form.addRow("Display Name:", self.name_edit)

        self.initials_edit = QLineEdit(clean_initials or auto_initials, self)
        self.initials_edit.setMaxLength(4)
        self.initials_edit.setPlaceholderText("e.g., JD")
        form.addRow("Initials:", self.initials_edit)

        self.email_edit = QLineEdit(clean_email, self)
        self.email_edit.setPlaceholderText("Optional (stored locally in app settings)")
        form.addRow("Email (optional):", self.email_edit)

        root.addLayout(form)

        preview_card = QFrame(self)
        preview_card.setFrameShape(QFrame.Shape.StyledPanel)
        preview_card.setStyleSheet(
            f"QFrame {{ background-color: {pal['banner_bg']}; border: 1px solid {pal['banner_border']}; "
            "border-radius: 6px; padding: 6px 10px; }}"
        )
        preview_lay = QVBoxLayout(preview_card)
        preview_lay.setContentsMargins(8, 6, 8, 6)
        self.preview_lbl = QLabel(preview_card)
        self.preview_lbl.setWordWrap(True)
        self.preview_lbl.setStyleSheet(f"border: none; background: transparent; color: {pal['banner_fg']};")
        preview_lay.addWidget(self.preview_lbl)
        root.addWidget(preview_card)

        button_box = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Save | QDialogButtonBox.StandardButton.Cancel,
            parent=self,
        )
        save_btn = button_box.button(QDialogButtonBox.StandardButton.Save)
        if save_btn is not None:
            save_btn.setDefault(True)
            save_btn.setStyleSheet(
                f"QPushButton {{ background-color: {pal['btn_primary_bg']}; color: {pal['btn_primary_fg']}; "
                "border: none; border-radius: 5px; padding: 6px 16px; font-weight: 600; }"
                f"QPushButton:hover {{ background-color: {pal['btn_primary_hover']}; }}"
            )
        button_box.accepted.connect(self._on_accept)
        button_box.rejected.connect(self.reject)
        root.addWidget(button_box)

        self.name_edit.textChanged.connect(self._on_name_changed)
        self.initials_edit.textEdited.connect(self._on_initials_edited)
        self.initials_edit.textChanged.connect(lambda _t: self._update_preview())

        self._update_preview()
        self.name_edit.setFocus()

    def _on_name_changed(self, text: str) -> None:
        if not self._initials_manually_edited:
            auto = comments_manager.make_initials(text) if text.strip() else ""
            self.initials_edit.setText(auto[:4])
        self._update_preview()

    def _on_initials_edited(self, text: str) -> None:
        self._initials_manually_edited = bool(text.strip())

    def _update_preview(self) -> None:
        name = self.name_edit.text().strip() or "User"
        initials = (self.initials_edit.text().strip() or comments_manager.make_initials(name))[:4]
        self.preview_lbl.setText(
            f'Preview: "{name} ({initials})" — visible on comments and Track Changes in Note Processor and Microsoft Word'
        )

    def _on_accept(self) -> None:
        if not self.name_edit.text().strip():
            QMessageBox.warning(
                self,
                "Author Profile",
                "Display Name is required and cannot be empty.",
            )
            self.name_edit.setFocus()
            return
        self.accept()

    def values(self) -> Tuple[str, str, str]:
        """Return ``(name, initials, email)``."""
        name = self.name_edit.text().strip()
        initials = (self.initials_edit.text().strip() or comments_manager.make_initials(name))[:4]
        email = self.email_edit.text().strip()
        return (name, initials, email)
