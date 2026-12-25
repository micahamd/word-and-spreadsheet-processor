"""PySide6 dialog for comparing and combining a collaborator's document."""

from __future__ import annotations

import copy
import html
import os
from typing import Any, Dict, List, Optional

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QButtonGroup,
    QCheckBox,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPushButton,
    QRadioButton,
    QTextBrowser,
    QVBoxLayout,
    QWidget,
)

from core.doc_compare import compare_and_combine_payloads, detect_docx_author
from core.markdown_ast import import_any_document_to_prosemirror
from qt_app.diff_preview_dialog import _palette, build_diff_preview_html


def _count_replies(comments: Any) -> int:
    total = 0
    for item in comments or ():
        if isinstance(item, dict):
            replies = item.get("replies")
            if isinstance(replies, list):
                total += len(replies)
    return total


class CompareCombineDialog(QDialog):
    """Compare a collaborator's file against the active document and combine changes."""

    def __init__(
        self,
        base_title: str,
        base_payload: dict,
        *,
        default_dir: str = "",
        dark: bool = False,
        accent: str = "#5b21b6",
        parent: Optional[QWidget] = None,
    ) -> None:
        super().__init__(parent)
        self._base_title = str(base_title or "Document").strip() or "Document"
        self._base_payload: Dict[str, Any] = copy.deepcopy(dict(base_payload or {}))
        self._default_dir = str(default_dir or "")
        self._dark = bool(dark)
        self._accent = str(accent or "#5b21b6").strip() or "#5b21b6"
        self._pal = _palette(self._dark, accent=self._accent)

        self._revised_payload: Optional[Dict[str, Any]] = None
        self._result_data: Optional[Dict[str, Any]] = None

        self.setWindowTitle("Compare & Combine Documents")
        self.resize(820, 650)
        self.setMinimumSize(600, 480)

        pal = self._pal
        self.setStyleSheet(
            f"QDialog {{ background-color: {pal['dialog_bg']}; color: {pal['dialog_fg']}; }}"
            f"QLabel {{ color: {pal['dialog_fg']}; background: transparent; }}"
            f"QLineEdit {{ background-color: {pal['browser_bg']}; color: {pal['browser_fg']}; "
            f"border: 1px solid {pal['browser_border']}; border-radius: 5px; padding: 5px 8px; }}"
            f"QLineEdit:focus {{ border-color: {pal['btn_primary_bg']}; }}"
            f"QCheckBox, QRadioButton {{ color: {pal['dialog_fg']}; background: transparent; spacing: 6px; }}"
            f"QTextBrowser {{ background-color: {pal['browser_bg']}; color: {pal['browser_fg']}; "
            f"border: 1px solid {pal['browser_border']}; border-radius: 6px; padding: 4px; }}"
            f"QPushButton {{ background-color: {pal['btn_bg']}; color: {pal['btn_fg']}; "
            f"border: 1px solid {pal['btn_border']}; border-radius: 5px; padding: 6px 14px; font-weight: 500; }}"
            f"QPushButton:hover {{ background-color: {pal['btn_hover']}; }}"
            f"QPushButton:disabled {{ background-color: {pal['dialog_bg']}; color: {pal['banner_muted']}; "
            f"border-color: {pal['browser_border']}; }}"
        )

        root = QVBoxLayout(self)
        root.setContentsMargins(16, 16, 16, 16)
        root.setSpacing(10)

        # Base document banner
        base_card = QFrame(self)
        base_card.setFrameShape(QFrame.Shape.StyledPanel)
        base_card.setStyleSheet(
            f"QFrame {{ background-color: {pal['banner_bg']}; border: 1px solid {pal['banner_border']}; "
            "border-radius: 6px; padding: 6px 10px; }"
        )
        base_lay = QVBoxLayout(base_card)
        base_lay.setContentsMargins(8, 6, 8, 6)
        self.base_label = QLabel(f"<b>Base Document:</b> {html.escape(self._base_title)}", base_card)
        self.base_label.setTextFormat(Qt.TextFormat.RichText)
        self.base_label.setWordWrap(True)
        self.base_label.setStyleSheet(f"border: none; background: transparent; color: {pal['banner_fg']};")
        base_lay.addWidget(self.base_label)
        root.addWidget(base_card)

        # Collaborator file row
        file_row = QHBoxLayout()
        file_row.setSpacing(8)
        file_lbl = QLabel("Collaborator File:", self)
        file_lbl.setMinimumWidth(120)
        self.file_edit = QLineEdit(self)
        self.file_edit.setPlaceholderText("Select a revised .docx, .md, or .txt file...")
        self.browse_btn = QPushButton("Browse…", self)
        self.browse_btn.clicked.connect(self._browse_file)
        file_row.addWidget(file_lbl)
        file_row.addWidget(self.file_edit, 1)
        file_row.addWidget(self.browse_btn)
        root.addLayout(file_row)

        # Collaborator author row
        author_row = QHBoxLayout()
        author_row.setSpacing(8)
        author_lbl = QLabel("Collaborator Author:", self)
        author_lbl.setMinimumWidth(120)
        self.author_edit = QLineEdit(self)
        self.author_edit.setPlaceholderText("Auto-detected from .docx properties or comments (e.g., Collaborator)")
        author_row.addWidget(author_lbl)
        author_row.addWidget(self.author_edit, 1)
        root.addLayout(author_row)

        # Options & destination
        self.include_comments_cb = QCheckBox("Include collaborator comments and replies", self)
        self.include_comments_cb.setChecked(True)
        root.addWidget(self.include_comments_cb)

        dest_card = QFrame(self)
        dest_card.setFrameShape(QFrame.Shape.StyledPanel)
        dest_card.setStyleSheet(
            f"QFrame {{ background-color: {pal['banner_bg']}; border: 1px solid {pal['banner_border']}; "
            "border-radius: 6px; padding: 6px 10px; }"
        )
        dest_lay = QVBoxLayout(dest_card)
        dest_lay.setContentsMargins(8, 6, 8, 6)
        dest_lay.setSpacing(4)
        dest_hdr = QLabel("<b>Output Destination:</b>", dest_card)
        dest_hdr.setTextFormat(Qt.TextFormat.RichText)
        dest_hdr.setStyleSheet(f"border: none; background: transparent; color: {pal['banner_fg']};")
        dest_lay.addWidget(dest_hdr)

        self.new_copy_radio = QRadioButton("Open as a new combined copy (recommended)", dest_card)
        self.new_copy_radio.setChecked(True)
        self.in_place_radio = QRadioButton(
            "Apply tracked changes and comments directly to current document",
            dest_card,
        )
        self._dest_group = QButtonGroup(self)
        self._dest_group.addButton(self.new_copy_radio)
        self._dest_group.addButton(self.in_place_radio)
        dest_lay.addWidget(self.new_copy_radio)
        dest_lay.addWidget(self.in_place_radio)
        root.addWidget(dest_card)

        # Comparison summary banner
        summary_card = QFrame(self)
        summary_card.setFrameShape(QFrame.Shape.StyledPanel)
        summary_card.setStyleSheet(
            f"QFrame {{ background-color: {pal['banner_bg']}; border: 1px solid {pal['banner_border']}; "
            "border-radius: 6px; padding: 6px 10px; }"
        )
        sum_lay = QHBoxLayout(summary_card)
        sum_lay.setContentsMargins(8, 6, 8, 6)
        self.summary_label = QLabel("Select a collaborator file to preview Track Changes and merged comments.", summary_card)
        self.summary_label.setTextFormat(Qt.TextFormat.RichText)
        self.summary_label.setWordWrap(True)
        self.summary_label.setStyleSheet(f"border: none; background: transparent; color: {pal['banner_fg']};")
        sum_lay.addWidget(self.summary_label, 1)
        root.addWidget(summary_card)

        # Diff preview browser
        self.preview_browser = QTextBrowser(self)
        self.preview_browser.setReadOnly(True)
        self.preview_browser.setOpenExternalLinks(False)
        self._set_placeholder_preview(
            "Choose a collaborator's <b>.docx</b> or <b>.md</b> file above to compare block-by-block changes and comments."
        )
        root.addWidget(self.preview_browser, 1)

        # Action buttons
        button_box = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            parent=self,
        )
        self.combine_button = button_box.button(QDialogButtonBox.StandardButton.Ok)
        if self.combine_button is not None:
            self.combine_button.setText("Compare & Combine")
            self.combine_button.setDefault(True)
            self.combine_button.setEnabled(False)
            self.combine_button.setStyleSheet(
                f"QPushButton {{ background-color: {pal['btn_primary_bg']}; color: {pal['btn_primary_fg']}; "
                "border: none; border-radius: 5px; padding: 6px 16px; font-weight: 600; }"
                f"QPushButton:hover {{ background-color: {pal['btn_primary_hover']}; }}"
                f"QPushButton:disabled {{ background-color: {pal['btn_bg']}; color: {pal['banner_muted']}; "
                f"border: 1px solid {pal['btn_border']}; }}"
            )
        cancel_btn = button_box.button(QDialogButtonBox.StandardButton.Cancel)
        if cancel_btn is not None:
            cancel_btn.setText("Cancel")
        button_box.accepted.connect(self.accept)
        button_box.rejected.connect(self.reject)
        root.addWidget(button_box)

        # Wire live updates
        self.file_edit.returnPressed.connect(
            lambda: self.load_collaborator_file(self.file_edit.text().strip())
        )
        self.author_edit.textChanged.connect(self._on_options_changed)
        self.include_comments_cb.toggled.connect(self._on_options_changed)

    def _set_placeholder_preview(self, message_html: str) -> None:
        pal = self._pal
        self.preview_browser.setHtml(
            f"<html><body style='background-color:{pal['browser_bg']}; color:{pal['card_unchanged_fg']}; "
            "font-family: Segoe UI, Arial, sans-serif; font-size: 10pt; padding: 16px;'>"
            f"<p>{message_html}</p></body></html>"
        )

    def _browse_file(self) -> None:
        start_dir = self._default_dir
        cur = self.file_edit.text().strip()
        if cur and os.path.exists(os.path.dirname(cur)):
            start_dir = os.path.dirname(cur)
        filepath, _ = QFileDialog.getOpenFileName(
            self,
            "Select Collaborator Document",
            start_dir,
            "Word & Markdown (*.docx *.md *.markdown *.txt);;Word Documents (*.docx);;Markdown & Text (*.md *.markdown *.txt);;All Files (*.*)",
        )
        if filepath:
            self.load_collaborator_file(filepath)

    def load_collaborator_file(self, filepath: str) -> bool:
        """Parse collaborator file, auto-detect author, and refresh diff preview."""
        clean_path = str(filepath or "").strip()
        if self.file_edit.text().strip() != clean_path:
            self.file_edit.setText(clean_path)

        if not clean_path or not os.path.isfile(clean_path):
            self._revised_payload = None
            self._result_data = None
            if self.combine_button is not None:
                self.combine_button.setEnabled(False)
            self.summary_label.setText(
                f"<span style='color:{self._pal['del_fg']}; font-weight:bold;'>File not found:</span> "
                f"{html.escape(clean_path or '(empty path)')}"
            )
            self._set_placeholder_preview("Select a valid collaborator file to compare.")
            return False

        try:
            payload = import_any_document_to_prosemirror(clean_path)
        except Exception as exc:
            self._revised_payload = None
            self._result_data = None
            if self.combine_button is not None:
                self.combine_button.setEnabled(False)
            self.summary_label.setText(
                f"<span style='color:{self._pal['del_fg']}; font-weight:bold;'>Could not read file:</span> "
                f"{html.escape(str(exc))}"
            )
            self._set_placeholder_preview(
                f"Failed to parse <b>{html.escape(os.path.basename(clean_path))}</b>: {html.escape(str(exc))}"
            )
            return False

        self._revised_payload = payload if isinstance(payload, dict) else {}
        detected_author = str(detect_docx_author(clean_path, self._revised_payload) or "").strip()
        self.author_edit.blockSignals(True)
        self.author_edit.setText(detected_author or "Collaborator")
        self.author_edit.blockSignals(False)

        self._recompute()
        return self._result_data is not None

    def _on_options_changed(self, *_args: Any) -> None:
        if self._revised_payload is not None:
            self._recompute()

    def _resolve_new_comments_count(self, res: Dict[str, Any]) -> int:
        for key in ("new_comments_count", "added_comments_count", "comments_added"):
            if key in res and res[key] is not None:
                return max(0, int(res[key]))
        base_cnt = len(self._base_payload.get("comments") or ())
        merged_cnt = len(res.get("merged_comments") or ())
        return max(0, merged_cnt - base_cnt)

    def _resolve_new_replies_count(self, res: Dict[str, Any]) -> int:
        for key in ("new_replies_count", "added_replies_count", "replies_added"):
            if key in res and res[key] is not None:
                return max(0, int(res[key]))
        base_replies = _count_replies(self._base_payload.get("comments"))
        merged_replies = _count_replies(res.get("merged_comments"))
        return max(0, merged_replies - base_replies)

    def _recompute(self) -> None:
        if self._revised_payload is None:
            self._result_data = None
            if self.combine_button is not None:
                self.combine_button.setEnabled(False)
            return

        collab_author = self.author_edit.text().strip() or "Collaborator"
        include_comments = bool(self.include_comments_cb.isChecked())
        try:
            res = compare_and_combine_payloads(
                self._base_payload,
                self._revised_payload,
                collaborator_author=collab_author,
                include_comments=include_comments,
            )
        except Exception as exc:
            self._result_data = None
            if self.combine_button is not None:
                self.combine_button.setEnabled(False)
            self.summary_label.setText(
                f"<span style='color:{self._pal['del_fg']}; font-weight:bold;'>Comparison failed:</span> "
                f"{html.escape(str(exc))}"
            )
            self._set_placeholder_preview(f"Comparison error: {html.escape(str(exc))}")
            return

        self._result_data = res if isinstance(res, dict) else None
        if self.combine_button is not None:
            self.combine_button.setEnabled(self._result_data is not None)

        if self._result_data is None:
            return

        pal = self._pal
        ins_cnt = int(self._result_data.get("insertions_count") or 0)
        del_cnt = int(self._result_data.get("deletions_count") or 0)
        new_comm_cnt = self._resolve_new_comments_count(self._result_data)
        new_reply_cnt = self._resolve_new_replies_count(self._result_data)

        self.summary_label.setText(
            f"<b>Summary ({html.escape(collab_author)}):</b> "
            f"<span style='color:{pal['ins_fg']}; font-weight:bold;'>+{ins_cnt} insertions</span>"
            f"&nbsp;&nbsp;|&nbsp;&nbsp;"
            f"<span style='color:{pal['del_fg']}; font-weight:bold;'>-{del_cnt} deletions</span>"
            f"&nbsp;&nbsp;|&nbsp;&nbsp;"
            f"<span style='font-weight:bold;'>+{new_comm_cnt} new comments</span>"
            f"&nbsp;&nbsp;|&nbsp;&nbsp;"
            f"<span style='font-weight:bold;'>+{new_reply_cnt} new replies</span>"
        )
        self.preview_browser.setHtml(build_diff_preview_html(self._result_data, dark=self._dark))

    def result_data(self) -> Optional[dict]:
        """Return the computed ``compare_and_combine_payloads`` result dictionary."""
        return self._result_data

    def open_as_new(self) -> bool:
        """Return True if user selected opening as a new combined document tab."""
        return bool(self.new_copy_radio.isChecked())
