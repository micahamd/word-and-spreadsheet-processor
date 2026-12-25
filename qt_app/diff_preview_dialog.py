"""PySide6 preview dialog for AST-level AI track-change redlines."""

from __future__ import annotations

import html
from typing import Any, Dict, List, Optional

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QDialog,
    QDialogButtonBox,
    QFrame,
    QHBoxLayout,
    QLabel,
    QTextBrowser,
    QVBoxLayout,
    QWidget,
)


def _accent_tokens(dark: bool, accent: str = "") -> tuple[str, str, str]:
    col = QColor((accent or "").strip() or "#4f46e5")
    if not col.isValid():
        col = QColor("#4f46e5")
    bg = col.name()
    lum = 0.299 * col.red() + 0.587 * col.green() + 0.114 * col.blue()
    fg = "#0f172a" if lum > 150.0 else "#ffffff"
    hover = col.lighter(115).name() if dark else col.darker(115).name()
    return bg, fg, hover


def _palette(dark: bool, accent: str = "") -> Dict[str, str]:
    btn_pri_bg, btn_pri_fg, btn_pri_hover = _accent_tokens(dark, accent)
    if dark:
        return {
            "dialog_bg": "#18181b",
            "dialog_fg": "#e4e4e7",
            "banner_bg": "#27272a",
            "banner_border": "#3f3f46",
            "banner_fg": "#f4f4f5",
            "banner_muted": "#a1a1aa",
            "browser_bg": "#1e1e22",
            "browser_border": "#3f3f46",
            "browser_fg": "#e4e4e7",
            "card_border": "#3f3f46",
            "card_unchanged_fg": "#a1a1aa",
            "ins_bg": "#14532d",
            "ins_fg": "#86efac",
            "del_bg": "#7f1d1d",
            "del_fg": "#fca5a5",
            "badge_mod_bg": "#78350f",
            "badge_mod_fg": "#fde68a",
            "badge_ins_bg": "#14532d",
            "badge_ins_fg": "#86efac",
            "badge_del_bg": "#7f1d1d",
            "badge_del_fg": "#fca5a5",
            "badge_unc_bg": "#27272a",
            "badge_unc_fg": "#a1a1aa",
            "btn_bg": "#27272a",
            "btn_fg": "#e4e4e7",
            "btn_border": "#3f3f46",
            "btn_hover": "#3f3f46",
            "btn_primary_bg": btn_pri_bg,
            "btn_primary_fg": btn_pri_fg,
            "btn_primary_hover": btn_pri_hover,
        }
    return {
        "dialog_bg": "#f8fafc",
        "dialog_fg": "#0f172a",
        "banner_bg": "#f1f5f9",
        "banner_border": "#cbd5e1",
        "banner_fg": "#1e293b",
        "banner_muted": "#475569",
        "browser_bg": "#ffffff",
        "browser_border": "#cbd5e1",
        "browser_fg": "#1e293b",
        "card_border": "#e2e8f0",
        "card_unchanged_fg": "#64748b",
        "ins_bg": "#dcfce7",
        "ins_fg": "#166534",
        "del_bg": "#fee2e2",
        "del_fg": "#991b1b",
        "badge_mod_bg": "#fef3c7",
        "badge_mod_fg": "#92400e",
        "badge_ins_bg": "#dcfce7",
        "badge_ins_fg": "#166534",
        "badge_del_bg": "#fee2e2",
        "badge_del_fg": "#991b1b",
        "badge_unc_bg": "#f1f5f9",
        "badge_unc_fg": "#64748b",
        "btn_bg": "#ffffff",
        "btn_fg": "#0f172a",
        "btn_border": "#cbd5e1",
        "btn_hover": "#e2e8f0",
        "btn_primary_bg": btn_pri_bg,
        "btn_primary_fg": btn_pri_fg,
        "btn_primary_hover": btn_pri_hover,
    }


def _escape_with_breaks(text: str) -> str:
    return html.escape(text or "").replace("\n", "<br/>")


def _format_block_type_label(block_type: str) -> str:
    mapping = {
        "paragraph": "Paragraph",
        "heading": "Heading",
        "caption": "Caption",
        "codeBlock": "Code Block",
        "bulletList": "Bullet List",
        "orderedList": "Ordered List",
        "taskList": "Task List",
        "blockquote": "Blockquote",
        "table": "Table",
        "horizontalRule": "Horizontal Rule",
        "pageBreak": "Page Break",
        "sectionBreak": "Section Break",
        "mathBlock": "Math Block",
        "image": "Image",
    }
    return mapping.get(block_type, block_type or "Block")


def build_diff_preview_html(diff_result: Dict[str, Any], dark: bool = False) -> str:
    """Build Qt-compatible HTML redline preview from ``compute_ast_track_changes`` output."""
    pal = _palette(dark)
    items: List[Dict[str, Any]] = list((diff_result or {}).get("preview_items") or [])

    if not items:
        return (
            f"<html><body style='background-color:{pal['browser_bg']}; color:{pal['card_unchanged_fg']}; "
            "font-family: Segoe UI, sans-serif; font-size: 10pt; padding: 16px;'>"
            "<p><i>No document blocks to preview.</i></p></body></html>"
        )

    parts: List[str] = [
        f"<html><body style='background-color:{pal['browser_bg']}; color:{pal['browser_fg']}; "
        "font-family: Segoe UI, Arial, sans-serif; font-size: 10pt; margin: 10px;'>"
    ]

    for item in items:
        kind = str(item.get("kind") or "unchanged").lower()
        btype = _format_block_type_label(str(item.get("block_type") or "paragraph"))
        before = str(item.get("before") or "")
        after = str(item.get("after") or "")
        hunks: List[Dict[str, Any]] = list(item.get("hunks") or [])

        if kind == "modified":
            badge_text = "[MODIFIED]"
            badge_bg, badge_fg = pal["badge_mod_bg"], pal["badge_mod_fg"]
            body_color = pal["browser_fg"]
        elif kind == "inserted":
            badge_text = "[INSERTED]"
            badge_bg, badge_fg = pal["badge_ins_bg"], pal["badge_ins_fg"]
            body_color = pal["browser_fg"]
        elif kind == "deleted":
            badge_text = "[DELETED]"
            badge_bg, badge_fg = pal["badge_del_bg"], pal["badge_del_fg"]
            body_color = pal["browser_fg"]
        else:
            badge_text = "UNCHANGED"
            badge_bg, badge_fg = pal["badge_unc_bg"], pal["badge_unc_fg"]
            body_color = pal["card_unchanged_fg"]

        if hunks:
            inline_chunks: List[str] = []
            for h in hunks:
                op = str(h.get("op") or "equal").lower()
                txt = _escape_with_breaks(str(h.get("text") or ""))
                if not txt:
                    continue
                if op == "insert":
                    inline_chunks.append(
                        f"<span style='background-color:{pal['ins_bg']}; color:{pal['ins_fg']}; "
                        f"text-decoration:underline;'><u>{txt}</u></span>"
                    )
                elif op == "delete":
                    inline_chunks.append(
                        f"<span style='background-color:{pal['del_bg']}; color:{pal['del_fg']}; "
                        f"text-decoration:line-through;'><s>{txt}</s></span>"
                    )
                else:
                    inline_chunks.append(txt)
            body_html = "".join(inline_chunks)
        elif kind == "inserted":
            escaped = _escape_with_breaks(after)
            body_html = (
                f"<span style='background-color:{pal['ins_bg']}; color:{pal['ins_fg']}; "
                f"text-decoration:underline;'><u>{escaped}</u></span>"
                if escaped
                else "<i>(empty block)</i>"
            )
        elif kind == "deleted":
            escaped = _escape_with_breaks(before)
            body_html = (
                f"<span style='background-color:{pal['del_bg']}; color:{pal['del_fg']}; "
                f"text-decoration:line-through;'><s>{escaped}</s></span>"
                if escaped
                else "<i>(empty block)</i>"
            )
        else:
            escaped = _escape_with_breaks(after or before)
            body_html = escaped if escaped else "<i>(empty)</i>"

        parts.append(
            f"<div style='border-bottom: 1px solid {pal['card_border']}; padding: 8px 6px; margin-bottom: 6px;'>"
            f"<div style='margin-bottom: 4px;'>"
            f"<span style='background-color:{badge_bg}; color:{badge_fg}; font-weight:bold; "
            f"font-size:8.5pt; padding: 1px 6px;'>{html.escape(badge_text)}</span>"
            f"&nbsp;<span style='color:{pal['banner_muted']}; font-size:8.5pt; font-weight:600;'>"
            f"{html.escape(btype)}</span>"
            f"</div>"
            f"<div style='color:{body_color}; line-height: 1.45;'>{body_html}</div>"
            f"</div>"
        )

    parts.append("</body></html>")
    return "".join(parts)


class AIDiffPreviewDialog(QDialog):
    """Modal preview dialog showing block-by-block AST track changes before applying."""

    def __init__(
        self,
        diff_result: dict,
        dark: bool = False,
        accent: str = "",
        parent: Optional[QWidget] = None,
    ) -> None:
        super().__init__(parent)
        self._diff_result: Dict[str, Any] = diff_result if isinstance(diff_result, dict) else {}
        self._dark = bool(dark)
        self._accent = str(accent or "").strip()
        pal = _palette(self._dark, accent=self._accent)

        self.setWindowTitle("AI Track Changes Preview")
        self.resize(780, 580)
        self.setMinimumSize(540, 400)

        self.setStyleSheet(
            f"QDialog {{ background-color: {pal['dialog_bg']}; color: {pal['dialog_fg']}; }}"
            f"QLabel {{ color: {pal['dialog_fg']}; background: transparent; }}"
            f"QTextBrowser {{ background-color: {pal['browser_bg']}; color: {pal['browser_fg']}; "
            f"border: 1px solid {pal['browser_border']}; border-radius: 6px; padding: 4px; }}"
            f"QPushButton {{ background-color: {pal['btn_bg']}; color: {pal['btn_fg']}; "
            f"border: 1px solid {pal['btn_border']}; border-radius: 5px; padding: 6px 14px; font-weight: 500; }}"
            f"QPushButton:hover {{ background-color: {pal['btn_hover']}; }}"
        )

        root = QVBoxLayout(self)
        root.setContentsMargins(14, 14, 14, 14)
        root.setSpacing(10)

        # Summary banner
        banner = QFrame(self)
        banner.setFrameShape(QFrame.Shape.StyledPanel)
        banner.setStyleSheet(
            f"QFrame {{ background-color: {pal['banner_bg']}; border: 1px solid {pal['banner_border']}; "
            "border-radius: 6px; padding: 8px 12px; }"
        )
        banner_layout = QHBoxLayout(banner)
        banner_layout.setContentsMargins(8, 6, 8, 6)

        b_mod = int(self._diff_result.get("blocks_modified") or 0)
        b_ins = int(self._diff_result.get("blocks_inserted") or 0)
        b_del = int(self._diff_result.get("blocks_deleted") or 0)
        ins_cnt = int(self._diff_result.get("insertions_count") or 0)
        del_cnt = int(self._diff_result.get("deletions_count") or 0)

        summary_html = (
            f"<b>Blocks:</b> {b_mod} modified, {b_ins} inserted, {b_del} deleted"
            f"&nbsp;&nbsp;|&nbsp;&nbsp;"
            f"<b>Track Changes:</b> "
            f"<span style='color:{pal['ins_fg']}; font-weight:bold;'>+{ins_cnt} ins</span>"
            f"&nbsp;/&nbsp;"
            f"<span style='color:{pal['del_fg']}; font-weight:bold;'>-{del_cnt} del</span>"
        )
        self.summary_label = QLabel(summary_html, banner)
        self.summary_label.setTextFormat(Qt.TextFormat.RichText)
        self.summary_label.setWordWrap(True)
        self.summary_label.setStyleSheet(f"border: none; background: transparent; color: {pal['banner_fg']};")
        banner_layout.addWidget(self.summary_label, 1)
        root.addWidget(banner)

        # Scrollable block-by-block redline preview
        self.preview_browser = QTextBrowser(self)
        self.preview_browser.setReadOnly(True)
        self.preview_browser.setOpenExternalLinks(False)
        self.preview_browser.setHtml(build_diff_preview_html(self._diff_result, dark=self._dark))
        root.addWidget(self.preview_browser, 1)

        # Action buttons
        button_box = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            parent=self,
        )
        self.apply_button = button_box.button(QDialogButtonBox.StandardButton.Ok)
        if self.apply_button is not None:
            self.apply_button.setText("Apply as Track Changes")
            self.apply_button.setDefault(True)
            self.apply_button.setStyleSheet(
                f"QPushButton {{ background-color: {pal['btn_primary_bg']}; color: {pal['btn_primary_fg']}; "
                "border: none; border-radius: 5px; padding: 6px 16px; font-weight: 600; }"
                f"QPushButton:hover {{ background-color: {pal['btn_primary_hover']}; }}"
            )
        self.cancel_button = button_box.button(QDialogButtonBox.StandardButton.Cancel)
        if self.cancel_button is not None:
            self.cancel_button.setText("Cancel")
        button_box.accepted.connect(self.accept)
        button_box.rejected.connect(self.reject)
        root.addWidget(button_box)
