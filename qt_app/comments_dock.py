"""PySide6 Comments & Track Changes Review QDockWidget."""

import copy
import getpass
import re
from typing import Dict, List, Optional

from PySide6.QtCore import Qt, QTimer, Signal
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QButtonGroup,
    QCheckBox,
    QDockWidget,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)


def _format_short_date(raw_date: str) -> str:
    """Format ISO-8601 date strings as ``YYYY-MM-DD HH:MM`` with raw fallback."""
    text = (raw_date or "").strip()
    if not text:
        return ""
    m = re.match(r"^(\d{4}-\d{2}-\d{2})[T ](\d{2}:\d{2})", text)
    if m:
        return f"{m.group(1)} {m.group(2)}"
    return text


def _clear_layout(layout: QVBoxLayout) -> None:
    """Remove and schedule deletion of all widgets/sublayouts inside ``layout``."""
    while layout.count():
        item = layout.takeAt(0)
        widget = item.widget()
        if widget is not None:
            widget.deleteLater()
        elif item.layout() is not None:
            _clear_sublayout(item.layout())


def _clear_sublayout(layout) -> None:
    while layout.count():
        item = layout.takeAt(0)
        widget = item.widget()
        if widget is not None:
            widget.deleteLater()
        elif item.layout() is not None:
            _clear_sublayout(item.layout())


class CommentsReviewDock(QDockWidget):
    """Dockable sidebar with tabbed Comments threads and Track Changes review."""

    # Comments tab signals
    set_author_requested = Signal()
    add_comment_requested = Signal()
    jumpToComment = Signal(str)
    replySubmitted = Signal(str, str)
    resolveToggled = Signal(str)
    deleteThreadRequested = Signal(str)
    deleteReplyRequested = Signal(str, str)

    # Track Changes tab signals
    trackChangesToggled = Signal(bool)
    acceptAllRequested = Signal()
    rejectAllRequested = Signal()
    jumpToChange = Signal(str)
    acceptChangeRequested = Signal(str)
    rejectChangeRequested = Signal(str)

    def __init__(
        self,
        parent: Optional[QWidget] = None,
        author_name: Optional[str] = None,
    ) -> None:
        super().__init__("Comments & Review", parent)
        self.setObjectName("commentsReviewDock")
        self.setAllowedAreas(
            Qt.DockWidgetArea.LeftDockWidgetArea | Qt.DockWidgetArea.RightDockWidgetArea
        )

        self._author_name: str = self._resolve_default_author(author_name)
        self._comments: List[dict] = []
        self._track_changes: List[dict] = []
        self._filter_mode: str = "all"
        self._highlighted_comment_id: Optional[str] = None
        self._reply_open_cid: Optional[str] = None
        self._comment_cards: Dict[str, QFrame] = {}
        self._changes_ui_dirty: bool = False
        self._rendered_changes_sig: Optional[tuple] = None
        self._change_card_entries: List[dict] = []
        self._is_dark: bool = False
        self._accent: str = "#7c3aed"

        self._build_ui()
        self._apply_chrome_theme()
        self._refresh_comments_ui()
        self._refresh_track_changes_ui()

    @staticmethod
    def _resolve_default_author(author_name: Optional[str]) -> str:
        cleaned = (author_name or "").strip()
        if cleaned:
            return cleaned
        try:
            return getpass.getuser() or "Reviewer"
        except Exception:
            return "Reviewer"

    def _build_ui(self) -> None:
        container = QWidget(self)
        root_layout = QVBoxLayout(container)
        root_layout.setContentsMargins(4, 4, 4, 4)
        root_layout.setSpacing(4)

        self.tabs = QTabWidget(container)
        self.tabs.currentChanged.connect(self._on_tab_changed)
        root_layout.addWidget(self.tabs)

        self._build_comments_tab()
        self._build_track_changes_tab()

        self.setWidget(container)
        self.setMinimumWidth(290)

    def _build_comments_tab(self) -> None:
        tab = QWidget(self.tabs)
        layout = QVBoxLayout(tab)
        layout.setContentsMargins(6, 6, 6, 6)
        layout.setSpacing(6)

        # Top row: Author pill + Add Comment button
        top_row = QHBoxLayout()
        top_row.setContentsMargins(0, 0, 0, 0)
        top_row.setSpacing(6)

        self.author_btn = QPushButton(f"Author: {self._author_name}".replace("&", "&&"), tab)
        self.author_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.author_btn.setToolTip("Change reviewer author name")
        self.author_btn.clicked.connect(self.set_author_requested.emit)

        self.add_comment_btn = QPushButton("+ Add Comment", tab)
        self.add_comment_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.add_comment_btn.clicked.connect(self.add_comment_requested.emit)

        top_row.addWidget(self.author_btn, 1)
        top_row.addWidget(self.add_comment_btn)
        layout.addLayout(top_row)

        # Filter bar: All / Open / Resolved
        filter_row = QHBoxLayout()
        filter_row.setContentsMargins(0, 0, 0, 0)
        filter_row.setSpacing(4)

        self._filter_group = QButtonGroup(tab)
        self._filter_group.setExclusive(True)
        self._filter_buttons: Dict[str, QPushButton] = {}

        for mode, label in (("all", "All (0)"), ("open", "Open (0)"), ("resolved", "Resolved (0)")):
            btn = QPushButton(label, tab)
            btn.setCheckable(True)
            btn.setCursor(Qt.CursorShape.PointingHandCursor)
            btn.setChecked(mode == self._filter_mode)
            btn.clicked.connect(lambda _checked=False, m=mode: self._set_filter_mode(m))
            self._filter_group.addButton(btn)
            self._filter_buttons[mode] = btn
            filter_row.addWidget(btn)

        filter_row.addStretch(1)
        layout.addLayout(filter_row)

        # Scrollable comment thread cards
        self.comments_scroll = QScrollArea(tab)
        self.comments_scroll.setWidgetResizable(True)
        self.comments_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.comments_scroll.setFrameShape(QFrame.Shape.NoFrame)

        self._comments_container = QWidget(self.comments_scroll)
        self._comments_layout = QVBoxLayout(self._comments_container)
        self._comments_layout.setContentsMargins(0, 2, 2, 6)
        self._comments_layout.setSpacing(8)
        self._comments_layout.addStretch(1)

        self.comments_scroll.setWidget(self._comments_container)
        layout.addWidget(self.comments_scroll, 1)

        self.tabs.addTab(tab, "Comments (0)")

    def _build_track_changes_tab(self) -> None:
        tab = QWidget(self.tabs)
        layout = QVBoxLayout(tab)
        layout.setContentsMargins(6, 6, 6, 6)
        layout.setSpacing(6)

        # Top controls: Suggesting Mode checkbox + Accept All / Reject All
        ctrl_row = QHBoxLayout()
        ctrl_row.setContentsMargins(0, 0, 0, 0)
        ctrl_row.setSpacing(6)

        self.track_changes_checkbox = QCheckBox("Suggesting Mode", tab)
        self.track_changes_checkbox.toggled.connect(self.trackChangesToggled.emit)

        self.accept_all_btn = QPushButton("Accept All", tab)
        self.accept_all_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.accept_all_btn.clicked.connect(self.acceptAllRequested.emit)

        self.reject_all_btn = QPushButton("Reject All", tab)
        self.reject_all_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.reject_all_btn.clicked.connect(self.rejectAllRequested.emit)

        ctrl_row.addWidget(self.track_changes_checkbox)
        ctrl_row.addStretch(1)
        ctrl_row.addWidget(self.accept_all_btn)
        ctrl_row.addWidget(self.reject_all_btn)
        layout.addLayout(ctrl_row)

        # Scrollable tracked changes list
        self.changes_scroll = QScrollArea(tab)
        self.changes_scroll.setWidgetResizable(True)
        self.changes_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.changes_scroll.setFrameShape(QFrame.Shape.NoFrame)

        self._changes_container = QWidget(self.changes_scroll)
        self._changes_layout = QVBoxLayout(self._changes_container)
        self._changes_layout.setContentsMargins(0, 2, 2, 6)
        self._changes_layout.setSpacing(8)
        self._changes_layout.addStretch(1)

        self.changes_scroll.setWidget(self._changes_container)
        layout.addWidget(self.changes_scroll, 1)

        self.tabs.addTab(tab, "Track Changes (0)")

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------

    def apply_theme(self, dark: bool, accent: Optional[str] = None) -> None:
        """Apply light or dark theme styling to dock controls and cards."""
        self._is_dark = bool(dark)
        self._accent = (accent or "").strip() or ("#8b5cf6" if self._is_dark else "#7c3aed")
        self._apply_chrome_theme()
        self._refresh_comments_ui()
        self._rendered_changes_sig = None
        if self.isVisible() and self.tabs.currentIndex() == 1:
            self._refresh_track_changes_ui()
        else:
            self._changes_ui_dirty = True

    def _apply_chrome_theme(self) -> None:
        accent = self._accent or ("#8b5cf6" if self._is_dark else "#7c3aed")
        q_acc = QColor(accent)
        if q_acc.isValid():
            lum = 0.299 * q_acc.red() + 0.587 * q_acc.green() + 0.114 * q_acc.blue()
            acc_fg = "#0f172a" if lum > 150.0 else "#ffffff"
            hover_accent = (
                q_acc.lighter(115).name() if self._is_dark else q_acc.darker(115).name()
            )
        else:
            acc_fg = "#ffffff"
            hover_accent = accent

        self.add_comment_btn.setStyleSheet(
            f"QPushButton {{ background-color: {accent}; color: {acc_fg}; border: none; "
            "border-radius: 4px; padding: 4px 10px; font-weight: 600; font-size: 11px; }"
            f"QPushButton:hover {{ background-color: {hover_accent}; }}"
        )

        if self._is_dark:
            self.author_btn.setStyleSheet(
                "QPushButton { background-color: #1e293b; color: #e2e8f0; "
                "border: 1px solid #334155; border-radius: 11px; "
                "padding: 3px 10px; font-size: 11px; text-align: left; }"
                f"QPushButton:hover {{ border-color: {accent}; }}"
            )
            filter_style = (
                "QPushButton { background-color: #1e293b; color: #e2e8f0; "
                "border: 1px solid #334155; border-radius: 4px; padding: 3px 8px; font-size: 11px; }"
                f"QPushButton:checked {{ background-color: {accent}; color: {acc_fg}; "
                f"border-color: {accent}; font-weight: 600; }}"
            )
            self.accept_all_btn.setStyleSheet(
                "QPushButton { background-color: #14532d; color: #bbf7d0; "
                "border: 1px solid #166534; border-radius: 4px; padding: 3px 8px; font-size: 11px; }"
                "QPushButton:hover { background-color: #166534; }"
                "QPushButton:disabled { background-color: #1e293b; color: #64748b; border-color: #334155; }"
            )
            self.reject_all_btn.setStyleSheet(
                "QPushButton { background-color: #7f1d1d; color: #fecaca; "
                "border: 1px solid #991b1b; border-radius: 4px; padding: 3px 8px; font-size: 11px; }"
                "QPushButton:hover { background-color: #991b1b; }"
                "QPushButton:disabled { background-color: #1e293b; color: #64748b; border-color: #334155; }"
            )
        else:
            self.author_btn.setStyleSheet(
                "QPushButton { border: 1px solid #cbd5e1; border-radius: 11px; "
                "padding: 3px 10px; font-size: 11px; text-align: left; }"
                f"QPushButton:hover {{ border-color: {accent}; }}"
            )
            filter_style = (
                "QPushButton { border: 1px solid #d1d5db; border-radius: 4px; "
                "padding: 3px 8px; font-size: 11px; }"
                f"QPushButton:checked {{ background-color: {accent}; color: {acc_fg}; "
                f"border-color: {accent}; font-weight: 600; }}"
            )
            self.accept_all_btn.setStyleSheet(
                "QPushButton { background-color: #dcfce7; color: #166534; "
                "border: 1px solid #86efac; border-radius: 4px; padding: 3px 8px; font-size: 11px; }"
                "QPushButton:hover { background-color: #bbf7d0; }"
                "QPushButton:disabled { background-color: #f1f5f9; color: #94a3b8; border-color: #cbd5e1; }"
            )
            self.reject_all_btn.setStyleSheet(
                "QPushButton { background-color: #fee2e2; color: #991b1b; "
                "border: 1px solid #fca5a5; border-radius: 4px; padding: 3px 8px; font-size: 11px; }"
                "QPushButton:hover { background-color: #fecaca; }"
                "QPushButton:disabled { background-color: #f1f5f9; color: #94a3b8; border-color: #cbd5e1; }"
            )
        for btn in self._filter_buttons.values():
            btn.setStyleSheet(filter_style)

        if self._is_dark:
            self._changes_container.setStyleSheet(
                "QFrame#trackChangeCard { border: 1px solid #334155; border-radius: 6px; background-color: #1e293b; }"
                "QLabel#tcBadgeDel { background-color: #7f1d1d; color: #fecaca; border: 1px solid #991b1b; "
                "border-radius: 4px; padding: 1px 6px; font-size: 10px; font-weight: 700; }"
                "QLabel#tcBadgeIns { background-color: #14532d; color: #bbf7d0; border: 1px solid #166534; "
                "border-radius: 4px; padding: 1px 6px; font-size: 10px; font-weight: 700; }"
                "QLabel#tcAuthor { color: #f1f5f9; font-weight: 600; font-size: 11px; border: none; background: transparent; }"
                "QLabel#tcDate { color: #94a3b8; font-size: 10px; border: none; background: transparent; }"
                "QLabel#tcSnippetDel { color: #fca5a5; text-decoration: line-through; border: none; background: transparent; }"
                "QLabel#tcSnippetIns { color: #86efac; border: none; background: transparent; }"
                "QPushButton#tcJumpBtn { background-color: #0f172a; color: #e2e8f0; "
                "padding: 2px 8px; font-size: 11px; border-radius: 4px; border: 1px solid #475569; }"
                "QPushButton#tcJumpBtn:hover { background-color: #334155; }"
                "QPushButton#tcAcceptBtn { padding: 2px 8px; font-size: 11px; border-radius: 4px; "
                "background-color: #14532d; color: #bbf7d0; border: 1px solid #166534; }"
                "QPushButton#tcAcceptBtn:hover { background-color: #166534; }"
                "QPushButton#tcRejectBtn { padding: 2px 8px; font-size: 11px; border-radius: 4px; "
                "background-color: #7f1d1d; color: #fecaca; border: 1px solid #991b1b; }"
                "QPushButton#tcRejectBtn:hover { background-color: #991b1b; }"
            )
        else:
            self._changes_container.setStyleSheet(
                "QFrame#trackChangeCard { border: 1px solid #d1d5db; border-radius: 6px; }"
                "QLabel#tcBadgeDel { background-color: #fee2e2; color: #991b1b; border: 1px solid #fca5a5; "
                "border-radius: 4px; padding: 1px 6px; font-size: 10px; font-weight: 700; }"
                "QLabel#tcBadgeIns { background-color: #dcfce7; color: #166534; border: 1px solid #86efac; "
                "border-radius: 4px; padding: 1px 6px; font-size: 10px; font-weight: 700; }"
                "QLabel#tcAuthor { font-weight: 600; font-size: 11px; }"
                "QLabel#tcDate { color: #6b7280; font-size: 10px; }"
                "QLabel#tcSnippetDel { color: #991b1b; text-decoration: line-through; }"
                "QLabel#tcSnippetIns { color: #166534; }"
                "QPushButton#tcJumpBtn { padding: 2px 8px; font-size: 11px; border-radius: 4px; "
                "border: 1px solid #d1d5db; }"
                "QPushButton#tcAcceptBtn { padding: 2px 8px; font-size: 11px; border-radius: 4px; "
                "background-color: #dcfce7; color: #166534; border: 1px solid #86efac; }"
                "QPushButton#tcRejectBtn { padding: 2px 8px; font-size: 11px; border-radius: 4px; "
                "background-color: #fee2e2; color: #991b1b; border: 1px solid #fca5a5; }"
            )

    def set_author_name(self, name: str) -> None:
        cleaned = (name or "").strip() or "Reviewer"
        self._author_name = cleaned
        self.author_btn.setText(f"Author: {cleaned}".replace("&", "&&"))

    def update_comments(self, comments: list) -> None:
        self._comments = copy.deepcopy(list(comments or []))
        if self._reply_open_cid and not any(
            str(c.get("id") or "") == self._reply_open_cid for c in self._comments if isinstance(c, dict)
        ):
            self._reply_open_cid = None
        self._refresh_comments_ui()

    def showEvent(self, event) -> None:
        super().showEvent(event)
        if self._changes_ui_dirty and self.tabs.currentIndex() == 1:
            self._refresh_track_changes_ui()

    def _on_tab_changed(self, index: int) -> None:
        if index == 1 and self._changes_ui_dirty and self.isVisible():
            self._refresh_track_changes_ui()

    @staticmethod
    def _track_change_key(change: dict) -> tuple:
        return (
            str(change.get("changeId") or change.get("id") or ""),
            str(change.get("kind") or "insertion").lower(),
            str(change.get("author") or ""),
        )

    @staticmethod
    def _track_changes_signature(changes: List[dict]) -> tuple:
        return tuple(
            (
                str(c.get("changeId") or c.get("id") or ""),
                str(c.get("kind") or "insertion").lower(),
                str(c.get("author") or ""),
                str(c.get("date") or ""),
                str(c.get("text") or ""),
            )
            for c in changes
        )

    @staticmethod
    def _format_tc_snippet(raw_text: object) -> str:
        text = str(raw_text or "").replace("\n", " ")
        if len(text) > 160:
            return text[:157] + "..."
        return text or "(empty)"

    def update_track_changes(self, changes: list) -> None:
        valid = [dict(c) for c in (changes or []) if isinstance(c, dict)]
        self._track_changes = valid
        count = len(valid)
        self.tabs.setTabText(1, f"Track Changes ({count})")
        self.accept_all_btn.setEnabled(count > 0)
        self.reject_all_btn.setEnabled(count > 0)

        sig = self._track_changes_signature(valid)
        if sig == self._rendered_changes_sig and not self._changes_ui_dirty:
            return

        if not self.isVisible() or self.tabs.currentIndex() != 1:
            self._changes_ui_dirty = True
            return

        if valid and len(valid) == len(self._change_card_entries):
            keys_match = all(
                self._track_change_key(valid[i]) == self._change_card_entries[i]["key"]
                for i in range(len(valid))
            )
            if keys_match:
                for i, change in enumerate(valid):
                    entry = self._change_card_entries[i]
                    snippet = self._format_tc_snippet(change.get("text"))
                    if entry["snippet_text"] != snippet:
                        entry["snippet_lbl"].setText(snippet)
                        entry["snippet_text"] = snippet
                    dt = _format_short_date(str(change.get("date") or ""))
                    if entry["dt_text"] != dt:
                        entry["dt_lbl"].setText(dt)
                        entry["dt_lbl"].setVisible(bool(dt))
                        entry["dt_text"] = dt
                self._rendered_changes_sig = sig
                self._changes_ui_dirty = False
                return

        self._refresh_track_changes_ui()

    def set_track_changes_enabled(self, enabled: bool) -> None:
        self.track_changes_checkbox.blockSignals(True)
        try:
            self.track_changes_checkbox.setChecked(bool(enabled))
        finally:
            self.track_changes_checkbox.blockSignals(False)

    def highlight_comment(self, comment_id: str) -> None:
        cid = str(comment_id or "").strip()
        self._highlighted_comment_id = cid or None
        self.tabs.setCurrentIndex(0)

        target = next(
            (c for c in self._comments if isinstance(c, dict) and str(c.get("id") or "") == cid),
            None,
        )
        if target is not None:
            is_resolved = bool(target.get("resolved"))
            if (self._filter_mode == "open" and is_resolved) or (
                self._filter_mode == "resolved" and not is_resolved
            ):
                self._filter_mode = "all"
                self._filter_buttons["all"].setChecked(True)

        self._refresh_comments_ui()
        card = self._comment_cards.get(cid)
        if card is not None:
            QTimer.singleShot(0, lambda c=card: self._ensure_comment_card_visible(c))

    def reset_selection_state(self) -> None:
        """Clear active comment highlight and open inline reply state."""
        had_state = (
            self._highlighted_comment_id is not None
            or self._reply_open_cid is not None
        )
        self._highlighted_comment_id = None
        self._reply_open_cid = None
        if had_state:
            self._refresh_comments_ui()

    # ------------------------------------------------------------------
    # Internal Rendering — Comments
    # ------------------------------------------------------------------

    def _set_filter_mode(self, mode: str) -> None:
        if mode in ("all", "open", "resolved") and mode != self._filter_mode:
            self._filter_mode = mode
            self._refresh_comments_ui()

    def _visible_comments(self) -> List[dict]:
        valid = [c for c in self._comments if isinstance(c, dict)]
        if self._filter_mode == "open":
            return [c for c in valid if not c.get("resolved")]
        if self._filter_mode == "resolved":
            return [c for c in valid if c.get("resolved")]
        return valid

    def _refresh_comments_ui(self) -> None:
        valid = [c for c in self._comments if isinstance(c, dict)]
        total = len(valid)
        resolved_cnt = sum(1 for c in valid if c.get("resolved"))
        open_cnt = total - resolved_cnt

        self.tabs.setTabText(0, f"Comments ({total})")
        self._filter_buttons["all"].setText(f"All ({total})")
        self._filter_buttons["open"].setText(f"Open ({open_cnt})")
        self._filter_buttons["resolved"].setText(f"Resolved ({resolved_cnt})")

        self._comment_cards.clear()
        _clear_layout(self._comments_layout)

        visible = self._visible_comments()
        if not visible:
            empty_msg = (
                "No comments yet.\nSelect text and click '+ Add Comment' to start a thread."
                if total == 0
                else f"No {self._filter_mode} comments."
            )
            empty_lbl = QLabel(empty_msg, self._comments_container)
            empty_lbl.setWordWrap(True)
            empty_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
            empty_color = "#94a3b8" if self._is_dark else "#6b7280"
            empty_lbl.setStyleSheet(f"color: {empty_color}; padding: 24px 12px;")
            self._comments_layout.addWidget(empty_lbl)
            self._comments_layout.addStretch(1)
            return

        for thread in visible:
            card = self._create_comment_card(thread)
            self._comments_layout.addWidget(card)
        self._comments_layout.addStretch(1)

    def _create_comment_card(self, thread: dict) -> QFrame:
        cid = str(thread.get("id") or "")
        resolved = bool(thread.get("resolved"))
        highlighted = cid != "" and cid == self._highlighted_comment_id

        card = QFrame(self._comments_container)
        card.setObjectName("commentCard")
        accent = self._accent or ("#8b5cf6" if self._is_dark else "#7c3aed")
        q_acc = QColor(accent)
        if self._is_dark:
            border_color = accent if highlighted else "#334155"
            border_width = "2px" if highlighted else "1px"
            hl_bg = (
                f"rgba({q_acc.red()}, {q_acc.green()}, {q_acc.blue()}, 0.18)"
                if q_acc.isValid()
                else "#1e1b4b"
            )
            bg_color = hl_bg if highlighted else (
                "#182230" if resolved else "#1e293b"
            )
            quote_style = (
                "QPushButton { background-color: #292524; color: #fcd34d; border: 1px solid #44403c; "
                "border-radius: 4px; padding: 4px 7px; font-style: italic; font-size: 11px; "
                "text-align: left; }"
                "QPushButton:hover { background-color: #44403c; }"
            )
            author_style = "color: #f1f5f9; font-weight: 700; font-size: 12px; border: none; background: transparent;"
            date_style = "color: #94a3b8; font-size: 10px; border: none; background: transparent;"
            resolved_style = (
                "background-color: #14532d; color: #bbf7d0; border-radius: 8px; "
                "padding: 1px 6px; font-size: 10px; font-weight: 700;"
            )
            body_style = "color: #e2e8f0; border: none; background: transparent;"
            act_style = (
                "QPushButton { background-color: #0f172a; color: #e2e8f0; "
                "padding: 2px 8px; font-size: 11px; border-radius: 4px; border: 1px solid #475569; }"
                "QPushButton:hover { background-color: #334155; }"
            )
            del_style = (
                "QPushButton { background-color: #450a0a; color: #fca5a5; "
                "padding: 2px 8px; font-size: 11px; border-radius: 4px; border: 1px solid #991b1b; }"
                "QPushButton:hover { background-color: #7f1d1d; }"
            )
        else:
            border_color = accent if highlighted else "#d1d5db"
            border_width = "2px" if highlighted else "1px"
            hl_bg = (
                f"rgba({q_acc.red()}, {q_acc.green()}, {q_acc.blue()}, 0.06)"
                if q_acc.isValid()
                else "rgba(124, 58, 237, 0.05)"
            )
            bg_color = hl_bg if highlighted else (
                "rgba(148, 163, 184, 0.08)" if resolved else "transparent"
            )
            quote_style = (
                "QPushButton { background-color: #fef3c7; color: #78350f; border: none; "
                "border-radius: 4px; padding: 4px 7px; font-style: italic; font-size: 11px; "
                "text-align: left; }"
                "QPushButton:hover { background-color: #fde68a; }"
            )
            author_style = "font-weight: 700; font-size: 12px;"
            date_style = "color: #6b7280; font-size: 10px;"
            resolved_style = (
                "background-color: #dcfce7; color: #166534; border-radius: 8px; "
                "padding: 1px 6px; font-size: 10px; font-weight: 700;"
            )
            body_style = ""
            act_style = (
                "QPushButton { padding: 2px 8px; font-size: 11px; border-radius: 4px; "
                "border: 1px solid #d1d5db; }"
            )
            del_style = (
                "QPushButton { padding: 2px 8px; font-size: 11px; border-radius: 4px; "
                "border: 1px solid #fca5a5; color: #b91c1c; }"
            )

        card.setStyleSheet(
            f"QFrame#commentCard {{ border: {border_width} solid {border_color}; "
            f"border-radius: 6px; background-color: {bg_color}; }}"
        )

        card_layout = QVBoxLayout(card)
        card_layout.setContentsMargins(8, 8, 8, 8)
        card_layout.setSpacing(6)

        # Quote badge button (clickable -> jumpToComment)
        raw_quote = str(thread.get("quote") or "").strip()
        if raw_quote:
            quote_text = f'"{raw_quote[:84]}..."' if len(raw_quote) > 84 else f'"{raw_quote}"'
        else:
            quote_text = "(Unanchored comment)"

        quote_btn = QPushButton(quote_text.replace("&", "&&"), card)
        quote_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        quote_btn.setToolTip("Jump to commented text")
        quote_btn.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Preferred)
        quote_btn.setStyleSheet(quote_style)
        quote_btn.clicked.connect(lambda _checked=False, c=cid: self.jumpToComment.emit(c))
        card_layout.addWidget(quote_btn)

        # Header metadata row: Author, date, Resolved pill
        meta_row = QHBoxLayout()
        meta_row.setContentsMargins(0, 0, 0, 0)
        meta_row.setSpacing(6)

        author_lbl = QLabel(str(thread.get("author") or "Reviewer"), card)
        author_lbl.setStyleSheet(author_style)
        meta_row.addWidget(author_lbl)
        meta_row.addStretch(1)

        short_dt = _format_short_date(str(thread.get("date") or ""))
        if short_dt:
            date_lbl = QLabel(short_dt, card)
            date_lbl.setStyleSheet(date_style)
            meta_row.addWidget(date_lbl)

        if resolved:
            resolved_pill = QLabel("Resolved", card)
            resolved_pill.setStyleSheet(resolved_style)
            meta_row.addWidget(resolved_pill)

        card_layout.addLayout(meta_row)

        # Root comment body
        body_lbl = QLabel(str(thread.get("text") or ""), card)
        body_lbl.setWordWrap(True)
        body_lbl.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        if body_style:
            body_lbl.setStyleSheet(body_style)
        card_layout.addWidget(body_lbl)

        # Indented replies
        replies = thread.get("replies") or []
        if replies:
            replies_wrap = QWidget(card)
            replies_layout = QVBoxLayout(replies_wrap)
            replies_layout.setContentsMargins(8, 2, 0, 2)
            replies_layout.setSpacing(4)
            for reply in replies:
                if isinstance(reply, dict):
                    replies_layout.addWidget(
                        self._create_reply_widget(replies_wrap, cid, reply)
                    )
            card_layout.addWidget(replies_wrap)

        # Inline reply row (expandable)
        reply_row_widget = QWidget(card)
        reply_row_layout = QHBoxLayout(reply_row_widget)
        reply_row_layout.setContentsMargins(0, 2, 0, 0)
        reply_row_layout.setSpacing(4)

        reply_input = QLineEdit(reply_row_widget)
        reply_input.setPlaceholderText("Write a reply...")
        post_btn = QPushButton("Post", reply_row_widget)
        post_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        post_btn.setStyleSheet(act_style)
        if self._is_dark:
            reply_input.setStyleSheet(
                "QLineEdit { background-color: #0f172a; color: #e2e8f0; "
                "border: 1px solid #475569; border-radius: 4px; padding: 3px 6px; }"
            )

        def _submit_reply() -> None:
            txt = reply_input.text().strip()
            if not txt:
                return
            reply_input.clear()
            self._reply_open_cid = None
            reply_row_widget.hide()
            self.replySubmitted.emit(cid, txt)

        reply_input.returnPressed.connect(_submit_reply)
        post_btn.clicked.connect(_submit_reply)
        reply_row_layout.addWidget(reply_input, 1)
        reply_row_layout.addWidget(post_btn)
        reply_row_widget.setVisible(self._reply_open_cid == cid)

        # Action bar
        act_row = QHBoxLayout()
        act_row.setContentsMargins(0, 2, 0, 0)
        act_row.setSpacing(6)

        reply_btn = QPushButton("Reply", card)
        resolve_btn = QPushButton("Reopen" if resolved else "Resolve", card)
        delete_btn = QPushButton("Delete", card)
        for btn in (reply_btn, resolve_btn, delete_btn):
            btn.setCursor(Qt.CursorShape.PointingHandCursor)
            btn.setStyleSheet(act_style)
        delete_btn.setStyleSheet(del_style)

        def _toggle_reply() -> None:
            show = not reply_row_widget.isVisible()
            self._reply_open_cid = cid if show else None
            reply_row_widget.setVisible(show)
            if show:
                reply_input.setFocus()

        reply_btn.clicked.connect(_toggle_reply)
        resolve_btn.clicked.connect(lambda _checked=False, c=cid: self.resolveToggled.emit(c))
        delete_btn.clicked.connect(
            lambda _checked=False, c=cid: self.deleteThreadRequested.emit(c)
        )

        act_row.addWidget(reply_btn)
        act_row.addWidget(resolve_btn)
        act_row.addWidget(delete_btn)
        act_row.addStretch(1)
        card_layout.addLayout(act_row)
        card_layout.addWidget(reply_row_widget)

        if cid:
            self._comment_cards[cid] = card
        return card

    def _create_reply_widget(
        self, parent: QWidget, cid: str, reply: dict
    ) -> QFrame:
        rid = str(reply.get("id") or "")
        frame = QFrame(parent)
        accent = self._accent or ("#8b5cf6" if self._is_dark else "#7c3aed")
        frame.setStyleSheet(
            f"QFrame {{ border-left: 2px solid {accent}; padding-left: 6px; background: transparent; }}"
        )
        vbox = QVBoxLayout(frame)
        vbox.setContentsMargins(6, 2, 2, 2)
        vbox.setSpacing(2)

        hdr = QHBoxLayout()
        hdr.setContentsMargins(0, 0, 0, 0)
        hdr.setSpacing(4)

        author_lbl = QLabel(str(reply.get("author") or "Reviewer"), frame)
        if self._is_dark:
            author_lbl.setStyleSheet("color: #f1f5f9; font-weight: 700; font-size: 11px; border: none;")
        else:
            author_lbl.setStyleSheet("font-weight: 700; font-size: 11px; border: none;")
        hdr.addWidget(author_lbl)
        hdr.addStretch(1)

        r_dt = _format_short_date(str(reply.get("date") or ""))
        if r_dt:
            dt_lbl = QLabel(r_dt, frame)
            dt_color = "#94a3b8" if self._is_dark else "#6b7280"
            dt_lbl.setStyleSheet(f"color: {dt_color}; font-size: 10px; border: none;")
            hdr.addWidget(dt_lbl)

        del_btn = QPushButton("×", frame)
        del_btn.setFixedSize(20, 20)
        del_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        del_btn.setToolTip("Delete reply")
        if self._is_dark:
            del_btn.setStyleSheet(
                "QPushButton { border: none; padding: 0px; color: #94a3b8; font-weight: 700; font-size: 12px; background: transparent; }"
                "QPushButton:hover { color: #f87171; }"
            )
        else:
            del_btn.setStyleSheet(
                "QPushButton { border: none; padding: 0px; color: #6b7280; font-weight: 700; font-size: 12px; background: transparent; }"
                "QPushButton:hover { color: #b91c1c; }"
            )
        del_btn.clicked.connect(
            lambda _checked=False, c=cid, r=rid: self.deleteReplyRequested.emit(c, r)
        )
        hdr.addWidget(del_btn)
        vbox.addLayout(hdr)

        text_lbl = QLabel(str(reply.get("text") or ""), frame)
        text_lbl.setWordWrap(True)
        text_lbl.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        if self._is_dark:
            text_lbl.setStyleSheet("color: #e2e8f0; font-size: 11px; border: none;")
        else:
            text_lbl.setStyleSheet("font-size: 11px; border: none;")
        vbox.addWidget(text_lbl)

        return frame

    def _ensure_comment_card_visible(self, card: QFrame) -> None:
        try:
            self.comments_scroll.ensureWidgetVisible(card, 12, 16)
        except RuntimeError:
            pass

    # ------------------------------------------------------------------
    # Internal Rendering — Track Changes
    # ------------------------------------------------------------------

    def _refresh_track_changes_ui(self) -> None:
        valid = [c for c in self._track_changes if isinstance(c, dict)]
        count = len(valid)
        self.tabs.setTabText(1, f"Track Changes ({count})")
        self.accept_all_btn.setEnabled(count > 0)
        self.reject_all_btn.setEnabled(count > 0)

        self._changes_container.setUpdatesEnabled(False)
        try:
            self._change_card_entries.clear()
            _clear_layout(self._changes_layout)
            if not valid:
                empty_lbl = QLabel(
                    "No tracked changes in this document.\n"
                    "Enable 'Suggesting Mode' or run AI Rewrite to record suggestions.",
                    self._changes_container,
                )
                empty_lbl.setWordWrap(True)
                empty_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
                empty_color = "#94a3b8" if self._is_dark else "#6b7280"
                empty_lbl.setStyleSheet(f"color: {empty_color}; padding: 24px 12px;")
                self._changes_layout.addWidget(empty_lbl)
                self._changes_layout.addStretch(1)
            else:
                for change in valid:
                    card = self._create_change_card(change)
                    self._changes_layout.addWidget(card)
                    self._change_card_entries.append(
                        {
                            "key": self._track_change_key(change),
                            "card": card,
                            "snippet_lbl": card._snippet_lbl,
                            "snippet_text": card._snippet_lbl.text(),
                            "dt_lbl": card._dt_lbl,
                            "dt_text": card._dt_lbl.text(),
                        }
                    )
                self._changes_layout.addStretch(1)
            self._rendered_changes_sig = self._track_changes_signature(valid)
            self._changes_ui_dirty = False
        finally:
            self._changes_container.setUpdatesEnabled(True)

    def _create_change_card(self, change: dict) -> QFrame:
        cid = str(change.get("changeId") or change.get("id") or "")
        kind = str(change.get("kind") or "insertion").lower()
        is_del = kind == "deletion"

        card = QFrame(self._changes_container)
        card.setObjectName("trackChangeCard")
        layout = QVBoxLayout(card)
        layout.setContentsMargins(8, 8, 8, 8)
        layout.setSpacing(6)

        hdr = QHBoxLayout()
        hdr.setContentsMargins(0, 0, 0, 0)
        hdr.setSpacing(6)

        badge = QLabel("DELETED" if is_del else "INSERTED", card)
        badge.setObjectName("tcBadgeDel" if is_del else "tcBadgeIns")
        hdr.addWidget(badge)

        author_lbl = QLabel(str(change.get("author") or "Reviewer"), card)
        author_lbl.setObjectName("tcAuthor")
        hdr.addWidget(author_lbl)
        hdr.addStretch(1)

        dt = _format_short_date(str(change.get("date") or ""))
        dt_lbl = QLabel(dt, card)
        dt_lbl.setObjectName("tcDate")
        dt_lbl.setVisible(bool(dt))
        hdr.addWidget(dt_lbl)

        layout.addLayout(hdr)

        snippet = self._format_tc_snippet(change.get("text"))
        snippet_lbl = QLabel(snippet, card)
        snippet_lbl.setObjectName("tcSnippetDel" if is_del else "tcSnippetIns")
        snippet_lbl.setWordWrap(True)
        snippet_lbl.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        layout.addWidget(snippet_lbl)

        act_row = QHBoxLayout()
        act_row.setContentsMargins(0, 2, 0, 0)
        act_row.setSpacing(6)

        jump_btn = QPushButton("Jump", card)
        jump_btn.setObjectName("tcJumpBtn")
        accept_btn = QPushButton("Accept", card)
        accept_btn.setObjectName("tcAcceptBtn")
        reject_btn = QPushButton("Reject", card)
        reject_btn.setObjectName("tcRejectBtn")

        jump_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        accept_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        reject_btn.setCursor(Qt.CursorShape.PointingHandCursor)

        jump_btn.clicked.connect(lambda _checked=False, c=cid: self.jumpToChange.emit(c))
        accept_btn.clicked.connect(
            lambda _checked=False, c=cid: self.acceptChangeRequested.emit(c)
        )
        reject_btn.clicked.connect(
            lambda _checked=False, c=cid: self.rejectChangeRequested.emit(c)
        )

        act_row.addWidget(jump_btn)
        act_row.addWidget(accept_btn)
        act_row.addWidget(reject_btn)
        act_row.addStretch(1)
        layout.addLayout(act_row)

        card._snippet_lbl = snippet_lbl
        card._dt_lbl = dt_lbl
        return card
