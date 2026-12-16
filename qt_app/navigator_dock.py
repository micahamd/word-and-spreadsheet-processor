"""Document Navigator dock widget: heading outline filter and document/page summary."""

from __future__ import annotations

from typing import Any, Dict, List, Optional

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QDockWidget,
    QFrame,
    QGridLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QVBoxLayout,
    QWidget,
)


_INDEX_ROLE = int(Qt.ItemDataRole.UserRole)
_TEXT_ROLE = int(Qt.ItemDataRole.UserRole) + 1


class NavigatorDock(QDockWidget):
    """Left-hand Document Navigator with filtered heading outline and summary stats."""

    headingClicked = Signal(int)

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__("Navigator", parent)
        self.setObjectName("NavigatorDock")
        self.setAllowedAreas(Qt.DockWidgetArea.LeftDockWidgetArea | Qt.DockWidgetArea.RightDockWidgetArea)
        self.setMinimumWidth(220)

        self._outline: List[Dict[str, Any]] = []
        self._outline_dirty: bool = False
        self._page_setup: Dict[str, Any] = {
            "page_size": "Letter",
            "orientation": "portrait",
            "margin": "Normal",
        }

        container = QWidget(self)
        layout = QVBoxLayout(container)
        layout.setContentsMargins(8, 8, 8, 8)
        layout.setSpacing(6)

        hdr = QLabel("Headings", container)
        hdr_font = hdr.font()
        hdr_font.setBold(True)
        hdr.setFont(hdr_font)
        layout.addWidget(hdr)

        self._filter_edit = QLineEdit(container)
        self._filter_edit.setPlaceholderText("Filter headings...")
        self._filter_edit.setClearButtonEnabled(True)
        self._filter_edit.textChanged.connect(self._apply_filter)
        layout.addWidget(self._filter_edit)

        self._list = QListWidget(container)
        self._list.setAlternatingRowColors(False)
        self._list.setWordWrap(True)
        self._list.itemClicked.connect(self._on_item_activated)
        layout.addWidget(self._list, 1)

        # Document & Page Setup Summary Card
        summary = QFrame(container)
        summary.setFrameShape(QFrame.Shape.StyledPanel)
        sum_lay = QVBoxLayout(summary)
        sum_lay.setContentsMargins(8, 8, 8, 8)
        sum_lay.setSpacing(4)

        sum_title = QLabel("Document Summary", summary)
        st_font = sum_title.font()
        st_font.setBold(True)
        sum_title.setFont(st_font)
        sum_lay.addWidget(sum_title)

        grid = QGridLayout()
        grid.setContentsMargins(0, 2, 0, 0)
        grid.setHorizontalSpacing(10)
        grid.setVerticalSpacing(2)

        self._words_val = QLabel("0", summary)
        self._chars_val = QLabel("0", summary)
        self._paras_val = QLabel("0", summary)
        self._pages_val = QLabel("1", summary)
        self._setup_val = QLabel("Letter · Portrait · Normal", summary)
        self._setup_val.setWordWrap(True)

        metrics = (
            ("Words:", self._words_val),
            ("Characters:", self._chars_val),
            ("Paragraphs:", self._paras_val),
            ("Pages:", self._pages_val),
            ("Page Setup:", self._setup_val),
        )
        for row_idx, (label_txt, val_lbl) in enumerate(metrics):
            key_lbl = QLabel(label_txt, summary)
            key_lbl.setStyleSheet("font-weight: 600;")
            val_lbl.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            grid.addWidget(key_lbl, row_idx, 0)
            grid.addWidget(val_lbl, row_idx, 1)

        sum_lay.addLayout(grid)
        layout.addWidget(summary)

        self.setWidget(container)
        self._render_outline()

    def showEvent(self, event) -> None:
        super().showEvent(event)
        if self._outline_dirty:
            self._render_outline()
            self._outline_dirty = False

    def _on_item_activated(self, item: QListWidgetItem) -> None:
        raw_idx = item.data(_INDEX_ROLE)
        if raw_idx is None:
            return
        try:
            self.headingClicked.emit(int(raw_idx))
        except (TypeError, ValueError):
            pass

    def _render_outline(self) -> None:
        self._list.clear()
        if not self._outline:
            empty_item = QListWidgetItem("No headings in document")
            empty_item.setFlags(Qt.ItemFlag.NoItemFlags)
            self._list.addItem(empty_item)
            return

        for idx, entry in enumerate(self._outline):
            if not isinstance(entry, dict):
                continue
            try:
                heading_index = int(entry.get("index", idx))
            except (TypeError, ValueError):
                heading_index = idx
            try:
                level = max(1, min(6, int(entry.get("level", 1))))
            except (TypeError, ValueError):
                level = 1
            text = str(entry.get("text") or f"(Heading {level})").strip()

            indent = "   " * (level - 1)
            display = f"{indent}H{level}  {text}"
            item = QListWidgetItem(display)
            item.setData(_INDEX_ROLE, heading_index)
            item.setData(_TEXT_ROLE, text)
            item.setToolTip(f"Heading {level}: {text}")

            font = QFont(self._list.font())
            if level == 1:
                font.setBold(True)
            elif level == 2:
                font.setWeight(QFont.Weight.DemiBold)
            item.setFont(font)
            self._list.addItem(item)

        self._apply_filter(self._filter_edit.text())

    def _apply_filter(self, query: str) -> None:
        needle = (query or "").strip().lower()
        for row in range(self._list.count()):
            item = self._list.item(row)
            if item is None:
                continue
            if item.data(_INDEX_ROLE) is None:
                item.setHidden(False)
                continue
            raw_text = str(item.data(_TEXT_ROLE) or item.text()).lower()
            item.setHidden(bool(needle) and needle not in raw_text)

    def update_outline(self, outline_list: List[Dict[str, Any]]) -> None:
        """Populate the outline list from editorAPI extractOutline() payloads."""
        new_outline = list(outline_list) if isinstance(outline_list, list) else []
        if new_outline == self._outline and not self._outline_dirty:
            return
        self._outline = new_outline
        if not self.isVisible():
            self._outline_dirty = True
            return
        self._render_outline()
        self._outline_dirty = False

    def update_stats(self, stats: Dict[str, Any]) -> None:
        """Update document statistics and optional page setup summary."""
        if not isinstance(stats, dict):
            return
        words = int(stats.get("words") or 0)
        chars = int(stats.get("chars") or 0)
        chars_no_sp = stats.get("charsNoSpaces")
        paragraphs = int(stats.get("paragraphs") or 0)
        pages = max(1, int(stats.get("pages") or 1))

        words_txt = f"{words:,}"
        if self._words_val.text() != words_txt:
            self._words_val.setText(words_txt)
        chars_txt = f"{chars:,} ({int(chars_no_sp):,} no sp)" if chars_no_sp is not None else f"{chars:,}"
        if self._chars_val.text() != chars_txt:
            self._chars_val.setText(chars_txt)
        paras_txt = f"{paragraphs:,}"
        if self._paras_val.text() != paras_txt:
            self._paras_val.setText(paras_txt)
        pages_txt = f"{pages:,}"
        if self._pages_val.text() != pages_txt:
            self._pages_val.setText(pages_txt)

        if any(k in stats for k in ("page_size", "orientation", "page_orientation", "margin", "page_margin")):
            self.update_page_setup(stats)

    def update_page_setup(self, setup: Dict[str, Any]) -> None:
        """Update the Page Setup line inside the summary card."""
        if not isinstance(setup, dict):
            return
        merged = dict(self._page_setup)
        if setup.get("page_size"):
            merged["page_size"] = str(setup["page_size"])
        ori = setup.get("orientation") or setup.get("page_orientation")
        if ori:
            merged["orientation"] = "Landscape" if str(ori).lower() == "landscape" else "Portrait"
        else:
            merged["orientation"] = "Landscape" if str(merged.get("orientation", "")).lower() == "landscape" else "Portrait"
        margin = setup.get("margin") or setup.get("page_margin")
        if margin:
            merged["margin"] = str(margin)
        self._page_setup = merged
        self._setup_val.setText(f"{merged['page_size']} · {merged['orientation']} · {merged['margin']}")
