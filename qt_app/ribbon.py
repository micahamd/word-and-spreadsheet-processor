"""Microsoft Word-style tabbed Ribbon toolbar for the PySide6 + TipTap shell."""

from __future__ import annotations

from typing import Any, Dict, List, Optional, Tuple

from PySide6.QtCore import QSize, Qt, Signal
from PySide6.QtGui import QAction, QActionGroup, QColor, QIcon
from PySide6.QtWidgets import (
    QButtonGroup,
    QColorDialog,
    QComboBox,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLayout,
    QMenu,
    QSizePolicy,
    QScrollArea,
    QStackedWidget,
    QTabWidget,
    QToolButton,
    QVBoxLayout,
    QWidget,
    QWidgetAction,
)

try:
    from qt_app.theme import THEME_PALETTES
except ImportError:
    from .theme import THEME_PALETTES

try:
    from qt_app.ribbon_icons import get_ribbon_icon, make_color_bar_icon
except ImportError:
    from .ribbon_icons import get_ribbon_icon, make_color_bar_icon


_COMMON_WORD_FONTS = [
    "Calibri",
    "Segoe UI",
    "Arial",
    "Times New Roman",
    "Georgia",
    "Cambria",
    "Garamond",
    "Verdana",
    "Trebuchet MS",
    "Consolas",
    "Courier New",
]

_FONT_SIZES = ["8", "9", "10", "11", "12", "14", "16", "18", "20", "24", "28", "36", "48"]
_LINE_SPACINGS = ["1.0", "1.15", "1.5", "2.0"]
_ZOOM_LEVELS = ["50%", "75%", "90%", "100%", "110%", "125%", "150%", "175%", "200%"]

_HIGHLIGHT_SWATCHES = [
    ("Yellow", "#fef08a"),
    ("Lime", "#bbf7d0"),
    ("Cyan", "#a5f3fc"),
    ("Pink", "#fbcfe8"),
    ("Lavender", "#ddd6fe"),
    ("Peach", "#fed7aa"),
]

_TABLE_STYLES = (
    ("Modern Styled", "modern"),
    ("APA (Academic)", "apa"),
    ("Standard Word Grid", "word-grid"),
    ("Banded / Striped", "striped"),
    ("Theme Accent Header", "accent-header"),
)


_QA_READ_TOOLTIP = (
    "Read Selection Aloud — click to read selected text, or click arrow for Document / AI Reply / Properties"
)


class _TableGridPicker(QWidget):
    """Interactive 8x8 grid selector embedded inside a QMenu for Insert Table."""

    tableSelected = Signal(int, int)

    def __init__(self, max_rows: int = 8, max_cols: int = 8, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self._max_rows = max_rows
        self._max_cols = max_cols
        self._hover_r = 3
        self._hover_c = 3
        self._accent = "#5b21b6"
        self._accent_border = "#4c1d95"

        layout = QVBoxLayout(self)
        layout.setContentsMargins(8, 8, 8, 8)
        layout.setSpacing(6)

        self._label = QLabel("3 x 3 Table", self)
        self._label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(self._label)

        grid_host = QWidget(self)
        grid = QGridLayout(grid_host)
        grid.setContentsMargins(0, 0, 0, 0)
        grid.setSpacing(2)

        self._cells: list[list[QToolButton]] = []
        for r in range(1, max_rows + 1):
            row_btns: list[QToolButton] = []
            for c in range(1, max_cols + 1):
                btn = QToolButton(grid_host)
                btn.setFixedSize(18, 18)
                btn.setMouseTracking(True)
                btn.setToolTip(f"{r} x {c} Table")
                btn.installEventFilter(self)
                btn.setProperty("grid_rc", (r, c))
                btn.clicked.connect(lambda _chk=False, rr=r, cc=c: self._pick(rr, cc))
                grid.addWidget(btn, r - 1, c - 1)
                row_btns.append(btn)
            self._cells.append(row_btns)

        layout.addWidget(grid_host)
        self._refresh_highlight(3, 3)

    def eventFilter(self, watched: Any, event: Any) -> bool:
        if event.type() == event.Type.Enter and isinstance(watched, QToolButton):
            rc = watched.property("grid_rc")
            if rc:
                self._refresh_highlight(rc[0], rc[1])
        return super().eventFilter(watched, event)

    def set_accent(self, accent_hex: str) -> None:
        """Update grid picker highlight accent color to match the active theme."""
        cleaned = (accent_hex or "").strip()
        if not cleaned:
            return
        col = QColor(cleaned)
        if not col.isValid():
            return
        self._accent = col.name()
        self._accent_border = col.darker(125).name()
        self._refresh_highlight(self._hover_r, self._hover_c)

    def _refresh_highlight(self, rows: int, cols: int) -> None:
        self._hover_r = rows
        self._hover_c = cols
        self._label.setText(f"{rows} x {cols} Table")
        for r_idx, row_btns in enumerate(self._cells, start=1):
            for c_idx, btn in enumerate(row_btns, start=1):
                active = r_idx <= rows and c_idx <= cols
                if active:
                    btn.setStyleSheet(
                        f"QToolButton {{ background-color: {self._accent}; "
                        f"border: 1px solid {self._accent_border}; border-radius: 2px; }}"
                    )
                else:
                    btn.setStyleSheet(
                        "QToolButton { background-color: rgba(148, 163, 184, 0.18); "
                        "border: 1px solid rgba(148, 163, 184, 0.45); border-radius: 2px; }"
                    )

    def _pick(self, rows: int, cols: int) -> None:
        self.tableSelected.emit(rows, cols)


class _RibbonGroup(QWidget):
    """Labeled vertical group box inside a Ribbon tab with bottom caption and right divider."""

    def __init__(
        self,
        title: str,
        parent: Optional[QWidget] = None,
        show_divider: bool = True,
        horizontal: bool = False,
    ):
        super().__init__(parent)
        outer = QHBoxLayout(self)
        outer.setContentsMargins(1, 1, 1, 1)
        outer.setSpacing(2)

        col = QVBoxLayout()
        col.setContentsMargins(2, 2, 2, 1)
        col.setSpacing(2)

        self.body = QWidget(self)
        self.body_layout: QLayout
        if horizontal:
            hlay = QHBoxLayout(self.body)
            hlay.setContentsMargins(0, 0, 0, 0)
            hlay.setSpacing(5)
            hlay.setAlignment(Qt.AlignmentFlag.AlignVCenter)
            self.body_layout = hlay
        else:
            vlay = QVBoxLayout(self.body)
            vlay.setContentsMargins(0, 0, 0, 0)
            vlay.setSpacing(3)
            self.body_layout = vlay
        col.addWidget(self.body, 1)

        caption = QLabel(title, self)
        caption.setObjectName("RibbonGroupCaption")
        caption.setAlignment(Qt.AlignmentFlag.AlignCenter)
        col.addWidget(caption)

        outer.addLayout(col)

        if show_divider:
            div = QFrame(self)
            div.setObjectName("RibbonGroupDivider")
            div.setFrameShape(QFrame.Shape.VLine)
            div.setFrameShadow(QFrame.Shadow.Plain)
            div.setFixedWidth(1)
            outer.addWidget(div)


class WordRibbon(QWidget):
    """Microsoft Word-style consolidated Ribbon with Quick Access bar, vector icons, and live state sync."""

    commandTriggered = Signal(str, object)
    actionTriggered = Signal(str, object)

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setObjectName("RibbonHost")
        self._collapsed = False
        self._mode = "word"
        self._is_dark = False
        self._theme_accent = THEME_PALETTES["Royal Purple"]["accent"]
        self._theme_fg = THEME_PALETTES["Royal Purple"]["visual_fg"]
        self._current_font_color = "#dc2626"
        self._current_highlight_color = "#fef08a"
        self._current_sheet_text_color = "#0f172a"
        self._current_sheet_fill_color = "#fef08a"
        self._expanded_tab_height = 156
        self._last_table_style: Optional[str] = None
        self._last_view_mode: Optional[str] = None
        self._icon_bindings: List[Tuple[QToolButton, str, int]] = []

        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        self._quick_bar = self._build_quick_access_bar()
        self._quick_labels = (
            self._qa_export_btn,
            self._qa_ai_btn,
            self._qa_read_btn,
            self._qa_stt_btn,
            self._qa_theme_btn,
        )
        self._quick_bar.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed)
        self._quick_bar.setMinimumWidth(540)
        root.addWidget(self._quick_bar)

        self._tab_stack = QStackedWidget(self)
        self._tab_stack.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)

        self.tabs = QTabWidget(self)
        self.tabs.setDocumentMode(True)
        self.tabs.setUsesScrollButtons(True)
        self.tabs.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self.tabs.tabBarClicked.connect(self._on_tab_bar_clicked)

        # Right-side collapse toggle button in tab corner
        self._collapse_btn = self._make_collapse_corner_btn(self.tabs)
        self.tabs.setCornerWidget(self._collapse_btn, Qt.Corner.TopRightCorner)

        self._build_home_tab()
        self._build_insert_tab()
        self._build_layout_view_tab()
        self._build_review_ai_tab()
        self._tab_stack.addWidget(self.tabs)

        self.sheet_tabs = QTabWidget(self)
        self.sheet_tabs.setDocumentMode(True)
        self.sheet_tabs.setUsesScrollButtons(True)
        self.sheet_tabs.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self.sheet_tabs.tabBarClicked.connect(self._on_tab_bar_clicked)

        self._sheet_collapse_btn = self._make_collapse_corner_btn(self.sheet_tabs)
        self.sheet_tabs.setCornerWidget(self._sheet_collapse_btn, Qt.Corner.TopRightCorner)

        self._build_sheet_home_tab()
        self._build_sheet_data_formulas_tab()
        self._build_sheet_ai_review_tab()
        self._tab_stack.addWidget(self.sheet_tabs)
        self._tab_stack.setCurrentIndex(0)

        self._refresh_icons()
        self.tabs.setFixedHeight(self._expanded_tab_height)
        self.sheet_tabs.setFixedHeight(self._expanded_tab_height)
        self._tab_stack.setFixedHeight(self._expanded_tab_height)
        root.addWidget(self._tab_stack)

    # ------------------------------------------------------------------ Helpers

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        style = (Qt.ToolButtonStyle.ToolButtonIconOnly if event.size().width() < 980
                 else Qt.ToolButtonStyle.ToolButtonTextBesideIcon)
        for button in self._quick_labels:
            if button.toolButtonStyle() != style:
                button.setToolButtonStyle(style)

    def _register_icon(self, btn: QToolButton, icon_name: str, size: int = 16) -> None:
        self._icon_bindings.append((btn, icon_name, int(size)))
        btn.setIcon(
            get_ribbon_icon(
                icon_name,
                size=size,
                fg=self._theme_fg,
                accent=self._theme_accent,
                is_dark=self._is_dark,
            )
        )

    def _refresh_icons(self) -> None:
        for btn, icon_name, size in self._icon_bindings:
            btn.setIcon(
                get_ribbon_icon(
                    icon_name,
                    size=size,
                    fg=self._theme_fg,
                    accent=self._theme_accent,
                    is_dark=self._is_dark,
                )
            )
        collapse_name = "collapse_down" if self._collapsed else "collapse_up"
        collapse_icon = get_ribbon_icon(
            collapse_name,
            size=14,
            fg=self._theme_fg,
            accent=self._theme_accent,
            is_dark=self._is_dark,
        )
        self._collapse_btn.setIcon(collapse_icon)
        if hasattr(self, "_sheet_collapse_btn"):
            self._sheet_collapse_btn.setIcon(collapse_icon)
        if hasattr(self, "_color_btn"):
            self._color_btn.setIcon(
                make_color_bar_icon(self._current_font_color, fg=self._theme_fg, size=14, mode="swatch")
            )
        if hasattr(self, "_highlight_btn"):
            self._highlight_btn.setIcon(
                make_color_bar_icon(self._current_highlight_color, fg=self._theme_fg, size=14, mode="highlight")
            )
        if hasattr(self, "_sheet_text_color_btn"):
            self._sheet_text_color_btn.setIcon(
                make_color_bar_icon(self._current_sheet_text_color, fg=self._theme_fg, size=14, mode="swatch")
            )
        if hasattr(self, "_sheet_fill_color_btn"):
            self._sheet_fill_color_btn.setIcon(
                make_color_bar_icon(self._current_sheet_fill_color, fg=self._theme_fg, size=14, mode="highlight")
            )

    def _make_collapse_corner_btn(self, parent_tabs: QTabWidget) -> QToolButton:
        btn = QToolButton(parent_tabs)
        btn.setText("Collapse Ribbon")
        btn.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonIconOnly)
        btn.setIconSize(QSize(14, 14))
        btn.setFixedSize(26, 22)
        btn.setProperty("ribbonSize", "icon")
        btn.setToolTip("Collapse / Expand Ribbon")
        btn.setCheckable(True)
        btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        btn.clicked.connect(self.toggle_collapsed)
        return btn

    def _apply_tooltip(self, btn: QToolButton, tooltip: str, shortcut: str = "") -> None:
        if tooltip:
            btn.setAccessibleName(tooltip)
            if shortcut and f"({shortcut})" not in tooltip:
                btn.setToolTip(f"{tooltip} ({shortcut})")
            else:
                btn.setToolTip(tooltip)

    def _make_btn(
        self,
        text: str,
        tooltip: str = "",
        checkable: bool = False,
        bold: bool = False,
        italic: bool = False,
        underline: bool = False,
        strike: bool = False,
        shortcut: str = "",
        min_width: int = 0,
    ) -> QToolButton:
        btn = QToolButton(self)
        btn.setText(text)
        btn.setCheckable(checkable)
        btn.setAutoRaise(False)
        btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        btn.setMinimumHeight(24)
        self._apply_tooltip(btn, tooltip, shortcut)
        if min_width > 0:
            btn.setMinimumWidth(min_width)
        font = btn.font()
        font.setBold(bold)
        font.setItalic(italic)
        font.setUnderline(underline)
        font.setStrikeOut(strike)
        btn.setFont(font)
        return btn

    def _make_large_btn(
        self,
        text: str,
        icon_name: str,
        tooltip: str = "",
        checkable: bool = False,
        shortcut: str = "",
        popup_mode: Optional[QToolButton.ToolButtonPopupMode] = None,
    ) -> QToolButton:
        btn = QToolButton(self)
        btn.setText(text)
        btn.setCheckable(checkable)
        btn.setAutoRaise(False)
        btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        btn.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextUnderIcon)
        btn.setIconSize(QSize(24, 24))
        btn.setFixedHeight(64)
        btn.setMinimumWidth(52)
        btn.setProperty("ribbonSize", "large")
        if popup_mode is not None:
            btn.setPopupMode(popup_mode)
        self._apply_tooltip(btn, tooltip, shortcut)
        self._register_icon(btn, icon_name, size=24)
        return btn

    def _make_compact_btn(
        self,
        text: str,
        icon_name: str = "",
        tooltip: str = "",
        checkable: bool = False,
        shortcut: str = "",
        popup_mode: Optional[QToolButton.ToolButtonPopupMode] = None,
    ) -> QToolButton:
        btn = QToolButton(self)
        btn.setText(text)
        btn.setCheckable(checkable)
        btn.setAutoRaise(False)
        btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        btn.setFixedHeight(26)
        btn.setProperty("ribbonSize", "compact")
        if icon_name:
            btn.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon)
            btn.setIconSize(QSize(16, 16))
            self._register_icon(btn, icon_name, size=16)
        if popup_mode is not None:
            btn.setPopupMode(popup_mode)
        self._apply_tooltip(btn, tooltip, shortcut)
        return btn

    def _make_icon_btn(
        self,
        accessible_text: str,
        icon_name: str,
        tooltip: str = "",
        checkable: bool = False,
        shortcut: str = "",
        size: Tuple[int, int] = (28, 26),
    ) -> QToolButton:
        btn = QToolButton(self)
        btn.setText(accessible_text)
        btn.setCheckable(checkable)
        btn.setAutoRaise(False)
        btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        btn.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonIconOnly)
        btn.setIconSize(QSize(16, 16))
        btn.setFixedSize(size[0], size[1])
        btn.setProperty("ribbonSize", "icon")
        self._apply_tooltip(btn, tooltip, shortcut)
        self._register_icon(btn, icon_name, size=16)
        return btn

    def _wrap_tab_page(self, tab_parent: Optional[QWidget] = None) -> tuple[QWidget, QHBoxLayout]:
        page = QWidget(tab_parent if tab_parent is not None else self.tabs)
        layout = QHBoxLayout(page)
        layout.setContentsMargins(4, 3, 4, 3)
        layout.setSpacing(2)
        # Preserve each tab's scroll position and keep every action reachable at small widths.
        area = QScrollArea(page.parentWidget())
        area.setObjectName("RibbonScroll")
        area.setFrameShape(QFrame.Shape.NoFrame)
        area.setWidgetResizable(True)
        area.setWidget(page)
        area.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        area.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        return area, layout

    def _make_section_break_btn(self) -> QToolButton:
        btn = self._make_compact_btn(
            "Section Break ▾",
            "section_break",
            "Insert Next-Page Section Break — starts a new section with Portrait or Landscape orientation",
            popup_mode=QToolButton.ToolButtonPopupMode.InstantPopup,
        )
        menu = QMenu(btn)
        menu.setToolTipsVisible(True)
        menu.addAction(
            "Next Page (Portrait)",
            lambda: self.actionTriggered.emit("insert_section_break", "portrait"),
        )
        menu.addAction(
            "Next Page (Landscape)",
            lambda: self.actionTriggered.emit("insert_section_break", "landscape"),
        )
        btn.setMenu(menu)
        return btn

    def _make_two_row_stack(self, top_widget: QWidget | QLayout, bot_widget: QWidget | QLayout) -> QVBoxLayout:
        stack = QVBoxLayout()
        stack.setContentsMargins(0, 0, 0, 0)
        stack.setSpacing(4)
        if isinstance(top_widget, QLayout):
            stack.addLayout(top_widget)
        else:
            stack.addWidget(top_widget)
        if isinstance(bot_widget, QLayout):
            stack.addLayout(bot_widget)
        else:
            stack.addWidget(bot_widget)
        return stack

    # ------------------------------------------------------------------ Quick Access Bar

    def _build_quick_access_bar(self) -> QWidget:
        bar = QWidget(self)
        bar.setObjectName("QuickAccessBar")
        lay = QHBoxLayout(bar)
        lay.setContentsMargins(8, 3, 8, 3)
        lay.setSpacing(3)

        btn_new = self._make_icon_btn("New Doc", "new_doc", "New Document", shortcut="Ctrl+N")
        btn_new.clicked.connect(lambda: self.actionTriggered.emit("new_doc", None))
        lay.addWidget(btn_new)

        btn_sheet = self._make_icon_btn("New Sheet", "new_sheet", "New Spreadsheet Tab", shortcut="Ctrl+Shift+N")
        btn_sheet.clicked.connect(lambda: self.actionTriggered.emit("new_sheet", None))
        lay.addWidget(btn_sheet)

        btn_open = self._make_icon_btn("Open", "open_folder", "Open File", shortcut="Ctrl+O")
        btn_open.clicked.connect(lambda: self.actionTriggered.emit("open", None))
        lay.addWidget(btn_open)

        btn_save = self._make_icon_btn("Save", "save", "Save Document", shortcut="Ctrl+S")
        btn_save.clicked.connect(lambda: self.actionTriggered.emit("save", None))
        lay.addWidget(btn_save)
        self._qa_save_btn = btn_save

        btn_export = self._make_compact_btn(
            "Export ▾",
            "export_doc",
            "Save As DOCX/MD or Export PDF/HTML",
            popup_mode=QToolButton.ToolButtonPopupMode.InstantPopup,
        )
        export_menu = QMenu(btn_export)
        export_menu.setToolTipsVisible(True)
        btn_export.setMenu(export_menu)
        lay.addWidget(btn_export)
        self._qa_export_btn = btn_export
        self._export_menu = export_menu
        self._rebuild_export_menu()

        sep = QFrame(bar)
        sep.setObjectName("RibbonGroupDivider")
        sep.setFrameShape(QFrame.Shape.VLine)
        sep.setFixedWidth(1)
        lay.addWidget(sep)

        self._qa_undo_btn = self._make_icon_btn("Undo", "undo", "Undo", shortcut="Ctrl+Z")
        self._qa_undo_btn.clicked.connect(lambda: self.commandTriggered.emit("ribbonUndo", None))
        lay.addWidget(self._qa_undo_btn)

        self._qa_redo_btn = self._make_icon_btn("Redo", "redo", "Redo", shortcut="Ctrl+Y")
        self._qa_redo_btn.clicked.connect(lambda: self.commandTriggered.emit("ribbonRedo", None))
        lay.addWidget(self._qa_redo_btn)

        lay.addStretch(1)

        self._qa_ai_btn = self._make_compact_btn(
            "AI Chat", "ai_chat", "Toggle AI Assistant Sidebar", checkable=True
        )
        self._qa_ai_btn.clicked.connect(
            lambda checked: self.actionTriggered.emit("toggle_ai_dock", bool(checked))
        )
        lay.addWidget(self._qa_ai_btn)

        btn_qa_read = self._make_compact_btn(
            "Read",
            "read_aloud",
            _QA_READ_TOOLTIP,
            popup_mode=QToolButton.ToolButtonPopupMode.MenuButtonPopup,
        )
        btn_qa_read.clicked.connect(lambda: self.actionTriggered.emit("tts_read_selection", None))
        qa_read_menu = QMenu(btn_qa_read)
        qa_read_menu.setToolTipsVisible(True)
        qa_read_menu.addAction("Read Selection", lambda: self.actionTriggered.emit("tts_read_selection", None))
        qa_read_menu.addAction("Read Document", lambda: self.actionTriggered.emit("tts_read_doc", None))
        qa_read_menu.addAction("Read Last AI Reply", lambda: self.actionTriggered.emit("tts_read_ai", None))
        qa_read_menu.addSeparator()
        qa_read_menu.addAction("Dictation Properties...", lambda: self.actionTriggered.emit("tts_properties", None))
        btn_qa_read.setMenu(qa_read_menu)
        lay.addWidget(btn_qa_read)
        self._qa_read_btn = btn_qa_read

        btn_qa_stop = self._make_icon_btn("Stop", "stop", "Stop active voice dictation")
        btn_qa_stop.clicked.connect(lambda: self.actionTriggered.emit("tts_stop", None))
        lay.addWidget(btn_qa_stop)
        self._qa_stop_btn = btn_qa_stop

        btn_qa_stt = self._make_compact_btn(
            "Speak",
            "mic",
            "Speak-to-Text (Ctrl+Alt+S) — click to start/stop, arrow for options",
            checkable=True,
            popup_mode=QToolButton.ToolButtonPopupMode.MenuButtonPopup,
        )
        btn_qa_stt.clicked.connect(lambda: self.actionTriggered.emit("stt_toggle", None))
        qa_stt_menu = QMenu(btn_qa_stt)
        qa_stt_menu.setToolTipsVisible(True)
        qa_stt_menu.addAction(
            "Start / Stop Speak-to-Text (Ctrl+Alt+S)",
            lambda: self.actionTriggered.emit("stt_toggle", None),
        )
        qa_stt_menu.addAction(
            "Pause / Resume Speak-to-Text",
            lambda: self.actionTriggered.emit("stt_pause_resume", None),
        )
        qa_stt_menu.addSeparator()
        qa_stt_menu.addAction(
            "Speak-to-Text Properties...",
            lambda: self.actionTriggered.emit("stt_properties", None),
        )
        btn_qa_stt.setMenu(qa_stt_menu)
        lay.addWidget(btn_qa_stt)
        self._qa_stt_btn = btn_qa_stt

        self._qa_theme_btn = self._make_compact_btn(
            "Theme: Light",
            "theme_mode",
            "Toggle Light / Dark Theme — click to toggle mode, or click arrow for presets & customizer",
            popup_mode=QToolButton.ToolButtonPopupMode.MenuButtonPopup,
        )
        self._qa_theme_btn.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Fixed)
        self._qa_theme_btn.clicked.connect(lambda: self.actionTriggered.emit("toggle_theme", None))
        theme_menu = QMenu(self._qa_theme_btn)
        theme_menu.setToolTipsVisible(True)
        self._qa_theme_preset_actions: Dict[str, QAction] = {}
        for preset_name in THEME_PALETTES.keys():
            act = theme_menu.addAction(
                preset_name.replace("&", "&&"),
                lambda _chk=False, p=preset_name: self.actionTriggered.emit("apply_theme_preset", p),
            )
            act.setCheckable(True)
            self._qa_theme_preset_actions[preset_name] = act
        theme_menu.addSeparator()
        theme_menu.addAction("Customize Theme Colors...", lambda: self.actionTriggered.emit("customize_theme", None))
        self._qa_theme_btn.setMenu(theme_menu)
        lay.addWidget(self._qa_theme_btn)

        btn_find = self._make_icon_btn("Find", "find", "Find & Replace", shortcut="Ctrl+F")
        btn_find.clicked.connect(lambda: self.actionTriggered.emit("find_replace", None))
        lay.addWidget(btn_find)

        btn_cmds = self._make_icon_btn("Commands", "commands", "Open Command Palette", shortcut="Ctrl+K")
        btn_cmds.clicked.connect(lambda: self.actionTriggered.emit("open_command_palette", None))
        lay.addWidget(btn_cmds)

        return bar

    # ------------------------------------------------------------------ Tab 1: Home

    def _build_home_tab(self) -> None:
        page, lay = self._wrap_tab_page()

        # Group 1: History / Clipboard
        grp_hist = _RibbonGroup("History", page)
        row_h = QHBoxLayout()
        row_h.setSpacing(3)
        self._home_undo_btn = self._make_icon_btn("Undo", "undo", "Undo", shortcut="Ctrl+Z", size=(30, 26))
        self._home_undo_btn.clicked.connect(lambda: self.commandTriggered.emit("ribbonUndo", None))
        self._home_redo_btn = self._make_icon_btn("Redo", "redo", "Redo", shortcut="Ctrl+Y", size=(30, 26))
        self._home_redo_btn.clicked.connect(lambda: self.commandTriggered.emit("ribbonRedo", None))
        row_h.addWidget(self._home_undo_btn)
        row_h.addWidget(self._home_redo_btn)
        grp_hist.body_layout.addLayout(row_h)

        self._clear_fmt_btn = self._make_compact_btn(
            "Clear", "clear_format", "Clear all formatting on selection"
        )
        self._clear_fmt_btn.clicked.connect(lambda: self.commandTriggered.emit("clearFormatting", None))
        grp_hist.body_layout.addWidget(self._clear_fmt_btn)
        lay.addWidget(grp_hist)

        # Group 2: Font
        grp_font = _RibbonGroup("Font", page)
        font_top = QHBoxLayout()
        font_top.setSpacing(3)

        self._font_family_cb = QComboBox(page)
        self._font_family_cb.setEditable(True)
        self._font_family_cb.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
        self._font_family_cb.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        self._font_family_cb.setMinimumContentsLength(10)
        self._font_family_cb.addItems(_COMMON_WORD_FONTS)
        self._font_family_cb.setFixedHeight(26)
        self._font_family_cb.setFixedWidth(144)
        self._font_family_cb.setToolTip("Font Family")
        self._font_family_cb.textActivated.connect(
            lambda fam: self.commandTriggered.emit("setFontFamily", {"fontFamily": fam.strip()})
        )
        if self._font_family_cb.lineEdit() is not None:
            self._font_family_cb.lineEdit().setCursorPosition(0)
            self._font_family_cb.lineEdit().returnPressed.connect(
                lambda: self.commandTriggered.emit(
                    "setFontFamily", {"fontFamily": self._font_family_cb.currentText().strip()}
                )
            )
        font_top.addWidget(self._font_family_cb)

        self._font_size_cb = QComboBox(page)
        self._font_size_cb.setEditable(True)
        self._font_size_cb.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
        self._font_size_cb.addItems(_FONT_SIZES)
        self._font_size_cb.setCurrentText("11")
        self._font_size_cb.setFixedHeight(26)
        self._font_size_cb.setFixedWidth(68)
        self._font_size_cb.setToolTip("Font Size (pt)")
        self._font_size_cb.textActivated.connect(self._on_font_size_selected)
        if self._font_size_cb.lineEdit() is not None:
            self._font_size_cb.lineEdit().setCursorPosition(0)
            self._font_size_cb.lineEdit().returnPressed.connect(
                lambda: self._on_font_size_selected(self._font_size_cb.currentText())
            )
        font_top.addWidget(self._font_size_cb)
        grp_font.body_layout.addLayout(font_top)

        font_bot = QHBoxLayout()
        font_bot.setSpacing(2)

        self._bold_btn = self._make_btn("B", "Bold", checkable=True, bold=True, shortcut="Ctrl+B")
        self._bold_btn.clicked.connect(lambda: self.commandTriggered.emit("toggleBold", None))
        font_bot.addWidget(self._bold_btn)

        self._italic_btn = self._make_btn("I", "Italic", checkable=True, italic=True, shortcut="Ctrl+I")
        self._italic_btn.clicked.connect(lambda: self.commandTriggered.emit("toggleItalic", None))
        font_bot.addWidget(self._italic_btn)

        self._underline_btn = self._make_btn(
            "U", "Underline", checkable=True, underline=True, shortcut="Ctrl+U"
        )
        self._underline_btn.clicked.connect(lambda: self.commandTriggered.emit("toggleUnderline", None))
        font_bot.addWidget(self._underline_btn)

        self._strike_btn = self._make_btn("S", "Strikethrough", checkable=True, strike=True)
        self._strike_btn.clicked.connect(lambda: self.commandTriggered.emit("toggleStrike", None))
        font_bot.addWidget(self._strike_btn)

        self._sub_btn = self._make_btn("x₂", "Subscript", checkable=True)
        self._sub_btn.clicked.connect(lambda: self.commandTriggered.emit("toggleSubscript", None))
        font_bot.addWidget(self._sub_btn)

        self._sup_btn = self._make_btn("x²", "Superscript", checkable=True)
        self._sup_btn.clicked.connect(lambda: self.commandTriggered.emit("toggleSuperscript", None))
        font_bot.addWidget(self._sup_btn)

        for fmt_btn in (
            self._bold_btn,
            self._italic_btn,
            self._underline_btn,
            self._strike_btn,
            self._sub_btn,
            self._sup_btn,
        ):
            fmt_btn.setFixedSize(22, 26)
            fmt_btn.setProperty("ribbonSize", "icon")

        self._color_btn = self._make_btn(
            "A",
            "Font Color — click to choose color, or click arrow to reset",
        )
        self._color_btn.setFixedHeight(26)
        self._color_btn.setIcon(make_color_bar_icon(self._current_font_color, fg=self._theme_fg, size=14, mode="swatch"))
        self._color_btn.setIconSize(QSize(14, 14))
        self._color_btn.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon)
        self._color_btn.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        self._color_btn.clicked.connect(self._pick_font_color)
        color_menu = QMenu(self._color_btn)
        color_menu.addAction("Choose Font Color...", self._pick_font_color)
        color_menu.addAction("Automatic (Reset Color)", lambda: self.commandTriggered.emit("unsetColor", None))
        self._color_btn.setMenu(color_menu)
        font_bot.addWidget(self._color_btn)

        self._highlight_btn = self._make_btn(
            "Highlight",
            "Text Highlight Color — click to apply active swatch, or click arrow for colors",
        )
        self._highlight_btn.setFixedHeight(26)
        self._highlight_btn.setIcon(
            make_color_bar_icon(self._current_highlight_color, fg=self._theme_fg, size=14, mode="highlight")
        )
        self._highlight_btn.setIconSize(QSize(14, 14))
        self._highlight_btn.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon)
        self._highlight_btn.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        self._highlight_btn.clicked.connect(
            lambda: self.commandTriggered.emit("setHighlight", {"color": self._current_highlight_color})
        )
        hl_menu = QMenu(self._highlight_btn)
        for name, hex_c in _HIGHLIGHT_SWATCHES:
            act = QAction(make_color_bar_icon(hex_c, size=14, mode="swatch"), name, hl_menu)
            act.triggered.connect(lambda _chk=False, col=hex_c: self._apply_highlight(col))
            hl_menu.addAction(act)
        hl_menu.addSeparator()
        hl_menu.addAction("Custom Highlight...", self._pick_highlight_color)
        hl_menu.addAction("No Highlight", lambda: self.commandTriggered.emit("unsetHighlight", None))
        self._highlight_btn.setMenu(hl_menu)
        font_bot.addWidget(self._highlight_btn)

        grp_font.body_layout.addLayout(font_bot)
        lay.addWidget(grp_font)

        # Group 3: Paragraph & Lists
        grp_para = _RibbonGroup("Paragraph", page)
        para_top = QHBoxLayout()
        para_top.setSpacing(3)

        self._bullet_btn = self._make_icon_btn("Bullets", "bullet_list", "Bulleted List", checkable=True)
        self._bullet_btn.clicked.connect(lambda: self.commandTriggered.emit("toggleBulletList", None))
        para_top.addWidget(self._bullet_btn)

        self._ordered_btn = self._make_icon_btn("Numbered", "ordered_list", "Numbered List", checkable=True)
        self._ordered_btn.clicked.connect(lambda: self.commandTriggered.emit("toggleOrderedList", None))
        para_top.addWidget(self._ordered_btn)

        self._task_btn = self._make_icon_btn("Checklist", "task_list", "Checklist", checkable=True)
        self._task_btn.clicked.connect(lambda: self.commandTriggered.emit("toggleTaskList", None))
        para_top.addWidget(self._task_btn)

        para_top.addSpacing(4)
        lbl_spacing = QLabel("Spacing:", page)
        lbl_spacing.setToolTip("Paragraph Line Spacing (1.0 = Single, 1.15 = Default, 1.5, 2.0 = Double)")
        para_top.addWidget(lbl_spacing)

        self._line_spacing_cb = QComboBox(page)
        self._line_spacing_cb.addItems(_LINE_SPACINGS)
        self._line_spacing_cb.setCurrentText("1.15")
        self._line_spacing_cb.setFixedHeight(26)
        self._line_spacing_cb.setFixedWidth(74)
        self._line_spacing_cb.setToolTip("Paragraph Line Spacing (1.0 = Single, 1.15 = Default, 1.5, 2.0 = Double)")
        self._line_spacing_cb.textActivated.connect(self._on_line_spacing_selected)
        para_top.addWidget(self._line_spacing_cb)
        grp_para.body_layout.addLayout(para_top)

        para_bot = QHBoxLayout()
        para_bot.setSpacing(3)
        self._align_group = QButtonGroup(self)
        self._align_group.setExclusive(True)
        self._align_buttons: Dict[str, QToolButton] = {}
        for key, label, icon_name, tip in (
            ("left", "Left", "align_left", "Align Left"),
            ("center", "Center", "align_center", "Center"),
            ("right", "Right", "align_right", "Align Right"),
            ("justify", "Justify", "align_justify", "Justify"),
        ):
            abtn = self._make_icon_btn(label, icon_name, tip, checkable=True, size=(30, 26))
            abtn.clicked.connect(lambda _chk=False, al=key: self.commandTriggered.emit("setTextAlign", {"align": al}))
            self._align_group.addButton(abtn)
            self._align_buttons[key] = abtn
            para_bot.addWidget(abtn)
        self._align_buttons["left"].setChecked(True)
        para_bot.addStretch(1)

        grp_para.body_layout.addLayout(para_bot)
        lay.addWidget(grp_para)

        # Group 4: Styles
        grp_styles = _RibbonGroup("Styles", page, show_divider=True)
        style_top = QHBoxLayout()
        style_top.setSpacing(3)
        lbl_style = QLabel("Style:", page)
        lbl_style.setToolTip("Paragraph / Heading Style")
        style_top.addWidget(lbl_style)
        self._style_cb = QComboBox(page)
        self._style_cb.addItems(["Normal", "Heading 1", "Heading 2", "Heading 3", "Heading 4"])
        self._style_cb.setFixedHeight(26)
        self._style_cb.setFixedWidth(118)
        self._style_cb.setToolTip("Paragraph / Heading Style")
        self._style_cb.textActivated.connect(self._on_style_selected)
        style_top.addWidget(self._style_cb, 1)
        grp_styles.body_layout.addLayout(style_top)

        quick_styles = QHBoxLayout()
        quick_styles.setSpacing(2)
        for lvl in (1, 2, 3):
            hb = self._make_btn(f"H{lvl}", f"Toggle Heading {lvl}")
            hb.setFixedHeight(26)
            hb.setProperty("ribbonSize", "compact")
            hb.clicked.connect(lambda _chk=False, lv=lvl: self.commandTriggered.emit("setHeading", {"level": lv}))
            quick_styles.addWidget(hb)
        nb = self._make_btn("Normal", "Set Normal Paragraph")
        nb.setFixedHeight(26)
        nb.setProperty("ribbonSize", "compact")
        nb.clicked.connect(lambda: self.commandTriggered.emit("setParagraph", None))
        quick_styles.addWidget(nb)
        grp_styles.body_layout.addLayout(quick_styles)
        lay.addWidget(grp_styles)

        # Group 5: Quick Review
        grp_review = _RibbonGroup("Review", page, horizontal=True)
        self._home_tc_btn = self._make_large_btn(
            "Track\nChanges", "track_changes", "Toggle Track Changes recording", checkable=True
        )
        self._home_tc_btn.clicked.connect(
            lambda checked: self.actionTriggered.emit("toggle_track_changes", bool(checked))
        )
        grp_review.body_layout.addWidget(self._home_tc_btn)

        btn_home_comment = self._make_compact_btn("Comment", "comment_add", "Add Comment on Selection")
        btn_home_comment.clicked.connect(lambda: self.actionTriggered.emit("add_comment", None))

        self._home_comments_btn = self._make_compact_btn(
            "Reviews", "comments_panel", "Toggle Comments & Track Changes Sidebar", checkable=True
        )
        self._home_comments_btn.clicked.connect(
            lambda checked: self.actionTriggered.emit("toggle_comments_dock", bool(checked))
        )
        grp_review.body_layout.addLayout(self._make_two_row_stack(btn_home_comment, self._home_comments_btn))
        lay.addWidget(grp_review)

        # Group 6: AI & Voice
        grp_ai_voice = _RibbonGroup("AI & Voice", page, show_divider=False, horizontal=True)
        self._home_ai_btn = self._make_large_btn(
            "AI Chat", "ai_chat", "Show / Hide AI Assistant Sidebar", checkable=True
        )
        self._home_ai_btn.clicked.connect(
            lambda checked: self.actionTriggered.emit("toggle_ai_dock", bool(checked))
        )
        grp_ai_voice.body_layout.addWidget(self._home_ai_btn)

        btn_home_rewrite = self._make_compact_btn(
            "Rewrite", "ai_rewrite", "Suggest AI rewrite as Track Changes"
        )
        btn_home_rewrite.clicked.connect(lambda: self.actionTriggered.emit("ai_suggest_rewrite", None))

        ai_voice_bot = QHBoxLayout()
        ai_voice_bot.setSpacing(2)
        btn_home_read = self._make_compact_btn("Read", "read_aloud", "Read selected text aloud")
        btn_home_read.clicked.connect(lambda: self.actionTriggered.emit("tts_read_selection", None))
        ai_voice_bot.addWidget(btn_home_read)
        self._home_read_btn = btn_home_read

        btn_home_stop = self._make_icon_btn("Stop", "stop", "Stop active dictation")
        btn_home_stop.clicked.connect(lambda: self.actionTriggered.emit("tts_stop", None))
        ai_voice_bot.addWidget(btn_home_stop)
        self._home_stop_btn = btn_home_stop

        grp_ai_voice.body_layout.addLayout(self._make_two_row_stack(btn_home_rewrite, ai_voice_bot))
        lay.addWidget(grp_ai_voice)

        lay.addStretch(1)
        self.tabs.addTab(page, "Home")

    # ------------------------------------------------------------------ Tab 2: Insert

    def _build_insert_tab(self) -> None:
        page, lay = self._wrap_tab_page()

        # Group 1: Tables
        grp_tbl = _RibbonGroup("Tables", page, horizontal=True)
        btn_table = self._make_large_btn(
            "Insert\nTable ▾",
            "table",
            "Insert Table — pick grid dimensions or specify a custom table size",
            popup_mode=QToolButton.ToolButtonPopupMode.InstantPopup,
        )
        tbl_menu = QMenu(btn_table)
        tbl_menu.setToolTipsVisible(True)
        picker = _TableGridPicker(8, 8, tbl_menu)
        self._table_picker = picker
        picker.tableSelected.connect(
            lambda r, c, m=tbl_menu: (m.close(), self.actionTriggered.emit("insert_table", {"rows": r, "cols": c}))
        )
        wact = QWidgetAction(tbl_menu)
        wact.setDefaultWidget(picker)
        tbl_menu.addAction(wact)
        tbl_menu.addSeparator()
        tbl_menu.addAction("Custom Table Size...", lambda: self.actionTriggered.emit("insert_table", None))
        btn_table.setMenu(tbl_menu)
        grp_tbl.body_layout.addWidget(btn_table)

        self._table_style_group = QActionGroup(self)
        self._table_style_group.setExclusive(True)
        self._table_style_actions: Dict[str, QAction] = {}
        for label, style_key in _TABLE_STYLES:
            act = QAction(label, self)
            act.setCheckable(True)
            if style_key == "modern":
                act.setChecked(True)
            act.triggered.connect(
                lambda _chk=False, sk=style_key: self.commandTriggered.emit("setTableStyle", {"tableStyle": sk})
            )
            self._table_style_group.addAction(act)
            self._table_style_actions[style_key] = act

        btn_tbl_edit = self._make_compact_btn(
            "Table Tools ▾",
            "table_tools",
            "Table Tools — insert or delete rows/columns, merge/split cells, toggle header row, or set table style",
            popup_mode=QToolButton.ToolButtonPopupMode.InstantPopup,
        )
        tedit_menu = QMenu(btn_tbl_edit)
        tedit_menu.setToolTipsVisible(True)
        tedit_menu.addAction("Add Row Below", lambda: self.commandTriggered.emit("tableAddRowAfter", None))
        tedit_menu.addAction("Add Row Above", lambda: self.commandTriggered.emit("tableAddRowBefore", None))
        tedit_menu.addAction("Delete Row", lambda: self.commandTriggered.emit("tableDeleteRow", None))
        tedit_menu.addSeparator()
        tedit_menu.addAction("Add Column Right", lambda: self.commandTriggered.emit("tableAddColAfter", None))
        tedit_menu.addAction("Add Column Left", lambda: self.commandTriggered.emit("tableAddColBefore", None))
        tedit_menu.addAction("Delete Column", lambda: self.commandTriggered.emit("tableDeleteCol", None))
        tedit_menu.addSeparator()
        tedit_menu.addAction("Merge Cells", lambda: self.commandTriggered.emit("tableMergeCells", None))
        tedit_menu.addAction("Split Cell", lambda: self.commandTriggered.emit("tableSplitCell", None))
        tedit_menu.addAction("Toggle Header Row", lambda: self.commandTriggered.emit("tableToggleHeaderRow", None))
        tedit_menu.addSeparator()
        tedit_menu.addAction("Cell Shading…", lambda: self.actionTriggered.emit("table_cell_bg", None))
        tedit_menu.addAction("Clear Cell Shading", lambda: self.commandTriggered.emit("tableSetCellBg", {"color": ""}))
        tedit_menu.addSeparator()
        style_sub = tedit_menu.addMenu("Table Style")
        style_sub.setToolTipsVisible(True)
        for _, style_key in _TABLE_STYLES:
            style_sub.addAction(self._table_style_actions[style_key])
        tedit_menu.addSeparator()
        tedit_menu.addAction("Delete Table", lambda: self.commandTriggered.emit("deleteTable", None))
        btn_tbl_edit.setMenu(tedit_menu)

        self._table_style_btn = self._make_compact_btn(
            "Table Style ▾",
            "table_style",
            "Table Style — apply a Word-compatible table visual preset (Modern, APA, Grid, Striped, Accent)",
            popup_mode=QToolButton.ToolButtonPopupMode.InstantPopup,
        )
        tstyle_menu = QMenu(self._table_style_btn)
        tstyle_menu.setToolTipsVisible(True)
        for _, style_key in _TABLE_STYLES:
            tstyle_menu.addAction(self._table_style_actions[style_key])
        self._table_style_btn.setMenu(tstyle_menu)

        grp_tbl.body_layout.addLayout(self._make_two_row_stack(btn_tbl_edit, self._table_style_btn))
        lay.addWidget(grp_tbl)

        # Group 2: Pages & Breaks
        grp_breaks = _RibbonGroup("Pages & Breaks", page, horizontal=True)
        btn_pb = self._make_large_btn(
            "Page\nBreak",
            "page_break",
            "Insert Page Break — starts a new page in the current section",
        )
        btn_pb.clicked.connect(lambda: self.actionTriggered.emit("insert_page_break", None))
        grp_breaks.body_layout.addWidget(btn_pb)

        btn_sb = self._make_section_break_btn()
        btn_hr = self._make_compact_btn(
            "Horizontal Rule",
            "horizontal_rule",
            "Insert Horizontal Rule — adds a full-width horizontal divider line",
        )
        btn_hr.clicked.connect(lambda: self.commandTriggered.emit("setHorizontalRule", None))
        grp_breaks.body_layout.addLayout(self._make_two_row_stack(btn_sb, btn_hr))
        lay.addWidget(grp_breaks)

        # Group 3: Media & Links
        grp_media = _RibbonGroup("Media & Links", page, horizontal=True)
        btn_img = self._make_large_btn(
            "Picture",
            "picture",
            "Insert Picture — embed an image file into the document",
        )
        btn_img.clicked.connect(lambda: self.actionTriggered.emit("insert_image", None))
        grp_media.body_layout.addWidget(btn_img)

        btn_shapes = self._make_large_btn(
            "Shapes ▾",
            "shapes",
            "Insert Line or Shape — add horizontal, vertical, dashed, double, signature lines, arrows, or geometric boxes",
            popup_mode=QToolButton.ToolButtonPopupMode.InstantPopup,
        )
        shapes_menu = QMenu(btn_shapes)
        shapes_menu.setToolTipsVisible(True)
        shapes_menu.addAction(
            "Horizontal Line",
            lambda: self.actionTriggered.emit(
                "insert_shape",
                {"shapeType": "hline", "width": 480, "height": 18, "strokeStyle": "solid"},
            ),
        )
        shapes_menu.addAction(
            "Dashed Horizontal Line",
            lambda: self.actionTriggered.emit(
                "insert_shape",
                {"shapeType": "hline", "width": 480, "height": 18, "strokeStyle": "dashed"},
            ),
        )
        shapes_menu.addAction(
            "Double Rule (Contract / Header)",
            lambda: self.actionTriggered.emit(
                "insert_shape",
                {"shapeType": "hline", "width": 480, "height": 18, "strokeStyle": "double"},
            ),
        )
        shapes_menu.addAction(
            "Signature Line",
            lambda: self.actionTriggered.emit(
                "insert_shape",
                {"shapeType": "hline", "width": 260, "height": 18, "align": "left", "label": "Signature"},
            ),
        )
        shapes_menu.addAction(
            "Vertical Line",
            lambda: self.actionTriggered.emit(
                "insert_shape",
                {"shapeType": "vline", "width": 20, "height": 140, "wrap": "left", "align": "left"},
            ),
        )
        arrows_sub = shapes_menu.addMenu("Arrows")
        arrows_sub.addAction(
            "Right Arrow (0°)",
            lambda: self.actionTriggered.emit(
                "insert_shape",
                {"shapeType": "arrow", "width": 240, "height": 24, "rotation": 0},
            ),
        )
        arrows_sub.addAction(
            "Down Arrow (90°)",
            lambda: self.actionTriggered.emit(
                "insert_shape",
                {"shapeType": "arrow", "width": 240, "height": 24, "rotation": 90},
            ),
        )
        arrows_sub.addAction(
            "Left Arrow (180°)",
            lambda: self.actionTriggered.emit(
                "insert_shape",
                {"shapeType": "arrow", "width": 240, "height": 24, "rotation": 180},
            ),
        )
        arrows_sub.addAction(
            "Up Arrow (270°)",
            lambda: self.actionTriggered.emit(
                "insert_shape",
                {"shapeType": "arrow", "width": 240, "height": 24, "rotation": 270},
            ),
        )
        shapes_menu.addSeparator()
        shapes_menu.addAction(
            "Rectangle Box",
            lambda: self.actionTriggered.emit(
                "insert_shape",
                {"shapeType": "rect", "width": 260, "height": 90},
            ),
        )
        shapes_menu.addAction(
            "Rounded Box",
            lambda: self.actionTriggered.emit(
                "insert_shape",
                {"shapeType": "roundRect", "width": 260, "height": 90},
            ),
        )
        shapes_menu.addAction(
            "Circle / Oval",
            lambda: self.actionTriggered.emit(
                "insert_shape",
                {"shapeType": "ellipse", "width": 140, "height": 100},
            ),
        )
        btn_shapes.setMenu(shapes_menu)
        grp_media.body_layout.addWidget(btn_shapes)

        btn_link = self._make_compact_btn(
            "Hyperlink",
            "hyperlink",
            "Insert or Edit Hyperlink — Ctrl+Click links in the document to open them",
            shortcut="Ctrl+Shift+K",
        )
        self._link_btn = btn_link
        btn_link.clicked.connect(lambda: self.actionTriggered.emit("insert_link", None))

        btn_math = self._make_compact_btn(
            "Equation",
            "equation",
            "Insert KaTeX Math Equation — click for inline ($...$), or click arrow for display block ($$...$$)",
            popup_mode=QToolButton.ToolButtonPopupMode.MenuButtonPopup,
        )
        btn_math.clicked.connect(lambda: self.actionTriggered.emit("insert_math", {"block": False}))
        math_menu = QMenu(btn_math)
        math_menu.setToolTipsVisible(True)
        math_menu.addAction("Inline Equation ($...$)", lambda: self.actionTriggered.emit("insert_math", {"block": False}))
        math_menu.addAction("Display Block Equation ($$...$$)", lambda: self.actionTriggered.emit("insert_math", {"block": True}))
        btn_math.setMenu(math_menu)

        grp_media.body_layout.addLayout(self._make_two_row_stack(btn_link, btn_math))
        lay.addWidget(grp_media)

        # Group 4: References & Notes
        grp_refs = _RibbonGroup("References & Notes", page, show_divider=False, horizontal=True)
        btn_caption = self._make_large_btn(
            "Caption",
            "caption",
            "Insert Caption — add a numbered Figure, Table, or Equation caption",
        )
        btn_caption.clicked.connect(lambda: self.actionTriggered.emit("insert_caption", None))
        grp_refs.body_layout.addWidget(btn_caption)

        btn_xref = self._make_compact_btn(
            "Cross-Ref",
            "cross_ref",
            "Insert Cross-Reference — link dynamically to an existing Figure, Table, or Equation caption",
        )
        btn_xref.clicked.connect(lambda: self.actionTriggered.emit("insert_cross_ref", None))

        btn_comment = self._make_compact_btn(
            "New Comment",
            "comment_add",
            "Add Comment on Selection — start a new comment thread anchored to selected text",
        )
        btn_comment.clicked.connect(lambda: self.actionTriggered.emit("add_comment", None))

        grp_refs.body_layout.addLayout(self._make_two_row_stack(btn_xref, btn_comment))

        btn_footnote = self._make_compact_btn(
            "Footnote",
            "ordered_list",
            "Insert Footnote — add a numbered footnote reference at cursor",
        )
        btn_footnote.clicked.connect(lambda: self.actionTriggered.emit("insert_footnote", None))

        btn_endnote = self._make_compact_btn(
            "Endnote",
            "cross_ref",
            "Insert Endnote — add a roman-numbered endnote reference at cursor",
        )
        btn_endnote.clicked.connect(lambda: self.actionTriggered.emit("insert_endnote", None))

        grp_refs.body_layout.addLayout(self._make_two_row_stack(btn_footnote, btn_endnote))

        btn_toc = self._make_large_btn(
            "Table of\nContents ▾",
            "navigator",
            "Table of Contents — insert an auto-updating Table of Contents or refresh existing entries",
            popup_mode=QToolButton.ToolButtonPopupMode.InstantPopup,
        )
        toc_menu = QMenu(btn_toc)
        toc_menu.setToolTipsVisible(True)
        toc_menu.addAction(
            "Insert Table of Contents",
            lambda: self.commandTriggered.emit("insertToc", None),
        )
        toc_menu.addAction(
            "Update Table of Contents",
            lambda: self.commandTriggered.emit("updateToc", None),
        )
        btn_toc.setMenu(toc_menu)
        grp_refs.body_layout.addWidget(btn_toc)

        lay.addWidget(grp_refs)

        lay.addStretch(1)
        self.tabs.addTab(page, "Insert")

    # ------------------------------------------------------------------ Tab 3: Layout & View

    def _build_layout_view_tab(self) -> None:
        page, lay = self._wrap_tab_page()

        # Group 1: Page Setup
        grp_setup = _RibbonGroup("Page Setup", page, horizontal=True)
        grid_setup = QGridLayout()
        grid_setup.setContentsMargins(0, 0, 0, 0)
        grid_setup.setHorizontalSpacing(5)
        grid_setup.setVerticalSpacing(4)

        lbl_size = QLabel("Size:", page)
        lbl_size.setToolTip("Paper Size (Letter, A4, Legal, Executive)")
        self._page_size_cb = QComboBox(page)
        self._page_size_cb.addItems(["Letter", "A4", "Legal", "Executive"])
        self._page_size_cb.setFixedHeight(26)
        self._page_size_cb.setFixedWidth(92)
        self._page_size_cb.setToolTip("Paper Size (Letter, A4, Legal, Executive)")
        self._page_size_cb.textActivated.connect(
            lambda val: self.actionTriggered.emit("page_size_changed", val)
        )

        lbl_ori = QLabel("Orientation:", page)
        lbl_ori.setToolTip("Page Orientation (Portrait or Landscape)")
        self._orientation_cb = QComboBox(page)
        self._orientation_cb.addItems(["Portrait", "Landscape"])
        self._orientation_cb.setFixedHeight(26)
        self._orientation_cb.setFixedWidth(100)
        self._orientation_cb.setToolTip("Page Orientation (Portrait or Landscape)")
        self._orientation_cb.textActivated.connect(
            lambda val: self.actionTriggered.emit("page_orientation_changed", val.lower())
        )

        lbl_margin = QLabel("Margins:", page)
        lbl_margin.setToolTip("Page Margins (Normal 1 in, Narrow 0.5 in, Wide 1.5 in)")
        self._margin_cb = QComboBox(page)
        self._margin_cb.addItems(["Normal", "Narrow", "Wide"])
        self._margin_cb.setFixedHeight(26)
        self._margin_cb.setFixedWidth(104)
        self._margin_cb.setToolTip("Page Margins (Normal 1 in, Narrow 0.5 in, Wide 1.5 in)")
        self._margin_cb.textActivated.connect(
            lambda val: self.actionTriggered.emit("page_margin_changed", val)
        )

        lbl_cols = QLabel("Columns:", page)
        lbl_cols.setToolTip("Page Text Columns (1, 2, or 3 columns)")
        self._columns_cb = QComboBox(page)
        self._columns_cb.addItem("1 Column", 1)
        self._columns_cb.addItem("2 Columns", 2)
        self._columns_cb.addItem("3 Columns", 3)
        self._columns_cb.setFixedHeight(26)
        self._columns_cb.setFixedWidth(114)
        self._columns_cb.setToolTip("Page Text Columns (1, 2, or 3 columns)")
        self._columns_cb.currentIndexChanged.connect(self._on_columns_selected)

        grid_setup.addWidget(lbl_size, 0, 0)
        grid_setup.addWidget(self._page_size_cb, 0, 1)
        grid_setup.addWidget(lbl_ori, 0, 2)
        grid_setup.addWidget(self._orientation_cb, 0, 3)
        grid_setup.addWidget(lbl_margin, 1, 0)
        grid_setup.addWidget(self._margin_cb, 1, 1)
        grid_setup.addWidget(lbl_cols, 1, 2)
        grid_setup.addWidget(self._columns_cb, 1, 3)
        grp_setup.body_layout.addLayout(grid_setup)

        btn_hf = self._make_large_btn(
            "Header &&\nFooter",
            "header_footer",
            "Configure Page Header, Footer, and Page Numbers",
        )
        btn_hf.clicked.connect(lambda: self.actionTriggered.emit("header_footer_dialog", None))
        grp_setup.body_layout.addWidget(btn_hf)
        lay.addWidget(grp_setup)

        # Group 2: Breaks & View Mode
        grp_bv = _RibbonGroup("Breaks & Mode", page, horizontal=True)
        self._view_mode_btn = self._make_large_btn(
            "Print\nLayout",
            "print_layout",
            "Toggle between Paginated Print Layout and Continuous View",
            checkable=True,
        )
        self._view_mode_btn.setChecked(True)
        self._view_mode_btn.clicked.connect(
            lambda checked: self.actionTriggered.emit("view_mode_changed", "print" if checked else "continuous")
        )
        grp_bv.body_layout.addWidget(self._view_mode_btn)

        bv_top = QHBoxLayout()
        bv_top.setSpacing(3)
        btn_l_pb = self._make_compact_btn(
            "Page Break",
            "page_break",
            "Insert Page Break — starts a new page in the current section",
        )
        btn_l_pb.clicked.connect(lambda: self.actionTriggered.emit("insert_page_break", None))
        bv_top.addWidget(btn_l_pb)
        bv_top.addWidget(self._make_section_break_btn())

        bv_bot = QHBoxLayout()
        bv_bot.setSpacing(4)
        lbl_view = QLabel("View:", page)
        lbl_view.setToolTip("Document View Mode — Paginated Print Layout or Continuous scroll")
        bv_bot.addWidget(lbl_view)
        self._layout_view_mode_cb = QComboBox(page)
        self._layout_view_mode_cb.addItems(["Print Layout", "Continuous"])
        self._layout_view_mode_cb.setFixedHeight(26)
        self._layout_view_mode_cb.setFixedWidth(126)
        self._layout_view_mode_cb.setToolTip("Document View Mode — Paginated Print Layout or Continuous scroll")
        self._layout_view_mode_cb.textActivated.connect(
            lambda val: self.actionTriggered.emit(
                "view_mode_changed", "print" if val == "Print Layout" else "continuous"
            )
        )
        bv_bot.addWidget(self._layout_view_mode_cb, 1)

        grp_bv.body_layout.addLayout(self._make_two_row_stack(bv_top, bv_bot))
        lay.addWidget(grp_bv)

        # Group 3: Workspace
        grp_show = _RibbonGroup("Workspace", page)
        grid_ws = QGridLayout()
        grid_ws.setContentsMargins(0, 0, 0, 0)
        grid_ws.setHorizontalSpacing(3)
        grid_ws.setVerticalSpacing(4)

        self._ruler_btn = self._make_compact_btn(
            "Ruler",
            "ruler",
            "Toggle interactive horizontal page margin ruler",
            checkable=True,
        )
        self._ruler_btn.setChecked(False)
        self._ruler_btn.clicked.connect(
            lambda checked: self.actionTriggered.emit("toggle_ruler", bool(checked))
        )

        self._navigator_btn = self._make_compact_btn(
            "Navigator",
            "navigator",
            "Toggle Document Outline Navigator",
            checkable=True,
        )
        self._navigator_btn.setChecked(True)
        self._navigator_btn.clicked.connect(
            lambda checked: self.actionTriggered.emit("toggle_navigator_dock", bool(checked))
        )

        self._source_split_btn = self._make_compact_btn(
            "Source Split",
            "source_split",
            "Toggle synchronized Markdown source split pane",
            checkable=True,
        )
        self._source_split_btn.clicked.connect(
            lambda checked: self.actionTriggered.emit("toggle_source_split", bool(checked))
        )

        self._view_theme_btn = self._make_compact_btn(
            "Light / Dark",
            "theme_mode",
            "Toggle Light / Dark Theme",
        )
        self._view_theme_btn.clicked.connect(lambda: self.actionTriggered.emit("toggle_theme", None))

        grid_ws.addWidget(self._ruler_btn, 0, 0)
        grid_ws.addWidget(self._navigator_btn, 0, 1)
        grid_ws.addWidget(self._source_split_btn, 1, 0)
        grid_ws.addWidget(self._view_theme_btn, 1, 1)
        grp_show.body_layout.addLayout(grid_ws)
        lay.addWidget(grp_show)

        # Group 4: Zoom & Search
        grp_zoom = _RibbonGroup("Zoom & Commands", page, show_divider=False)
        z_row = QHBoxLayout()
        z_row.setSpacing(3)

        btn_zout = self._make_icon_btn("Zoom Out", "zoom_out", "Zoom Out (-10%)", size=(26, 26))
        btn_zout.clicked.connect(lambda: self._step_zoom(-10))
        z_row.addWidget(btn_zout)

        self._zoom_cb = QComboBox(page)
        self._zoom_cb.setEditable(True)
        self._zoom_cb.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
        self._zoom_cb.addItems(_ZOOM_LEVELS)
        self._zoom_cb.setCurrentText("100%")
        self._zoom_cb.setFixedHeight(26)
        self._zoom_cb.setFixedWidth(84)
        self._zoom_cb.setToolTip("Document Zoom Level — pick a preset or type 50%–200%")
        self._zoom_cb.textActivated.connect(self._on_zoom_selected)
        if self._zoom_cb.lineEdit() is not None:
            self._zoom_cb.lineEdit().setCursorPosition(0)
            self._zoom_cb.lineEdit().returnPressed.connect(self._on_zoom_selected)
        z_row.addWidget(self._zoom_cb)

        btn_zin = self._make_icon_btn("Zoom In", "zoom_in", "Zoom In (+10%)", size=(26, 26))
        btn_zin.clicked.connect(lambda: self._step_zoom(10))
        z_row.addWidget(btn_zin)
        grp_zoom.body_layout.addLayout(z_row)

        cmd_row = QHBoxLayout()
        cmd_row.setSpacing(3)
        btn_find = self._make_compact_btn(
            "Find && Replace",
            "find",
            "Find & Replace text in document",
            shortcut="Ctrl+F",
        )
        btn_find.clicked.connect(lambda: self.actionTriggered.emit("find_replace", None))
        cmd_row.addWidget(btn_find)

        btn_commands = self._make_compact_btn(
            "Commands",
            "commands",
            "Open Command Palette",
            shortcut="Ctrl+K",
        )
        btn_commands.clicked.connect(lambda: self.actionTriggered.emit("open_command_palette", None))
        cmd_row.addWidget(btn_commands)
        grp_zoom.body_layout.addLayout(cmd_row)
        lay.addWidget(grp_zoom)

        lay.addStretch(1)
        self.tabs.addTab(page, "Layout && View")

    # ------------------------------------------------------------------ Tab 4: Review & AI

    def _build_review_ai_tab(self) -> None:
        page, lay = self._wrap_tab_page()

        # Group 1: Proofing
        grp_proof = _RibbonGroup("Proofing", page, horizontal=True)
        self._spellcheck_btn = self._make_large_btn(
            "Spellcheck",
            "spellcheck",
            "Toggle live inline spellchecking and spelling suggestions",
            checkable=True,
        )
        self._spellcheck_btn.setChecked(True)
        self._spellcheck_btn.clicked.connect(
            lambda checked: self.actionTriggered.emit("toggle_spellcheck", bool(checked))
        )
        grp_proof.body_layout.addWidget(self._spellcheck_btn)
        lay.addWidget(grp_proof)

        # Group 2: Tracking
        grp_tc = _RibbonGroup("Tracking", page, horizontal=True)
        self._track_changes_btn = self._make_large_btn(
            "Track\nChanges",
            "track_changes",
            "Toggle Track Changes recording",
            checkable=True,
        )
        self._track_changes_btn.clicked.connect(
            lambda checked: self.actionTriggered.emit("toggle_track_changes", bool(checked))
        )
        grp_tc.body_layout.addWidget(self._track_changes_btn)

        tc_grid = QGridLayout()
        tc_grid.setContentsMargins(0, 0, 0, 0)
        tc_grid.setHorizontalSpacing(3)
        tc_grid.setVerticalSpacing(4)

        btn_acc_one = self._make_compact_btn("Accept", "accept", "Accept current tracked change")
        btn_acc_one.clicked.connect(lambda: self.actionTriggered.emit("accept_change", None))
        btn_rej_one = self._make_compact_btn("Reject", "reject", "Reject current tracked change")
        btn_rej_one.clicked.connect(lambda: self.actionTriggered.emit("reject_change", None))
        btn_acc_all = self._make_compact_btn("Accept All", "accept_all", "Accept all tracked changes")
        btn_acc_all.clicked.connect(lambda: self.actionTriggered.emit("accept_all_changes", None))
        btn_rej_all = self._make_compact_btn("Reject All", "reject_all", "Reject all tracked changes")
        btn_rej_all.clicked.connect(lambda: self.actionTriggered.emit("reject_all_changes", None))

        tc_grid.addWidget(btn_acc_one, 0, 0)
        tc_grid.addWidget(btn_rej_one, 0, 1)
        tc_grid.addWidget(btn_acc_all, 1, 0)
        tc_grid.addWidget(btn_rej_all, 1, 1)
        grp_tc.body_layout.addLayout(tc_grid)
        lay.addWidget(grp_tc)

        # Group 3: Comments & Revisions
        grp_comm = _RibbonGroup("Comments", page, horizontal=True)
        btn_new_c = self._make_large_btn(
            "New\nComment",
            "comment_add",
            "Add Comment on Selection",
        )
        btn_new_c.clicked.connect(lambda: self.actionTriggered.emit("add_comment", None))
        grp_comm.body_layout.addWidget(btn_new_c)

        self._comments_dock_btn = self._make_compact_btn(
            "Show Reviews",
            "comments_panel",
            "Toggle Comments & Track Changes Sidebar",
            checkable=True,
        )
        self._comments_dock_btn.clicked.connect(
            lambda checked: self.actionTriggered.emit("toggle_comments_dock", bool(checked))
        )

        comm_nav_row = QHBoxLayout()
        comm_nav_row.setSpacing(3)
        btn_prev_c = self._make_icon_btn(
            "Prev Comment",
            "comment_prev",
            "Jump to previous comment thread in document",
            size=(30, 26),
        )
        btn_prev_c.clicked.connect(lambda: self.actionTriggered.emit("prev_comment", None))
        comm_nav_row.addWidget(btn_prev_c)

        btn_next_c = self._make_icon_btn(
            "Next Comment",
            "comment_next",
            "Jump to next comment thread in document",
            size=(30, 26),
        )
        btn_next_c.clicked.connect(lambda: self.actionTriggered.emit("next_comment", None))
        comm_nav_row.addWidget(btn_next_c)

        btn_del_c = self._make_icon_btn(
            "Delete Comment",
            "comment_delete",
            "Delete the active comment thread",
            size=(30, 26),
        )
        btn_del_c.clicked.connect(lambda: self.actionTriggered.emit("delete_active_comment", None))
        comm_nav_row.addWidget(btn_del_c)
        comm_nav_row.addStretch(1)

        grp_comm.body_layout.addLayout(self._make_two_row_stack(self._comments_dock_btn, comm_nav_row))
        lay.addWidget(grp_comm)

        # Group 3b: Collaboration
        grp_collab = _RibbonGroup("Collaboration", page, horizontal=True)
        btn_compare_combine = self._make_large_btn(
            "Compare &&\nCombine",
            "source_split",
            "Compare & combine a collaborator's document with Track Changes and comments",
        )
        btn_compare_combine.clicked.connect(
            lambda: self.actionTriggered.emit("compare_combine", None)
        )
        grp_collab.body_layout.addWidget(btn_compare_combine)
        lay.addWidget(grp_collab)

        # Group 4: AI Assistant
        grp_ai = _RibbonGroup("AI Assistant", page, horizontal=True)
        self._ai_dock_btn = self._make_large_btn(
            "AI Chat",
            "ai_chat",
            "Show / Hide AI Assistant Dock",
            checkable=True,
        )
        self._ai_dock_btn.clicked.connect(
            lambda checked: self.actionTriggered.emit("toggle_ai_dock", bool(checked))
        )
        grp_ai.body_layout.addWidget(self._ai_dock_btn)

        btn_rewrite = self._make_compact_btn(
            "Suggest Rewrite",
            "ai_rewrite",
            "Ask AI to suggest a rewrite as Track Changes on selected text",
        )
        btn_rewrite.clicked.connect(lambda: self.actionTriggered.emit("ai_suggest_rewrite", None))

        btn_ai_cfg = self._make_compact_btn(
            "AI Settings...",
            "settings",
            "Configure AI provider, model, and prompt settings",
        )
        btn_ai_cfg.clicked.connect(lambda: self.actionTriggered.emit("ai_settings", None))

        grp_ai.body_layout.addLayout(self._make_two_row_stack(btn_rewrite, btn_ai_cfg))
        lay.addWidget(grp_ai)

        # Group 5: Voice Dictation
        grp_tts = _RibbonGroup("Voice Dictation", page, show_divider=True, horizontal=True)
        btn_read_sel = self._make_large_btn(
            "Read\nSelection",
            "read_aloud",
            "Read selected text aloud",
        )
        btn_read_sel.clicked.connect(lambda: self.actionTriggered.emit("tts_read_selection", None))
        grp_tts.body_layout.addWidget(btn_read_sel)
        self._tts_read_sel_btn = btn_read_sel

        tts_top = QHBoxLayout()
        tts_top.setSpacing(3)
        btn_read_doc = self._make_compact_btn("Read Doc", "read_doc", "Read entire document aloud")
        btn_read_doc.clicked.connect(lambda: self.actionTriggered.emit("tts_read_doc", None))
        tts_top.addWidget(btn_read_doc)
        self._tts_read_doc_btn = btn_read_doc

        btn_read_ai = self._make_compact_btn("Read AI", "read_ai", "Read latest AI reply aloud")
        btn_read_ai.clicked.connect(lambda: self.actionTriggered.emit("tts_read_ai", None))
        tts_top.addWidget(btn_read_ai)
        self._tts_read_ai_btn = btn_read_ai

        tts_bot = QHBoxLayout()
        tts_bot.setSpacing(3)
        btn_stop = self._make_compact_btn("Stop", "stop", "Stop active voice dictation")
        btn_stop.clicked.connect(lambda: self.actionTriggered.emit("tts_stop", None))
        tts_bot.addWidget(btn_stop)
        self._tts_stop_btn = btn_stop

        btn_props = self._make_compact_btn(
            "Properties...",
            "settings",
            "Configure TTS voice, cloning (.npz), speed, and device",
        )
        btn_props.clicked.connect(lambda: self.actionTriggered.emit("tts_properties", None))
        tts_bot.addWidget(btn_props)

        grp_tts.body_layout.addLayout(self._make_two_row_stack(tts_top, tts_bot))
        lay.addWidget(grp_tts)

        # Group 6: Speak-to-Text (offline Earlybird-29M)
        grp_stt = _RibbonGroup("Speak-to-Text", page, show_divider=False, horizontal=True)
        btn_stt = self._make_large_btn(
            "Speak-\nto-Text",
            "mic",
            "Start or stop offline Speak-to-Text (Ctrl+Alt+S)",
            checkable=True,
        )
        btn_stt.clicked.connect(lambda: self.actionTriggered.emit("stt_toggle", None))
        grp_stt.body_layout.addWidget(btn_stt)
        self._stt_toggle_btn = btn_stt

        btn_stt_pause = self._make_compact_btn(
            "Pause / Resume",
            "mic_off",
            "Pause or resume microphone capture",
        )
        btn_stt_pause.clicked.connect(lambda: self.actionTriggered.emit("stt_pause_resume", None))
        self._stt_pause_btn = btn_stt_pause

        btn_stt_props = self._make_compact_btn(
            "Properties...",
            "settings",
            "Configure microphone, Earlybird model, and pause timing",
        )
        btn_stt_props.clicked.connect(lambda: self.actionTriggered.emit("stt_properties", None))

        grp_stt.body_layout.addLayout(self._make_two_row_stack(btn_stt_pause, btn_stt_props))
        lay.addWidget(grp_stt)

        lay.addStretch(1)
        self.tabs.addTab(page, "Review && AI")

    # ------------------------------------------------------------------ Spreadsheet Tabs

    def _build_sheet_home_tab(self) -> None:
        page, lay = self._wrap_tab_page(self.sheet_tabs)

        # Group 1: Clipboard
        grp_clip = _RibbonGroup("Clipboard", page, horizontal=True)
        btn_paste = self._make_large_btn(
            "Paste",
            "paste",
            "Paste clipboard contents into selected cells",
            shortcut="Ctrl+V",
        )
        btn_paste.clicked.connect(lambda: self.actionTriggered.emit("sheet_paste", None))
        grp_clip.body_layout.addWidget(btn_paste)

        clip_top = QHBoxLayout()
        clip_top.setSpacing(3)
        self._sheet_undo_btn = self._make_icon_btn("Undo", "undo", "Undo", shortcut="Ctrl+Z")
        self._sheet_undo_btn.clicked.connect(lambda: self.commandTriggered.emit("ribbonUndo", None))
        clip_top.addWidget(self._sheet_undo_btn)

        self._sheet_redo_btn = self._make_icon_btn("Redo", "redo", "Redo", shortcut="Ctrl+Y")
        self._sheet_redo_btn.clicked.connect(lambda: self.commandTriggered.emit("ribbonRedo", None))
        clip_top.addWidget(self._sheet_redo_btn)

        clip_bot = QHBoxLayout()
        clip_bot.setSpacing(3)
        btn_cut = self._make_icon_btn("Cut", "cut", "Cut selected cells", shortcut="Ctrl+X")
        btn_cut.clicked.connect(lambda: self.actionTriggered.emit("sheet_cut", None))
        clip_bot.addWidget(btn_cut)

        btn_copy = self._make_icon_btn("Copy", "copy", "Copy selected cells", shortcut="Ctrl+C")
        btn_copy.clicked.connect(lambda: self.actionTriggered.emit("sheet_copy", None))
        clip_bot.addWidget(btn_copy)

        btn_clear_cells = self._make_icon_btn(
            "Clear Cells",
            "clear_cells",
            "Clear selected cell contents",
            shortcut="Delete",
        )
        btn_clear_cells.clicked.connect(lambda: self.actionTriggered.emit("sheet_clear_cells", None))
        clip_bot.addWidget(btn_clear_cells)

        grp_clip.body_layout.addLayout(self._make_two_row_stack(clip_top, clip_bot))
        lay.addWidget(grp_clip)

        # Group 2: Font & Fill
        grp_ff = _RibbonGroup("Font & Fill", page)
        ff_top = QHBoxLayout()
        ff_top.setSpacing(3)

        self._sheet_bold_btn = self._make_btn("B", "Bold", checkable=True, bold=True, shortcut="Ctrl+B")
        self._sheet_bold_btn.setFixedSize(24, 26)
        self._sheet_bold_btn.setProperty("ribbonSize", "icon")
        self._sheet_bold_btn.clicked.connect(
            lambda checked: self.actionTriggered.emit("sheet_toggle_bold", bool(checked))
        )
        ff_top.addWidget(self._sheet_bold_btn)

        self._sheet_italic_btn = self._make_btn("I", "Italic", checkable=True, italic=True, shortcut="Ctrl+I")
        self._sheet_italic_btn.setFixedSize(24, 26)
        self._sheet_italic_btn.setProperty("ribbonSize", "icon")
        self._sheet_italic_btn.clicked.connect(
            lambda checked: self.actionTriggered.emit("sheet_toggle_italic", bool(checked))
        )
        ff_top.addWidget(self._sheet_italic_btn)

        self._sheet_underline_btn = self._make_btn(
            "U", "Underline", checkable=True, underline=True, shortcut="Ctrl+U"
        )
        self._sheet_underline_btn.setFixedSize(24, 26)
        self._sheet_underline_btn.setProperty("ribbonSize", "icon")
        self._sheet_underline_btn.clicked.connect(
            lambda checked: self.actionTriggered.emit("sheet_toggle_underline", bool(checked))
        )
        ff_top.addWidget(self._sheet_underline_btn)

        self._sheet_text_color_btn = self._make_btn(
            "A",
            "Cell Text Color — click to apply active color, or click arrow for options",
        )
        self._sheet_text_color_btn.setFixedHeight(26)
        self._sheet_text_color_btn.setIcon(
            make_color_bar_icon(self._current_sheet_text_color, fg=self._theme_fg, size=14, mode="swatch")
        )
        self._sheet_text_color_btn.setIconSize(QSize(14, 14))
        self._sheet_text_color_btn.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon)
        self._sheet_text_color_btn.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        self._sheet_text_color_btn.clicked.connect(
            lambda: self.actionTriggered.emit("sheet_text_color", self._current_sheet_text_color)
        )
        st_menu = QMenu(self._sheet_text_color_btn)
        st_menu.setToolTipsVisible(True)
        st_menu.addAction("Choose Text Color...", self._pick_sheet_text_color)
        st_menu.addAction("Automatic (Reset Color)", lambda: self.actionTriggered.emit("sheet_text_color", None))
        self._sheet_text_color_btn.setMenu(st_menu)
        ff_top.addWidget(self._sheet_text_color_btn)

        ff_bot = QHBoxLayout()
        ff_bot.setSpacing(3)

        self._sheet_fill_color_btn = self._make_btn(
            "Fill",
            "Cell Fill Color — click to apply active fill, or click arrow for colors",
        )
        self._sheet_fill_color_btn.setFixedHeight(26)
        self._sheet_fill_color_btn.setIcon(
            make_color_bar_icon(self._current_sheet_fill_color, fg=self._theme_fg, size=14, mode="highlight")
        )
        self._sheet_fill_color_btn.setIconSize(QSize(14, 14))
        self._sheet_fill_color_btn.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon)
        self._sheet_fill_color_btn.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        self._sheet_fill_color_btn.clicked.connect(
            lambda: self.actionTriggered.emit("sheet_fill_color", self._current_sheet_fill_color)
        )
        sf_menu = QMenu(self._sheet_fill_color_btn)
        sf_menu.setToolTipsVisible(True)
        for name, hex_c in _HIGHLIGHT_SWATCHES:
            act = QAction(make_color_bar_icon(hex_c, size=14, mode="swatch"), name, sf_menu)
            act.triggered.connect(lambda _chk=False, col=hex_c: self._apply_sheet_fill(col))
            sf_menu.addAction(act)
        sf_menu.addSeparator()
        sf_menu.addAction("Custom Fill Color...", self._pick_sheet_fill_color)
        sf_menu.addAction("No Fill", lambda: self.actionTriggered.emit("sheet_fill_color", None))
        self._sheet_fill_color_btn.setMenu(sf_menu)
        ff_bot.addWidget(self._sheet_fill_color_btn)

        self._sheet_clear_fmt_btn = self._make_compact_btn(
            "Clear",
            "clear_format",
            "Clear formatting on selected cells",
        )
        self._sheet_clear_fmt_btn.clicked.connect(lambda: self.actionTriggered.emit("sheet_clear_format", None))
        ff_bot.addWidget(self._sheet_clear_fmt_btn)

        grp_ff.body_layout.addLayout(self._make_two_row_stack(ff_top, ff_bot))
        lay.addWidget(grp_ff)

        # Group 3: Alignment
        grp_align = _RibbonGroup("Alignment", page, horizontal=True)
        self._sheet_align_group = QButtonGroup(self)
        self._sheet_align_group.setExclusive(True)

        self._sheet_align_left_btn = self._make_icon_btn(
            "Align Left", "align_left", "Align cell text left", checkable=True, size=(28, 26)
        )
        self._sheet_align_left_btn.clicked.connect(lambda: self.actionTriggered.emit("sheet_align_left", None))
        self._sheet_align_group.addButton(self._sheet_align_left_btn)
        grp_align.body_layout.addWidget(self._sheet_align_left_btn)

        self._sheet_align_center_btn = self._make_icon_btn(
            "Align Center", "align_center", "Center cell text", checkable=True, size=(28, 26)
        )
        self._sheet_align_center_btn.clicked.connect(lambda: self.actionTriggered.emit("sheet_align_center", None))
        self._sheet_align_group.addButton(self._sheet_align_center_btn)
        grp_align.body_layout.addWidget(self._sheet_align_center_btn)

        self._sheet_align_right_btn = self._make_icon_btn(
            "Align Right", "align_right", "Align cell text right", checkable=True, size=(28, 26)
        )
        self._sheet_align_right_btn.clicked.connect(lambda: self.actionTriggered.emit("sheet_align_right", None))
        self._sheet_align_group.addButton(self._sheet_align_right_btn)
        grp_align.body_layout.addWidget(self._sheet_align_right_btn)

        self._sheet_align_left_btn.setChecked(True)

        self._sheet_wrap_btn = self._make_compact_btn(
            "Wrap Text",
            "",
            "Wrap long text onto multiple lines in selected cells",
            checkable=True,
        )
        self._sheet_wrap_btn.clicked.connect(
            lambda checked: self.actionTriggered.emit("sheet_toggle_wrap", bool(checked))
        )
        grp_align.body_layout.addWidget(self._sheet_wrap_btn)
        lay.addWidget(grp_align)

        # Group 4: Number
        grp_num = _RibbonGroup("Number", page)
        num_top = QHBoxLayout()
        num_top.setSpacing(3)

        btn_cur = self._make_icon_btn(
            "Currency", "currency", "Format selected cells as Currency ($0.00)", size=(28, 26)
        )
        btn_cur.clicked.connect(lambda: self.actionTriggered.emit("sheet_fmt_currency", None))
        num_top.addWidget(btn_cur)

        btn_pct = self._make_icon_btn(
            "Percent", "percent", "Format selected cells as Percentage (0.0%)", size=(28, 26)
        )
        btn_pct.clicked.connect(lambda: self.actionTriggered.emit("sheet_fmt_percent", None))
        num_top.addWidget(btn_pct)

        btn_dec = self._make_icon_btn(
            "Decimals", "decimals", "Format selected cells with 2 decimal places (0.00)", size=(28, 26)
        )
        btn_dec.clicked.connect(lambda: self.actionTriggered.emit("sheet_fmt_fixed2", None))
        num_top.addWidget(btn_dec)

        num_bot = QHBoxLayout()
        num_bot.setSpacing(3)

        btn_gen = self._make_compact_btn("General", tooltip="Reset number format to General")
        btn_gen.clicked.connect(lambda: self.actionTriggered.emit("sheet_fmt_general", None))
        num_bot.addWidget(btn_gen)

        btn_dec_inc = self._make_icon_btn(
            "Increase Decimals", "dec_inc", "Increase decimal places", size=(28, 26)
        )
        btn_dec_inc.clicked.connect(lambda: self.actionTriggered.emit("sheet_dec_inc", None))
        num_bot.addWidget(btn_dec_inc)

        btn_dec_dec = self._make_icon_btn(
            "Decrease Decimals", "dec_dec", "Decrease decimal places", size=(28, 26)
        )
        btn_dec_dec.clicked.connect(lambda: self.actionTriggered.emit("sheet_dec_dec", None))
        num_bot.addWidget(btn_dec_dec)

        grp_num.body_layout.addLayout(self._make_two_row_stack(num_top, num_bot))
        lay.addWidget(grp_num)

        # Group 5: Cells
        grp_cells = _RibbonGroup("Cells", page, show_divider=False)
        cells_top = QHBoxLayout()
        cells_top.setSpacing(3)
        btn_row_add = self._make_compact_btn("+ Row", "row_add", "Insert a new row above selection")
        btn_row_add.clicked.connect(lambda: self.actionTriggered.emit("sheet_insert_row", None))
        cells_top.addWidget(btn_row_add)

        btn_row_del = self._make_compact_btn("- Row", "row_del", "Delete selected row(s)")
        btn_row_del.clicked.connect(lambda: self.actionTriggered.emit("sheet_delete_row", None))
        cells_top.addWidget(btn_row_del)

        cells_bot = QHBoxLayout()
        cells_bot.setSpacing(3)
        btn_col_add = self._make_compact_btn("+ Col", "col_add", "Insert a new column left of selection")
        btn_col_add.clicked.connect(lambda: self.actionTriggered.emit("sheet_insert_col", None))
        cells_bot.addWidget(btn_col_add)

        btn_col_del = self._make_compact_btn("- Col", "col_del", "Delete selected column(s)")
        btn_col_del.clicked.connect(lambda: self.actionTriggered.emit("sheet_delete_col", None))
        cells_bot.addWidget(btn_col_del)

        grp_cells.body_layout.addLayout(self._make_two_row_stack(cells_top, cells_bot))
        lay.addWidget(grp_cells)

        lay.addStretch(1)
        self.sheet_tabs.addTab(page, "Home")

    def _build_sheet_data_formulas_tab(self) -> None:
        page, lay = self._wrap_tab_page(self.sheet_tabs)
        tools = _RibbonGroup("Analysis", page, horizontal=True)
        chart = self._make_large_btn("Chart", "chart", "Chart a range with a header row and labels in the first column")
        chart.clicked.connect(lambda: self.actionTriggered.emit("sheet_chart", None))
        menu = QMenu(chart)
        menu.addAction("New from selection", lambda: self.actionTriggered.emit("sheet_chart", None))
        menu.addAction("Worksheet charts...", lambda: self.actionTriggered.emit("sheet_charts", None))
        chart.setMenu(menu)
        chart.setPopupMode(QToolButton.MenuButtonPopup)
        tools.body_layout.addWidget(chart)
        validate = self._make_compact_btn("Validate", "validate", "Set numeric entry limits for selected cells")
        validate.clicked.connect(lambda: self.actionTriggered.emit("sheet_validate", None))
        highlight = self._make_compact_btn("Highlight", "threshold", "Highlight values above a threshold")
        highlight.clicked.connect(lambda: self.actionTriggered.emit("sheet_highlight", None))
        tools.body_layout.addLayout(self._make_two_row_stack(validate, highlight))
        lay.addWidget(tools)

        # Group 1: Formulas
        grp_form = _RibbonGroup("Formulas", page, horizontal=True)
        btn_sum = self._make_large_btn(
            "AutoSum",
            "formula_sum",
            "Insert SUM formula for selected range",
        )
        btn_sum.clicked.connect(lambda: self.actionTriggered.emit("sheet_formula_sum", None))
        grp_form.body_layout.addWidget(btn_sum)

        form_top = QHBoxLayout()
        form_top.setSpacing(3)
        btn_avg = self._make_compact_btn("Average", "formula_fx", "Insert AVERAGE formula")
        btn_avg.clicked.connect(lambda: self.actionTriggered.emit("sheet_formula_avg", None))
        form_top.addWidget(btn_avg)

        btn_cnt = self._make_compact_btn("Count", "formula_fx", "Insert COUNT formula")
        btn_cnt.clicked.connect(lambda: self.actionTriggered.emit("sheet_formula_count", None))
        form_top.addWidget(btn_cnt)

        btn_minmax = self._make_compact_btn(
            "Min/Max ▾",
            "formula_fx",
            "Insert MIN or MAX formula",
            popup_mode=QToolButton.ToolButtonPopupMode.InstantPopup,
        )
        minmax_menu = QMenu(btn_minmax)
        minmax_menu.setToolTipsVisible(True)
        minmax_menu.addAction("Minimum (MIN)", lambda: self.actionTriggered.emit("sheet_formula_min", None))
        minmax_menu.addAction("Maximum (MAX)", lambda: self.actionTriggered.emit("sheet_formula_max", None))
        btn_minmax.setMenu(minmax_menu)
        form_top.addWidget(btn_minmax)

        btn_more_fx = self._make_compact_btn(
            "More Functions ▾",
            "formula_fx",
            "Insert a common spreadsheet function template",
            popup_mode=QToolButton.ToolButtonPopupMode.InstantPopup,
        )
        fx_menu = QMenu(btn_more_fx)
        fx_menu.setToolTipsVisible(True)
        for fn_name in ("IF", "IFERROR", "VLOOKUP", "XLOOKUP", "SUMIF", "COUNTIF", "ROUND"):
            fx_menu.addAction(
                fn_name,
                lambda _chk=False, fn=fn_name: self.actionTriggered.emit("sheet_insert_function_template", fn),
            )
        btn_more_fx.setMenu(fx_menu)

        grp_form.body_layout.addLayout(self._make_two_row_stack(form_top, btn_more_fx))
        lay.addWidget(grp_form)

        # Group 2: Sort & Find
        grp_sf = _RibbonGroup("Sort & Find", page, horizontal=True)
        btn_az = self._make_large_btn("Sort A-Z", "sort_az", "Sort active column ascending (A to Z)")
        btn_az.clicked.connect(lambda: self.actionTriggered.emit("sheet_sort_az", None))
        grp_sf.body_layout.addWidget(btn_az)

        btn_za = self._make_large_btn("Sort Z-A", "sort_za", "Sort active column descending (Z to A)")
        btn_za.clicked.connect(lambda: self.actionTriggered.emit("sheet_sort_za", None))
        grp_sf.body_layout.addWidget(btn_za)

        btn_find = self._make_compact_btn("Find", "find", "Find and replace in spreadsheet", shortcut="Ctrl+F")
        btn_find.clicked.connect(lambda: self.actionTriggered.emit("find_replace", None))

        btn_autofit = self._make_compact_btn(
            "Auto-Fit Cols", "autofit", "Auto-fit column widths to cell contents"
        )
        btn_autofit.clicked.connect(lambda: self.actionTriggered.emit("sheet_autofit_cols", None))

        grp_sf.body_layout.addLayout(self._make_two_row_stack(btn_find, btn_autofit))
        lay.addWidget(grp_sf)

        # Group 3: View & Freeze
        grp_vf = _RibbonGroup("View & Freeze", page, horizontal=True)
        self._sheet_freeze_btn = self._make_large_btn(
            "Freeze\nPanes ▾",
            "freeze_row",
            "Freeze top row, first column, or panes at selection",
            checkable=True,
            popup_mode=QToolButton.ToolButtonPopupMode.MenuButtonPopup,
        )
        self._sheet_freeze_btn.clicked.connect(
            lambda checked: self.actionTriggered.emit("sheet_freeze_top_row", bool(checked))
        )
        freeze_menu = QMenu(self._sheet_freeze_btn)
        freeze_menu.setToolTipsVisible(True)
        self._sheet_freeze_top_act = freeze_menu.addAction("Freeze Top Row")
        self._sheet_freeze_top_act.setCheckable(True)
        self._sheet_freeze_top_act.triggered.connect(
            lambda checked: self.actionTriggered.emit("sheet_freeze_top_row", bool(checked))
        )
        self._sheet_freeze_col_act = freeze_menu.addAction("Freeze First Column")
        self._sheet_freeze_col_act.setCheckable(True)
        self._sheet_freeze_col_act.triggered.connect(
            lambda checked: self.actionTriggered.emit("sheet_freeze_first_col", bool(checked))
        )
        freeze_menu.addAction(
            "Freeze Panes at Selection",
            lambda: self.actionTriggered.emit("sheet_freeze_panes", None),
        )
        freeze_menu.addSeparator()
        freeze_menu.addAction(
            "Unfreeze Panes",
            lambda: self.actionTriggered.emit("sheet_unfreeze_panes", None),
        )
        self._sheet_freeze_btn.setMenu(freeze_menu)
        grp_vf.body_layout.addWidget(self._sheet_freeze_btn)

        btn_reset_sizes = self._make_compact_btn(
            "Reset Sizes",
            "autofit",
            "Reset row heights and column widths to default",
        )
        btn_reset_sizes.clicked.connect(lambda: self.actionTriggered.emit("sheet_reset_sizes", None))

        z_row = QHBoxLayout()
        z_row.setContentsMargins(0, 0, 0, 0)
        z_row.setSpacing(2)

        btn_szout = self._make_icon_btn("Zoom Out", "zoom_out", "Zoom Out (-10%)", size=(24, 24))
        btn_szout.clicked.connect(lambda: self._step_zoom(-10))
        z_row.addWidget(btn_szout)

        self._sheet_zoom_cb = QComboBox(page)
        self._sheet_zoom_cb.setEditable(True)
        self._sheet_zoom_cb.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
        self._sheet_zoom_cb.addItems(_ZOOM_LEVELS)
        self._sheet_zoom_cb.setCurrentText("100%")
        self._sheet_zoom_cb.setFixedHeight(24)
        self._sheet_zoom_cb.setFixedWidth(74)
        self._sheet_zoom_cb.setToolTip("Spreadsheet Zoom Level — pick a preset or type 50%–200%")
        self._sheet_zoom_cb.textActivated.connect(self._on_zoom_selected)
        if self._sheet_zoom_cb.lineEdit() is not None:
            self._sheet_zoom_cb.lineEdit().setCursorPosition(0)
            self._sheet_zoom_cb.lineEdit().returnPressed.connect(
                lambda: self._on_zoom_selected(self._sheet_zoom_cb.currentText())
            )
        z_row.addWidget(self._sheet_zoom_cb)

        btn_szin = self._make_icon_btn("Zoom In", "zoom_in", "Zoom In (+10%)", size=(24, 24))
        btn_szin.clicked.connect(lambda: self._step_zoom(10))
        z_row.addWidget(btn_szin)

        grp_vf.body_layout.addLayout(self._make_two_row_stack(btn_reset_sizes, z_row))
        lay.addWidget(grp_vf)

        # Group 4: Export
        grp_exp = _RibbonGroup("Export", page, show_divider=False, horizontal=True)
        btn_md_tbl = self._make_large_btn(
            "Copy\nMarkdown",
            "md_table",
            "Copy selected cells or sheet as a Markdown table",
        )
        btn_md_tbl.clicked.connect(lambda: self.actionTriggered.emit("sheet_copy_markdown", None))
        grp_exp.body_layout.addWidget(btn_md_tbl)

        btn_xlsx = self._make_compact_btn("Save .xlsx", "export_doc", "Save spreadsheet as Excel (.xlsx)")
        btn_xlsx.clicked.connect(lambda: self.actionTriggered.emit("save_as_xlsx", None))

        btn_csv = self._make_compact_btn("Save .csv", "export_doc", "Save spreadsheet as CSV (.csv)")
        btn_csv.clicked.connect(lambda: self.actionTriggered.emit("save_as_csv", None))

        grp_exp.body_layout.addLayout(self._make_two_row_stack(btn_xlsx, btn_csv))
        lay.addWidget(grp_exp)

        lay.addStretch(1)
        self.sheet_tabs.addTab(page, "Data && Formulas")

    def _build_sheet_ai_review_tab(self) -> None:
        page, lay = self._wrap_tab_page(self.sheet_tabs)

        # Group 1: Cell Targeting
        grp_cell = _RibbonGroup("Cell Targeting", page, horizontal=True)
        self._sheet_ai_refer_btn = self._make_large_btn(
            "Refer\nin Chat",
            "ai_cell_ref",
            "Refer to selected cells in AI Chat",
        )
        self._sheet_ai_refer_btn.clicked.connect(
            lambda: self.actionTriggered.emit("sheet_ai_refer_selection", None)
        )
        grp_cell.body_layout.addWidget(self._sheet_ai_refer_btn)

        self._sheet_ai_populate_btn = self._make_compact_btn(
            "Populate Selection...",
            "ai_populate",
            "Ask AI to populate or transform selected cells",
        )
        self._sheet_ai_populate_btn.clicked.connect(
            lambda: self.actionTriggered.emit("sheet_ai_populate_selection", None)
        )

        self._sheet_ai_formula_btn = self._make_compact_btn(
            "Formula Helper...",
            "formula_fx",
            "Ask AI to write or explain a formula for selected cells",
        )
        self._sheet_ai_formula_btn.clicked.connect(
            lambda: self.actionTriggered.emit("sheet_ai_formula_selection", None)
        )

        grp_cell.body_layout.addLayout(
            self._make_two_row_stack(self._sheet_ai_populate_btn, self._sheet_ai_formula_btn)
        )
        lay.addWidget(grp_cell)

        # Group 2: AI Assistant
        grp_ai = _RibbonGroup("AI Assistant", page, horizontal=True)
        self._sheet_ai_dock_btn = self._make_large_btn(
            "AI Chat",
            "ai_chat",
            "Show / Hide AI Assistant Sidebar",
            checkable=True,
        )
        self._sheet_ai_dock_btn.clicked.connect(
            lambda checked: self.actionTriggered.emit("toggle_ai_dock", bool(checked))
        )
        grp_ai.body_layout.addWidget(self._sheet_ai_dock_btn)

        btn_ai_cfg = self._make_compact_btn(
            "AI Settings...",
            "settings",
            "Configure AI provider, model, and prompt settings",
        )
        btn_ai_cfg.clicked.connect(lambda: self.actionTriggered.emit("ai_settings", None))
        grp_ai.body_layout.addWidget(btn_ai_cfg)
        lay.addWidget(grp_ai)

        # Group 3: Voice Dictation
        grp_tts = _RibbonGroup("Voice Dictation", page, show_divider=False, horizontal=True)
        self._sheet_tts_read_sel_btn = self._make_large_btn(
            "Read\nSelection",
            "read_aloud",
            "Read selected cells aloud",
        )
        self._sheet_tts_read_sel_btn.clicked.connect(
            lambda: self.actionTriggered.emit("tts_read_selection", None)
        )
        grp_tts.body_layout.addWidget(self._sheet_tts_read_sel_btn)

        btn_read_ai = self._make_compact_btn("Read AI", "read_ai", "Read latest AI reply aloud")
        btn_read_ai.clicked.connect(lambda: self.actionTriggered.emit("tts_read_ai", None))

        tts_bot = QHBoxLayout()
        tts_bot.setSpacing(3)
        self._sheet_tts_stop_btn = self._make_compact_btn("Stop", "stop", "Stop active voice dictation")
        self._sheet_tts_stop_btn.clicked.connect(lambda: self.actionTriggered.emit("tts_stop", None))
        tts_bot.addWidget(self._sheet_tts_stop_btn)

        btn_props = self._make_compact_btn(
            "Properties...",
            "settings",
            "Configure TTS voice, cloning (.npz), speed, and device",
        )
        btn_props.clicked.connect(lambda: self.actionTriggered.emit("tts_properties", None))
        tts_bot.addWidget(btn_props)

        grp_tts.body_layout.addLayout(self._make_two_row_stack(btn_read_ai, tts_bot))
        lay.addWidget(grp_tts)

        lay.addStretch(1)
        self.sheet_tabs.addTab(page, "AI && Review")

    # ------------------------------------------------------------------ Internal Slots

    def _rebuild_export_menu(self) -> None:
        self._export_menu.clear()
        if self._mode == "spreadsheet":
            self._export_menu.addAction(
                "Save As Excel (.xlsx)...", lambda: self.actionTriggered.emit("save_as_xlsx", None)
            )
            self._export_menu.addAction(
                "Save As CSV (.csv)...", lambda: self.actionTriggered.emit("save_as_csv", None)
            )
            self._export_menu.addAction(
                "Save As TSV (.tsv)...", lambda: self.actionTriggered.emit("save_as_tsv", None)
            )
            self._export_menu.addAction(
                "Save As Markdown Sheet (.mdsheet)...",
                lambda: self.actionTriggered.emit("save_as_mdsheet", None),
            )
            self._export_menu.addSeparator()
            self._export_menu.addAction(
                "Print...", lambda: self.actionTriggered.emit("print_document", None)
            )
            self._export_menu.addAction(
                "Print Preview...", lambda: self.actionTriggered.emit("print_preview", None)
            )
            self._export_menu.addAction(
                "Export PDF...", lambda: self.actionTriggered.emit("export_pdf", None)
            )
            self._export_menu.addAction(
                "Export HTML...", lambda: self.actionTriggered.emit("export_html", None)
            )
            self._export_menu.addSeparator()
            self._export_menu.addAction(
                "Copy as Markdown Table", lambda: self.actionTriggered.emit("sheet_copy_markdown", None)
            )
            self._qa_export_btn.setToolTip(
                "Save As XLSX/CSV/TSV/MDSHEET, Print, Export PDF/HTML, or Copy Markdown Table"
            )
        else:
            self._export_menu.addAction(
                "Save As Word (.docx)...", lambda: self.actionTriggered.emit("save_as_docx", None)
            )
            self._export_menu.addAction(
                "Save As Markdown (.md)...", lambda: self.actionTriggered.emit("save_as_md", None)
            )
            self._export_menu.addSeparator()
            self._export_menu.addAction(
                "Print...", lambda: self.actionTriggered.emit("print_document", None)
            )
            self._export_menu.addAction(
                "Print Preview...", lambda: self.actionTriggered.emit("print_preview", None)
            )
            self._export_menu.addAction(
                "Export PDF...", lambda: self.actionTriggered.emit("export_pdf", None)
            )
            self._export_menu.addAction(
                "Export HTML...", lambda: self.actionTriggered.emit("export_html", None)
            )
            self._export_menu.addAction(
                "Publish Book or Reading Page...", lambda: self.actionTriggered.emit("publish_book", None)
            )
            self._qa_export_btn.setToolTip("Save, print, or publish DOCX, Markdown, PDF, HTML or EPUB")

    def set_mode(self, mode: str) -> None:
        """Switch ribbon between 'word' and 'spreadsheet' contextual tab sets."""
        norm = "spreadsheet" if str(mode or "").strip().lower() == "spreadsheet" else "word"
        self._mode = norm
        self._tab_stack.setCurrentIndex(1 if self._mode == "spreadsheet" else 0)
        self._rebuild_export_menu()
        self._apply_tooltip(
            self._qa_save_btn,
            "Save Spreadsheet" if self._mode == "spreadsheet" else "Save Document",
            "Ctrl+S",
        )
        self.set_collapsed(self._collapsed)

    def _on_tab_bar_clicked(self, _index: int) -> None:
        if self._collapsed:
            self.set_collapsed(False)

    def toggle_collapsed(self) -> None:
        self.set_collapsed(not self._collapsed)

    def set_collapsed(self, collapsed: bool) -> None:
        self._collapsed = bool(collapsed)
        collapse_name = "collapse_down" if self._collapsed else "collapse_up"
        collapse_icon = get_ribbon_icon(
            collapse_name,
            size=14,
            fg=self._theme_fg,
            accent=self._theme_accent,
            is_dark=self._is_dark,
        )
        for btn in (self._collapse_btn, self._sheet_collapse_btn):
            btn.blockSignals(True)
            btn.setChecked(self._collapsed)
            btn.setIcon(collapse_icon)
            btn.blockSignals(False)

        if self._collapsed:
            active_tabs = self.sheet_tabs if self._mode == "spreadsheet" else self.tabs
            bar_h = max(28, active_tabs.tabBar().sizeHint().height() + 2)
            self.tabs.setFixedHeight(bar_h)
            self.sheet_tabs.setFixedHeight(bar_h)
            self._tab_stack.setFixedHeight(bar_h)
        else:
            self.tabs.setFixedHeight(self._expanded_tab_height)
            self.sheet_tabs.setFixedHeight(self._expanded_tab_height)
            self._tab_stack.setFixedHeight(self._expanded_tab_height)

    def _on_font_size_selected(self, text: str) -> None:
        cleaned = (text or "").strip().lower().rstrip("pt").strip()
        if not cleaned:
            return
        try:
            pts = max(6, min(144, int(float(cleaned))))
        except ValueError:
            return
        self.commandTriggered.emit("setFontSize", {"fontSize": f"{pts}pt"})

    def _on_line_spacing_selected(self, text: str) -> None:
        try:
            val = float((text or "").strip())
        except ValueError:
            return
        self.commandTriggered.emit("setLineHeight", {"lineHeight": val})

    def _on_style_selected(self, text: str) -> None:
        label = (text or "").strip()
        if label == "Normal":
            self.commandTriggered.emit("setParagraph", None)
        elif label.startswith("Heading "):
            try:
                lvl = int(label.split()[-1])
                self.commandTriggered.emit("setHeading", {"level": lvl})
            except ValueError:
                pass

    def _pick_font_color(self) -> None:
        col = QColorDialog.getColor(QColor(self._current_font_color), self, "Select Font Color")
        if col.isValid():
            hex_c = col.name()
            self._current_font_color = hex_c
            self._color_btn.setIcon(make_color_bar_icon(hex_c, fg=self._theme_fg, size=14, mode="swatch"))
            self.commandTriggered.emit("setColor", {"color": hex_c})

    def _apply_highlight(self, hex_color: str) -> None:
        self._current_highlight_color = hex_color
        self._highlight_btn.setIcon(make_color_bar_icon(hex_color, fg=self._theme_fg, size=14, mode="highlight"))
        self.commandTriggered.emit("setHighlight", {"color": hex_color})

    def _pick_highlight_color(self) -> None:
        col = QColorDialog.getColor(QColor(self._current_highlight_color), self, "Select Highlight Color")
        if col.isValid():
            self._apply_highlight(col.name())

    def _pick_sheet_text_color(self) -> None:
        col = QColorDialog.getColor(QColor(self._current_sheet_text_color), self, "Select Cell Text Color")
        if col.isValid():
            hex_c = col.name()
            self._current_sheet_text_color = hex_c
            self._sheet_text_color_btn.setIcon(
                make_color_bar_icon(hex_c, fg=self._theme_fg, size=14, mode="swatch")
            )
            self.actionTriggered.emit("sheet_text_color", hex_c)

    def _apply_sheet_fill(self, hex_color: str) -> None:
        self._current_sheet_fill_color = hex_color
        self._sheet_fill_color_btn.setIcon(
            make_color_bar_icon(hex_color, fg=self._theme_fg, size=14, mode="highlight")
        )
        self.actionTriggered.emit("sheet_fill_color", hex_color)

    def _pick_sheet_fill_color(self) -> None:
        col = QColorDialog.getColor(QColor(self._current_sheet_fill_color), self, "Select Cell Fill Color")
        if col.isValid():
            self._apply_sheet_fill(col.name())

    def _on_zoom_selected(self, text: Optional[str] = None) -> None:
        if text is None:
            cb = (
                self._sheet_zoom_cb
                if self._mode == "spreadsheet" and hasattr(self, "_sheet_zoom_cb")
                else self._zoom_cb
            )
            raw = cb.currentText()
        else:
            raw = text
        cleaned = (raw or "").strip().rstrip("%").strip()
        try:
            pct = max(25, min(300, int(float(cleaned))))
        except ValueError:
            return
        self.syncZoom(pct)
        self.actionTriggered.emit("zoom_changed", pct)

    def _step_zoom(self, delta: int) -> None:
        cb = (
            self._sheet_zoom_cb
            if self._mode == "spreadsheet" and hasattr(self, "_sheet_zoom_cb")
            else self._zoom_cb
        )
        cur = (cb.currentText() or "100%").rstrip("%").strip()
        try:
            pct = int(float(cur))
        except ValueError:
            pct = 100
        new_pct = max(50, min(200, pct + delta))
        self.syncZoom(new_pct)
        self.actionTriggered.emit("zoom_changed", new_pct)

    def _on_columns_selected(self, index: int) -> None:
        data = self._columns_cb.itemData(index)
        try:
            cols = int(data) if data is not None else 1
        except (TypeError, ValueError):
            cols = 1
        cols = cols if cols in (1, 2, 3) else 1
        self.actionTriggered.emit("columns_changed", int(cols))

    # ------------------------------------------------------------------ Live State Sync

    def syncSelectionState(self, state: Dict[str, Any]) -> None:
        """Synchronize ribbon formatting & track changes controls without emitting signals."""
        if not isinstance(state, dict):
            return

        toggle_map = (
            (self._bold_btn, bool(state.get("bold", False))),
            (self._italic_btn, bool(state.get("italic", False))),
            (self._underline_btn, bool(state.get("underline", False))),
            (self._strike_btn, bool(state.get("strike", False))),
            (self._sup_btn, bool(state.get("superscript", False))),
            (self._sub_btn, bool(state.get("subscript", False))),
            (self._bullet_btn, bool(state.get("bulletList", False))),
            (self._ordered_btn, bool(state.get("orderedList", False))),
            (self._task_btn, bool(state.get("taskList", False))),
            (self._track_changes_btn, bool(state.get("trackChangesEnabled", False))),
            (self._home_tc_btn, bool(state.get("trackChangesEnabled", False))),
        )
        for btn, checked in toggle_map:
            if btn.isChecked() != checked:
                btn.blockSignals(True)
                try:
                    btn.setChecked(checked)
                finally:
                    btn.blockSignals(False)

        align = str(state.get("textAlign") or "left").lower()
        for key, abtn in self._align_buttons.items():
            want_chk = key == align
            if abtn.isChecked() != want_chk:
                abtn.blockSignals(True)
                try:
                    abtn.setChecked(want_chk)
                finally:
                    abtn.blockSignals(False)

        heading_lvl = int(state.get("headingLevel") or 0)
        style_label = f"Heading {heading_lvl}" if 1 <= heading_lvl <= 4 else "Normal"
        if self._style_cb.currentText() != style_label:
            self._style_cb.blockSignals(True)
            try:
                idx = self._style_cb.findText(style_label)
                if idx >= 0 and self._style_cb.currentIndex() != idx:
                    self._style_cb.setCurrentIndex(idx)
            finally:
                self._style_cb.blockSignals(False)

        raw_family = str(state.get("fontFamily") or "").strip().strip("'\"")
        primary_family = raw_family.split(",")[0].strip().strip("'\"") if raw_family else "Calibri"
        target_fam = primary_family or "Calibri"
        if self._font_family_cb.currentText() != target_fam:
            self._font_family_cb.blockSignals(True)
            try:
                self._font_family_cb.setCurrentText(target_fam)
                if self._font_family_cb.lineEdit() is not None:
                    self._font_family_cb.lineEdit().setCursorPosition(0)
            finally:
                self._font_family_cb.blockSignals(False)

        raw_size = str(state.get("fontSize") or "").strip().lower()
        num_str = raw_size.replace("pt", "").replace("px", "").strip() if raw_size else ""
        target_size = num_str or "11"
        if self._font_size_cb.currentText() != target_size:
            self._font_size_cb.blockSignals(True)
            try:
                self._font_size_cb.setCurrentText(target_size)
                if self._font_size_cb.lineEdit() is not None:
                    self._font_size_cb.lineEdit().setCursorPosition(0)
            finally:
                self._font_size_cb.blockSignals(False)

        raw_lh = state.get("lineHeight")
        lh_str = str(raw_lh).strip() if raw_lh is not None else ""
        if not lh_str:
            lh_str = "1.15"
        if self._line_spacing_cb.currentText() != lh_str:
            self._line_spacing_cb.blockSignals(True)
            try:
                idx = self._line_spacing_cb.findText(lh_str)
                if idx >= 0 and self._line_spacing_cb.currentIndex() != idx:
                    self._line_spacing_cb.setCurrentIndex(idx)
            finally:
                self._line_spacing_cb.blockSignals(False)

        if "canUndo" in state:
            can_undo = bool(state.get("canUndo"))
            if self._qa_undo_btn.isEnabled() != can_undo:
                self._qa_undo_btn.setEnabled(can_undo)
            if self._home_undo_btn.isEnabled() != can_undo:
                self._home_undo_btn.setEnabled(can_undo)
        if "canRedo" in state:
            can_redo = bool(state.get("canRedo"))
            if self._qa_redo_btn.isEnabled() != can_redo:
                self._qa_redo_btn.setEnabled(can_redo)
            if self._home_redo_btn.isEnabled() != can_redo:
                self._home_redo_btn.setEnabled(can_redo)

        if "tableStyle" in state:
            tstyle = str(state.get("tableStyle") or "").strip()
            if tstyle != self._last_table_style:
                self._last_table_style = tstyle
                self._table_style_group.blockSignals(True)
                self._table_style_group.setExclusive(False)
                try:
                    for sk, act in self._table_style_actions.items():
                        act.blockSignals(True)
                        try:
                            act.setChecked(sk == tstyle)
                        finally:
                            act.blockSignals(False)
                finally:
                    self._table_style_group.setExclusive(True)
                    self._table_style_group.blockSignals(False)

        if "viewMode" in state:
            vm = str(state["viewMode"])
            if vm != self._last_view_mode:
                self._last_view_mode = vm
                self.syncViewMode(vm)

    def syncPageSetup(self, setup: Dict[str, Any]) -> None:
        """Synchronize Layout & View tab combos from a page_setup dictionary."""
        if not isinstance(setup, dict):
            return
        size = str(setup.get("page_size") or "Letter")
        ori = "Landscape" if str(setup.get("orientation") or setup.get("page_orientation") or "").lower() == "landscape" else "Portrait"
        margin = str(setup.get("margin") or setup.get("page_margin") or "Normal")

        for cb, val in (
            (self._page_size_cb, size),
            (self._orientation_cb, ori),
            (self._margin_cb, margin),
        ):
            cb.blockSignals(True)
            try:
                idx = cb.findText(val, Qt.MatchFlag.MatchFixedString)
                if idx >= 0:
                    cb.setCurrentIndex(idx)
            finally:
                cb.blockSignals(False)

        if "columns" in setup:
            try:
                cols_val = int(setup.get("columns") or 1)
            except (TypeError, ValueError):
                cols_val = 1
            self.syncColumns(cols_val)

    def syncColumns(self, cols: int) -> None:
        """Synchronize Layout & View tab Columns dropdown without emitting signals."""
        try:
            norm = int(cols)
        except (TypeError, ValueError):
            norm = 1
        norm = norm if norm in (1, 2, 3) else 1
        self._columns_cb.blockSignals(True)
        try:
            idx = self._columns_cb.findData(norm)
            if idx >= 0:
                self._columns_cb.setCurrentIndex(idx)
        finally:
            self._columns_cb.blockSignals(False)

    def syncSpellcheck(self, enabled: bool) -> None:
        """Synchronize Review & AI tab Spellcheck toggle without emitting signals."""
        self._spellcheck_btn.blockSignals(True)
        try:
            self._spellcheck_btn.setChecked(bool(enabled))
        finally:
            self._spellcheck_btn.blockSignals(False)

    def syncRuler(self, visible: bool) -> None:
        """Synchronize Layout & View tab Ruler toggle without emitting signals."""
        self._ruler_btn.blockSignals(True)
        try:
            self._ruler_btn.setChecked(bool(visible))
        finally:
            self._ruler_btn.blockSignals(False)

    def syncZoom(self, zoom_pct: int) -> None:
        """Synchronize the Layout & View and Spreadsheet Zoom dropdowns."""
        label = f"{int(zoom_pct)}%"
        for cb in (self._zoom_cb, getattr(self, "_sheet_zoom_cb", None)):
            if cb is None:
                continue
            cb.blockSignals(True)
            try:
                idx = cb.findText(label)
                if idx >= 0:
                    cb.setCurrentIndex(idx)
                cb.setCurrentText(label)
                if cb.lineEdit() is not None:
                    cb.lineEdit().setCursorPosition(0)
            finally:
                cb.blockSignals(False)

    def syncTheme(self, is_dark: bool, theme_name: str = "", accent: str = "", fg: str = "") -> None:
        """Update theme toggle button caption, preset checks, table picker accent, and vector icon tinting."""
        self._is_dark = bool(is_dark)
        pal = THEME_PALETTES.get(theme_name)
        if fg and QColor(fg).isValid():
            self._theme_fg = fg
        elif pal is not None:
            self._theme_fg = pal["visual_fg"]
        else:
            self._theme_fg = "#e2e8f0" if self._is_dark else "#1e293b"
        if accent:
            self._theme_accent = accent
        elif pal is not None:
            self._theme_accent = pal["accent"]

        label = theme_name or ("Dark" if is_dark else "Light")
        self._qa_theme_btn.setText(f"Theme: {label}")
        self._qa_theme_btn.setMinimumWidth(0)
        self._qa_theme_btn.setMinimumWidth(self._qa_theme_btn.sizeHint().width() + 2)
        self._qa_theme_btn.updateGeometry()
        if hasattr(self, "_qa_theme_preset_actions"):
            for p_name, act in self._qa_theme_preset_actions.items():
                act.setChecked(p_name == theme_name)
        if accent and hasattr(self, "_table_picker"):
            self._table_picker.set_accent(accent)
        self._refresh_icons()

    def syncViewMode(self, mode: str) -> None:
        """Synchronize document view mode controls without emitting signals."""
        is_print = str(mode or "print").strip().lower() != "continuous"
        self._layout_view_mode_cb.blockSignals(True)
        try:
            self._layout_view_mode_cb.setCurrentIndex(0 if is_print else 1)
        finally:
            self._layout_view_mode_cb.blockSignals(False)

        self._view_mode_btn.blockSignals(True)
        try:
            self._view_mode_btn.setChecked(is_print)
        finally:
            self._view_mode_btn.blockSignals(False)

    def syncDockToggles(
        self,
        *,
        navigator: Optional[bool] = None,
        comments: Optional[bool] = None,
        ai: Optional[bool] = None,
        source_split: Optional[bool] = None,
    ) -> None:
        """Synchronize dock/split toggle button states without emitting signals."""
        pairs = (
            (self._navigator_btn, navigator),
            (self._comments_dock_btn, comments),
            (self._home_comments_btn, comments),
            (self._ai_dock_btn, ai),
            (self._qa_ai_btn, ai),
            (self._home_ai_btn, ai),
            (self._sheet_ai_dock_btn, ai),
            (self._source_split_btn, source_split),
        )
        for btn, val in pairs:
            if val is None:
                continue
            btn.blockSignals(True)
            try:
                btn.setChecked(bool(val))
            finally:
                btn.blockSignals(False)

    def syncSpreadsheetState(self, state: Dict[str, Any]) -> None:
        """Synchronize spreadsheet ribbon controls without emitting signals."""
        if not isinstance(state, dict):
            return

        if "canUndo" in state:
            can_undo = bool(state.get("canUndo"))
            self._qa_undo_btn.setEnabled(can_undo)
            self._sheet_undo_btn.setEnabled(can_undo)
        if "canRedo" in state:
            can_redo = bool(state.get("canRedo"))
            self._qa_redo_btn.setEnabled(can_redo)
            self._sheet_redo_btn.setEnabled(can_redo)

        for btn, key in (
            (self._sheet_bold_btn, "bold"),
            (self._sheet_italic_btn, "italic"),
            (self._sheet_underline_btn, "underline"),
            (self._sheet_wrap_btn, "wrap"),
            (self._sheet_freeze_btn, "freezeTopRow"),
        ):
            if key in state:
                btn.blockSignals(True)
                try:
                    btn.setChecked(bool(state.get(key, False)))
                finally:
                    btn.blockSignals(False)

        if "freezeTopRow" in state and hasattr(self, "_sheet_freeze_top_act"):
            self._sheet_freeze_top_act.blockSignals(True)
            try:
                self._sheet_freeze_top_act.setChecked(bool(state.get("freezeTopRow", False)))
            finally:
                self._sheet_freeze_top_act.blockSignals(False)

        if "freezeFirstCol" in state and hasattr(self, "_sheet_freeze_col_act"):
            self._sheet_freeze_col_act.blockSignals(True)
            try:
                self._sheet_freeze_col_act.setChecked(bool(state.get("freezeFirstCol", False)))
            finally:
                self._sheet_freeze_col_act.blockSignals(False)

        if "align" in state:
            align = str(state.get("align") or "left").strip().lower()
            for key, abtn in (
                ("left", self._sheet_align_left_btn),
                ("center", self._sheet_align_center_btn),
                ("right", self._sheet_align_right_btn),
            ):
                abtn.blockSignals(True)
                try:
                    abtn.setChecked(key == align)
                finally:
                    abtn.blockSignals(False)

        if "selectionLabel" in state:
            sel_label = str(state.get("selectionLabel") or "").strip()
            if sel_label:
                self._sheet_ai_refer_btn.setToolTip(f"Refer to {sel_label} in AI Chat")
                self._sheet_ai_populate_btn.setToolTip(f"Ask AI to populate or transform {sel_label}")
            else:
                self._sheet_ai_refer_btn.setToolTip("Refer to selected cells in AI Chat")
                self._sheet_ai_populate_btn.setToolTip("Ask AI to populate or transform selected cells")

    def setDictationState(self, active: bool, stage_text: str = "") -> None:
        """Update ribbon dictation indicators, tooltips, and stop-button emphasis."""
        stop_buttons = (
            self._qa_stop_btn,
            self._home_stop_btn,
            self._tts_stop_btn,
            self._sheet_tts_stop_btn,
        )
        if active:
            self._qa_read_btn.setText("Dictating...")
            if stage_text:
                for btn in (
                    self._qa_read_btn,
                    self._home_read_btn,
                    self._tts_read_sel_btn,
                    self._sheet_tts_read_sel_btn,
                ):
                    btn.setToolTip(stage_text)
            danger_col = "#f87171" if self._is_dark else "#dc2626"
            for stop_btn in stop_buttons:
                stop_btn.setStyleSheet(
                    f"QToolButton {{ color: {danger_col}; font-weight: 700; border-color: {danger_col}; }}"
                )
        else:
            self._qa_read_btn.setText("Read")
            self._qa_read_btn.setToolTip(_QA_READ_TOOLTIP)
            self._home_read_btn.setToolTip("Read selected text aloud")
            self._tts_read_sel_btn.setToolTip("Read selected text aloud")
            self._sheet_tts_read_sel_btn.setToolTip("Read selected cells aloud")
            for stop_btn in stop_buttons:
                stop_btn.setStyleSheet("")

    def setSpeakToTextState(self, state: str, stage_text: str = "") -> None:
        """Update Speak-to-Text ribbon indicators without emitting signals."""
        st = str(state or "idle").strip().lower()
        active = st in ("loading", "listening", "paused", "finalizing")
        for btn in (getattr(self, "_qa_stt_btn", None), getattr(self, "_stt_toggle_btn", None)):
            if btn is None:
                continue
            btn.blockSignals(True)
            btn.setChecked(active)
            btn.blockSignals(False)

        qa = getattr(self, "_qa_stt_btn", None)
        pause_btn = getattr(self, "_stt_pause_btn", None)
        if st == "listening":
            col = "#f87171" if self._is_dark else "#dc2626"
            if qa is not None:
                qa.setText("Listening...")
                qa.setToolTip(stage_text or "Listening — click to stop Speak-to-Text (Ctrl+Alt+S)")
                qa.setStyleSheet(f"QToolButton {{ color: {col}; font-weight: 700; border-color: {col}; }}")
            if pause_btn is not None:
                pause_btn.setText("Pause")
                pause_btn.setEnabled(True)
        elif st == "paused":
            col = "#fbbf24" if self._is_dark else "#b45309"
            if qa is not None:
                qa.setText("Paused")
                qa.setToolTip("Speak-to-Text paused — click to stop (Ctrl+Alt+S)")
                qa.setStyleSheet(f"QToolButton {{ color: {col}; font-weight: 700; border-color: {col}; }}")
            if pause_btn is not None:
                pause_btn.setText("Resume")
                pause_btn.setEnabled(True)
        elif st in ("loading", "finalizing"):
            col = "#60a5fa" if self._is_dark else "#2563eb"
            if qa is not None:
                qa.setText("Loading..." if st == "loading" else "Finishing...")
                qa.setToolTip(stage_text or "Preparing Speak-to-Text...")
                qa.setStyleSheet(f"QToolButton {{ color: {col}; font-weight: 700; border-color: {col}; }}")
            if pause_btn is not None:
                pause_btn.setEnabled(False)
        else:
            if qa is not None:
                qa.setText("Speak")
                qa.setToolTip("Speak-to-Text (Ctrl+Alt+S) — click to start/stop, arrow for options")
                qa.setStyleSheet("")
            if pause_btn is not None:
                pause_btn.setText("Pause / Resume")
                pause_btn.setEnabled(True)
