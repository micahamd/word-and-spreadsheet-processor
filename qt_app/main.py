"""PySide6 Desktop Shell (NoteProcessorWindow) for the MarkItDown Word & Spreadsheet Processor."""

from __future__ import annotations

import base64
import copy
import html as _html_mod
import json
import mimetypes
import os
from pathlib import Path
import re
import sys
import tempfile
from typing import Any, Dict, List, Optional, Set, Tuple

# Ensure project root is importable when running `python qt_app/main.py` directly.
_ROOT_DIR = str(Path(__file__).resolve().parent.parent)
if _ROOT_DIR not in sys.path:
    sys.path.insert(0, _ROOT_DIR)

from PySide6.QtCore import QEventLoop, QFileSystemWatcher, QPoint, Qt, QThread, QTimer, Signal
from PySide6.QtGui import QAction, QActionGroup, QColor, QDragEnterEvent, QDropEvent, QKeySequence
from PySide6.QtWebEngineCore import QWebEnginePage, QWebEngineProfile, QWebEngineSettings
from PySide6.QtWebEngineWidgets import QWebEngineView
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QColorDialog,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QFormLayout,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMenu,
    QMessageBox,
    QPlainTextEdit,
    QProgressBar,
    QProgressDialog,
    QPushButton,
    QRadioButton,
    QSlider,
    QSpinBox,
    QTableView,
    QTabWidget,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

import comments_manager
from core.ai_suggestions import (
    compute_ast_track_changes,
    compute_track_change_hunks,
    extract_ai_comment_actions,
    extract_ai_rewrite_text,
)
from core.docx_ast import DEFAULT_PAGE_SETUP, prosemirror_to_docx
from core.markdown_ast import import_any_document_to_prosemirror, prosemirror_to_markdown
from core.safe_save import save_atomic, file_stamp
from core.docx_ast import preserve_docx_text
from core.publishing import publish
from core.spellcheck import get_spell_checker
from qt_app.ai_dock import AIChatDock, AISettingsQtDialog
from qt_app.author_dialog import AuthorProfileDialog
from qt_app.command_palette import CommandEntry, CommandPaletteDialog
from qt_app.comments_dock import CommentsReviewDock
from qt_app.compare_dialog import CompareCombineDialog
from qt_app.diff_preview_dialog import AIDiffPreviewDialog
from qt_app.editor_view import EditorSchemeHandler, WordDocumentTab, register_app_scheme
from qt_app.navigator_dock import NavigatorDock
from qt_app.ribbon import _HIGHLIGHT_SWATCHES, WordRibbon
from qt_app.ribbon_icons import make_color_bar_icon
from qt_app.sheet_tools import edit_rule, show_chart, saved_charts
from qt_app.spreadsheet_view import QtSpreadsheetTab
from qt_app.theme import (
    THEME_PALETTES,
    ThemeCustomizerDialog,
    apply_palette,
    build_qt_palette,
    build_qt_stylesheet,
    build_web_theme_payload,
    is_dark_theme,
    load_app_settings,
    save_app_settings,
    toggle_theme_mode,
)
from qt_app.tts_dialog import DictationPropertiesQtDialog
from qt_app.stt_bar import SpeakToTextBar
from qt_app.stt_dialog import SpeakToTextPropertiesDialog

try:
    import export_manager

    EXPORT_MANAGER_AVAILABLE = True
except Exception:
    export_manager = None  # type: ignore[assignment]
    EXPORT_MANAGER_AVAILABLE = False

try:
    import session_manager

    SESSION_MANAGER_AVAILABLE = True
except Exception:
    session_manager = None  # type: ignore[assignment]
    SESSION_MANAGER_AVAILABLE = False

try:
    from tts_manager import (
        REVERB_TTS_AVAILABLE,
        ReverbTTSManager,
        TTSSettings,
        get_tts_manager,
    )

    TTS_AVAILABLE = True
except Exception:
    REVERB_TTS_AVAILABLE = False
    ReverbTTSManager = None  # type: ignore[assignment,misc]
    TTSSettings = None  # type: ignore[assignment,misc]

    def get_tts_manager() -> Any:
        return None

    TTS_AVAILABLE = False


_SPREADSHEET_EXTS = {".xlsx", ".xls", ".csv", ".tsv", ".mdsheet"}
_DIRECT_DOC_EXTS = {".docx", ".md", ".markdown", ".txt"}
_ALL_DOC_EXTS = _DIRECT_DOC_EXTS | {".pdf", ".epub", ".pptx", ".html", ".htm"}
_RECENT_FILES_PATH = Path.home() / ".markitdown_recent_files.json"
_ZOOM_PRESETS = ["50%", "75%", "90%", "100%", "110%", "125%", "150%", "175%", "200%"]
_TABLE_STYLE_PRESETS: Tuple[Tuple[str, str], ...] = (
    ("Modern Styled", "modern"),
    ("APA (Academic)", "apa"),
    ("Standard Word Grid", "word-grid"),
    ("Banded / Striped", "striped"),
    ("Theme Accent Header", "accent-header"),
)


def _resolve_norm_path(path: Optional[str]) -> str:
    """Resolve symlinks/relative segments and normalize case for consistent path comparisons."""
    if not path:
        return ""
    try:
        return os.path.normcase(str(Path(path).resolve()))
    except Exception:
        return os.path.normcase(os.path.abspath(path))


def _pm_block_plain_for_selection(node: Any) -> str:
    """Extract plain text from a ProseMirror block matching TipTap selection textBetween."""
    if not isinstance(node, dict):
        return ""
    ntype = node.get("type")
    if ntype == "text":
        return str(node.get("text") or "")
    if ntype == "hardBreak":
        return "\n"
    if ntype in ("mathInline", "image", "crossRef", "footnoteRef"):
        return " "
    return "".join(_pm_block_plain_for_selection(c) for c in (node.get("content") or ()))


def _extract_ast_track_changes(doc_node: Any) -> List[dict]:
    """Collect grouped insertion/deletion marks directly from a ProseMirror AST."""
    if not isinstance(doc_node, dict):
        return []
    ordered: List[dict] = []
    by_key: Dict[Tuple[str, str], dict] = {}

    def _walk(node: Any) -> None:
        if not isinstance(node, dict):
            return
        if node.get("type") == "text":
            txt = str(node.get("text") or "")
            for m in node.get("marks") or ():
                if not isinstance(m, dict):
                    continue
                mtype = m.get("type")
                if mtype not in ("insertion", "deletion"):
                    continue
                attrs = m.get("attrs") or {}
                cid = str(attrs.get("changeId") or f"{mtype}-{len(ordered) + 1}")
                key = (mtype, cid)
                existing = by_key.get(key)
                if existing is not None:
                    existing["text"] += txt
                else:
                    entry = {
                        "changeId": cid,
                        "kind": mtype,
                        "author": str(attrs.get("author") or "Reviewer"),
                        "date": str(attrs.get("date") or ""),
                        "text": txt,
                    }
                    by_key[key] = entry
                    ordered.append(entry)
            return
        for child in node.get("content") or ():
            _walk(child)

    _walk(doc_node)
    return ordered


def _ast_has_tracked_changes(doc_node: Any) -> bool:
    """Return True if ``doc_node`` contains any ``insertion`` or ``deletion`` mark."""
    return bool(_extract_ast_track_changes(doc_node))


class _DocumentImportWorker(QThread):
    """Background importer for MarkItDown-converted documents (.pdf/.pptx/.epub/.html)."""

    finishedPayload = Signal(dict)
    failedError = Signal(str)

    def __init__(self, filepath: str, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self._filepath = filepath

    def run(self) -> None:
        try:
            payload = import_any_document_to_prosemirror(self._filepath)
            self.finishedPayload.emit(payload)
        except Exception as exc:
            self.failedError.emit(str(exc))


class _TableSizeDialog(QDialog):
    """Prompt for custom table dimensions."""

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("Insert Table")
        self.setMinimumWidth(280)
        lay = QVBoxLayout(self)
        form = QFormLayout()

        self.rows_spin = QSpinBox(self)
        self.rows_spin.setRange(1, 50)
        self.rows_spin.setValue(3)
        form.addRow("Rows:", self.rows_spin)

        self.cols_spin = QSpinBox(self)
        self.cols_spin.setRange(1, 20)
        self.cols_spin.setValue(3)
        form.addRow("Columns:", self.cols_spin)

        lay.addLayout(form)
        btns = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            parent=self,
        )
        btns.accepted.connect(self.accept)
        btns.rejected.connect(self.reject)
        lay.addWidget(btns)

    def values(self) -> Tuple[int, int]:
        return int(self.rows_spin.value()), int(self.cols_spin.value())


class _MathInputDialog(QDialog):
    """Prompt for LaTeX math expression and inline vs. block display mode."""

    def __init__(self, block: bool = False, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("Insert Equation (KaTeX)")
        self.setMinimumWidth(420)
        lay = QVBoxLayout(self)

        mode_row = QHBoxLayout()
        self.inline_rb = QRadioButton("Inline ($...$)", self)
        self.block_rb = QRadioButton("Display Block ($$...$$)", self)
        self.block_rb.setChecked(bool(block))
        self.inline_rb.setChecked(not bool(block))
        mode_row.addWidget(self.inline_rb)
        mode_row.addWidget(self.block_rb)
        mode_row.addStretch(1)
        lay.addLayout(mode_row)

        lay.addWidget(QLabel("LaTeX Expression:", self))
        self.latex_edit = QPlainTextEdit(self)
        self.latex_edit.setPlaceholderText(r"e.g. E = mc^2  or  \frac{-b \pm \sqrt{b^2 - 4ac}}{2a}")
        self.latex_edit.setFixedHeight(90)
        lay.addWidget(self.latex_edit)

        btns = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            parent=self,
        )
        btns.accepted.connect(self.accept)
        btns.rejected.connect(self.reject)
        lay.addWidget(btns)

    def values(self) -> Tuple[str, bool]:
        return self.latex_edit.toPlainText().strip(), bool(self.block_rb.isChecked())


class _HyperlinkDialog(QDialog):
    """Insert or edit a document hyperlink with display text, URL, and remove option."""

    def __init__(
        self,
        href: str = "",
        text: str = "",
        parent: Optional[QWidget] = None,
    ):
        super().__init__(parent)
        self.setWindowTitle("Edit Hyperlink" if href else "Insert Hyperlink")
        self.setMinimumWidth(420)
        self.removed: bool = False

        lay = QVBoxLayout(self)
        form = QFormLayout()

        self.text_edit = QLineEdit(str(text or ""), self)
        self.text_edit.setPlaceholderText("Text to display (optional — uses URL if blank)")
        form.addRow("Display Text:", self.text_edit)

        self.url_edit = QLineEdit(str(href or ""), self)
        self.url_edit.setPlaceholderText("https://example.com, mailto:user@host, or #Heading")
        form.addRow("Address / URL:", self.url_edit)

        lay.addLayout(form)

        btns = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            parent=self,
        )
        if href:
            rm_btn = btns.addButton("Remove Link", QDialogButtonBox.ButtonRole.DestructiveRole)
            rm_btn.clicked.connect(self._on_remove_clicked)
        btns.accepted.connect(self.accept)
        btns.rejected.connect(self.reject)
        lay.addWidget(btns)

        self.url_edit.setFocus()
        if href:
            self.url_edit.selectAll()

    def _on_remove_clicked(self) -> None:
        self.removed = True
        self.accept()

    def values(self) -> Tuple[str, str, bool]:
        return self.url_edit.text().strip(), self.text_edit.text().strip(), bool(self.removed)


class _HeaderFooterDialog(QDialog):
    """Configure document header, footer, and page numbering visibility."""

    def __init__(self, page_setup: Dict[str, Any], parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("Header, Footer & Page Numbers")
        self.setMinimumWidth(420)
        lay = QVBoxLayout(self)
        form = QFormLayout()

        self.header_edit = QLineEdit(str(page_setup.get("header_text") or ""), self)
        self.header_edit.setPlaceholderText("Optional page header text...")
        form.addRow("Header Text:", self.header_edit)

        self.footer_edit = QLineEdit(str(page_setup.get("footer_text") or ""), self)
        self.footer_edit.setPlaceholderText("Optional page footer text...")
        form.addRow("Footer Text:", self.footer_edit)

        self.page_num_chk = QCheckBox("Show page numbers", self)
        self.page_num_chk.setChecked(bool(page_setup.get("show_page_numbers", True)))
        form.addRow("", self.page_num_chk)

        self.columns_combo = QComboBox(self)
        self.columns_combo.addItems(["1", "2", "3"])
        cur_cols = str(max(1, min(3, int(page_setup.get("columns") or 1))))
        col_idx = self.columns_combo.findText(cur_cols)
        if col_idx >= 0:
            self.columns_combo.setCurrentIndex(col_idx)
        form.addRow("Columns:", self.columns_combo)

        self.different_first_page_chk = QCheckBox("Different first page header/footer", self)
        self.different_first_page_chk.setChecked(bool(page_setup.get("different_first_page", False)))
        form.addRow("", self.different_first_page_chk)

        lay.addLayout(form)
        btns = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            parent=self,
        )
        btns.accepted.connect(self.accept)
        btns.rejected.connect(self.reject)
        lay.addWidget(btns)

    def values(self) -> Dict[str, Any]:
        return {
            "header_text": self.header_edit.text().strip(),
            "footer_text": self.footer_edit.text().strip(),
            "show_page_numbers": bool(self.page_num_chk.isChecked()),
            "columns": int(self.columns_combo.currentText() or 1),
            "different_first_page": bool(self.different_first_page_chk.isChecked()),
        }


class _PageSetupDialog(QDialog):
    """Configure paper size, orientation, margins, columns, and headers/footers."""

    def __init__(self, page_setup: Dict[str, Any], parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("Page Setup")
        self.setMinimumWidth(420)
        lay = QVBoxLayout(self)
        form = QFormLayout()

        self.page_size_combo = QComboBox(self)
        self.page_size_combo.addItems(["Letter", "A4", "Legal", "Executive"])
        sz = str(page_setup.get("page_size") or "Letter")
        sz_idx = self.page_size_combo.findText(sz, Qt.MatchFlag.MatchFixedString)
        if sz_idx >= 0:
            self.page_size_combo.setCurrentIndex(sz_idx)
        form.addRow("Paper Size:", self.page_size_combo)

        self.orientation_combo = QComboBox(self)
        self.orientation_combo.addItems(["Portrait", "Landscape"])
        ori = "Landscape" if str(page_setup.get("orientation") or "").lower() == "landscape" else "Portrait"
        ori_idx = self.orientation_combo.findText(ori, Qt.MatchFlag.MatchFixedString)
        if ori_idx >= 0:
            self.orientation_combo.setCurrentIndex(ori_idx)
        form.addRow("Orientation:", self.orientation_combo)

        self.margin_combo = QComboBox(self)
        self.margin_combo.addItems(["Normal", "Narrow", "Wide"])
        mgn = str(page_setup.get("margin") or "Normal")
        mgn_idx = self.margin_combo.findText(mgn, Qt.MatchFlag.MatchFixedString)
        if mgn_idx >= 0:
            self.margin_combo.setCurrentIndex(mgn_idx)
        form.addRow("Margins:", self.margin_combo)

        self.columns_combo = QComboBox(self)
        self.columns_combo.addItems(["1", "2", "3"])
        cur_cols = str(max(1, min(3, int(page_setup.get("columns") or 1))))
        col_idx = self.columns_combo.findText(cur_cols)
        if col_idx >= 0:
            self.columns_combo.setCurrentIndex(col_idx)
        form.addRow("Columns:", self.columns_combo)

        self.header_edit = QLineEdit(str(page_setup.get("header_text") or ""), self)
        self.header_edit.setPlaceholderText("Optional page header text...")
        form.addRow("Header Text:", self.header_edit)

        self.footer_edit = QLineEdit(str(page_setup.get("footer_text") or ""), self)
        self.footer_edit.setPlaceholderText("Optional page footer text...")
        form.addRow("Footer Text:", self.footer_edit)

        self.page_num_chk = QCheckBox("Show page numbers", self)
        self.page_num_chk.setChecked(bool(page_setup.get("show_page_numbers", True)))
        form.addRow("", self.page_num_chk)

        self.different_first_page_chk = QCheckBox("Different first page", self)
        self.different_first_page_chk.setChecked(bool(page_setup.get("different_first_page", False)))
        form.addRow("", self.different_first_page_chk)

        lay.addLayout(form)
        btns = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            parent=self,
        )
        btns.accepted.connect(self.accept)
        btns.rejected.connect(self.reject)
        lay.addWidget(btns)

    def values(self) -> Dict[str, Any]:
        return {
            "page_size": self.page_size_combo.currentText(),
            "orientation": self.orientation_combo.currentText().lower(),
            "margin": self.margin_combo.currentText(),
            "columns": int(self.columns_combo.currentText() or 1),
            "different_first_page": bool(self.different_first_page_chk.isChecked()),
            "header_text": self.header_edit.text().strip(),
            "footer_text": self.footer_edit.text().strip(),
            "show_page_numbers": bool(self.page_num_chk.isChecked()),
        }


class _CaptionDialog(QDialog):
    """Prompt for figure/table/equation caption label and text."""

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("Insert Caption")
        self.setMinimumWidth(380)
        lay = QVBoxLayout(self)
        form = QFormLayout()

        self.label_combo = QComboBox(self)
        self.label_combo.addItems(["Figure", "Table", "Equation"])
        form.addRow("Label:", self.label_combo)

        self.text_edit = QLineEdit(self)
        self.text_edit.setPlaceholderText("Enter caption description...")
        form.addRow("Caption:", self.text_edit)

        lay.addLayout(form)
        btns = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            parent=self,
        )
        btns.accepted.connect(self.accept)
        btns.rejected.connect(self.reject)
        lay.addWidget(btns)

    def values(self) -> Tuple[str, str]:
        return self.label_combo.currentText(), self.text_edit.text().strip()


_IMAGE_FILE_EXTS = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp", ".svg"}


def _read_image_file_as_data_uri(img_path: str) -> Tuple[str, str]:
    """Read an image file on disk and return ``(data_uri, basename)``."""
    mime, _ = mimetypes.guess_type(img_path)
    if not mime or not mime.startswith("image/"):
        mime = "image/png"
    with open(img_path, "rb") as fh:
        b64 = base64.b64encode(fh.read()).decode("ascii")
    return f"data:{mime};base64,{b64}", os.path.basename(img_path)


class NoteProcessorWindow(QMainWindow):
    """Main PySide6 Word & Spreadsheet Processor window."""

    _ttsStatusSignal = Signal(str)
    _ttsStateSignal = Signal(bool)
    _sttStateSignal = Signal(str)
    _sttStatusSignal = Signal(str)
    _sttLevelSignal = Signal(float, float)
    _sttPartialSignal = Signal(str, list)
    _sttCommitSignal = Signal(str)

    def __init__(
        self,
        settings: Optional[dict] = None,
        headless: bool = False,
    ) -> None:
        super().__init__()
        self._headless = bool(headless)
        self.settings: Dict[str, Any] = (
            dict(settings) if isinstance(settings, dict) else load_app_settings()
        )
        self._untitled_doc_seq = 0
        self._untitled_sheet_seq = 0
        self._recent_files: List[str] = self._load_recent_files()
        self._tab_outlines: Dict[int, list] = {}
        self._tab_stats: Dict[int, dict] = {}
        self._import_workers: List[_DocumentImportWorker] = []
        self._exporting_tabs: Set[int] = set()
        self._session_loaded: bool = False
        self._cli_launch_mode: bool = False
        self._theme_apply_pending: bool = False
        self._active_processes: Dict[str, str] = {}
        self._active_context_menu: Optional[QMenu] = None
        self._last_tc_state: Optional[Tuple[bool, int]] = None
        self._is_closing: bool = False
        self._file_watcher = QFileSystemWatcher(self)
        self._file_watcher.fileChanged.connect(self._on_watched_file_changed)
        self._saving_paths: Set[str] = set()
        self._pending_external_changes: Set[str] = set()
        self._prompting_external_paths: Set[str] = set()
        self._external_change_timer = QTimer(self)
        self._external_change_timer.setSingleShot(True)
        self._external_change_timer.setInterval(250)
        self._external_change_timer.timeout.connect(self._process_pending_external_changes)

        self.setWindowTitle("MarkItDown Word & Spreadsheet Processor")
        self.resize(1360, 880)
        self.setAcceptDrops(True)

        # Shared WebEngine profile with custom app:// scheme handler
        self.web_profile = QWebEngineProfile(self)
        self.scheme_handler = EditorSchemeHandler(self.web_profile)
        self.web_profile.installUrlSchemeHandler(b"app", self.scheme_handler)
        web_settings = self.web_profile.settings()
        web_settings.setAttribute(QWebEngineSettings.WebAttribute.LocalContentCanAccessFileUrls, True)
        web_settings.setAttribute(QWebEngineSettings.WebAttribute.LocalContentCanAccessRemoteUrls, True)
        web_settings.setAttribute(QWebEngineSettings.WebAttribute.JavascriptEnabled, True)
        web_settings.setAttribute(QWebEngineSettings.WebAttribute.LocalStorageEnabled, True)

        # Optional TTS Manager
        self.tts_manager: Any = get_tts_manager() if TTS_AVAILABLE else None
        self._ttsStatusSignal.connect(self._on_tts_status_ui)
        self._ttsStateSignal.connect(self._on_tts_state_ui)
        if self.tts_manager is not None:
            try:
                self.tts_manager.add_status_listener(self._on_tts_status_threadsafe)
                self.tts_manager.add_state_listener(self._on_tts_state_threadsafe)
            except Exception:
                pass

        # Lazy offline Speak-to-Text manager (Earlybird-29M)
        self._stt_manager: Any = None
        self._stt_target_kind: Optional[str] = None
        self._stt_target_word_tab: Optional[WordDocumentTab] = None
        self._sttStateSignal.connect(self._on_stt_state_ui)
        self._sttStatusSignal.connect(self._on_stt_status_ui)
        self._sttLevelSignal.connect(self._on_stt_level_ui)
        self._sttPartialSignal.connect(self._on_stt_partial_ui)
        self._sttCommitSignal.connect(self._on_stt_commit_ui)

        self._build_central_ui()
        self._build_docks()
        self._build_menu_bar()
        self._build_status_bar()
        self._wire_signals()
        self.recovery = None
        if not self._headless:
            from qt_app.recovery import Recovery
            self.recovery = Recovery(self)
        init_view_mode = str(self.settings.get("view_mode") or "print")
        self.ribbon.syncViewMode(init_view_mode)
        self._sync_status_view_mode(init_view_mode)
        if hasattr(self.ribbon, "syncRuler"):
            self.ribbon.syncRuler(bool(self.settings.get("ruler_visible", False)))
        if hasattr(self.ribbon, "syncSpellcheck"):
            self.ribbon.syncSpellcheck(bool(self.settings.get("spellcheck_enabled", True)))
        self._apply_theme_to_window(immediate=True)
        if not self._headless:
            QTimer.singleShot(2500, self._schedule_stt_prewarm)

    # ------------------------------------------------------------------ UI Setup

    def _build_central_ui(self) -> None:
        central = QWidget(self)
        self.setCentralWidget(central)
        layout = QVBoxLayout(central)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(0)

        self.ribbon = WordRibbon(central)
        layout.addWidget(self.ribbon)

        self.tab_widget = QTabWidget(central)
        self.tab_widget.setTabsClosable(True)
        self.tab_widget.setMovable(True)
        self.tab_widget.setDocumentMode(True)
        layout.addWidget(self.tab_widget, 1)

        self.stt_bar = SpeakToTextBar(central)
        self.stt_bar.pauseToggled.connect(self._stt_pause_resume)
        self.stt_bar.discardRequested.connect(self._stt_discard)
        self.stt_bar.stopRequested.connect(self._stt_stop)
        self.stt_bar.settingsRequested.connect(self._open_stt_properties)
        layout.addWidget(self.stt_bar)

    def _build_docks(self) -> None:
        self.navigator_dock = NavigatorDock(self)
        self.addDockWidget(Qt.DockWidgetArea.LeftDockWidgetArea, self.navigator_dock)
        self.navigator_dock.hide()

        author = str(self.settings.get("comment_author") or "User")
        self.comments_dock = CommentsReviewDock(self, author_name=author)
        self.addDockWidget(Qt.DockWidgetArea.RightDockWidgetArea, self.comments_dock)
        self.comments_dock.hide()

        self.ai_dock = AIChatDock(self)
        self.addDockWidget(Qt.DockWidgetArea.RightDockWidgetArea, self.ai_dock)
        self.tabifyDockWidget(self.comments_dock, self.ai_dock)
        self.ai_dock.hide()

        self.ai_dock.set_document_context_provider(self._provide_ai_context)
        self.ai_dock.live_target = lambda: self._tab_doc_key(self._current_tab())
        if hasattr(self.ai_dock, "set_document_size_provider"):
            self.ai_dock.set_document_size_provider(self._provide_ai_context_size)
        if hasattr(self.ai_dock, "set_open_tabs_provider"):
            self.ai_dock.set_open_tabs_provider(self._list_open_tabs_for_ai)
        if hasattr(self.ai_dock, "set_tab_context_provider"):
            self.ai_dock.set_tab_context_provider(self._provide_tab_context_by_key)
        self.ribbon.syncDockToggles(
            navigator=False,
            comments=False,
            ai=False,
            source_split=False,
        )

    def _build_menu_bar(self) -> None:
        mb = self.menuBar()

        # ---- File Menu ----
        file_menu = mb.addMenu("&File")
        act_new_doc = QAction("New &Document", self)
        act_new_doc.setShortcut(QKeySequence("Ctrl+N"))
        act_new_doc.triggered.connect(lambda: self.new_document_tab())
        file_menu.addAction(act_new_doc)

        act_new_sheet = QAction("New Spr&eadsheet", self)
        act_new_sheet.setShortcut(QKeySequence("Ctrl+Shift+N"))
        act_new_sheet.triggered.connect(lambda: self.new_spreadsheet_tab())
        file_menu.addAction(act_new_sheet)

        act_open = QAction("&Open...", self)
        act_open.setShortcut(QKeySequence("Ctrl+O"))
        act_open.triggered.connect(lambda: self.open_file())
        file_menu.addAction(act_open)

        self.recent_menu = file_menu.addMenu("Open &Recent")
        self._rebuild_recent_menu()

        act_reload = QAction("&Reload from Disk", self)
        act_reload.triggered.connect(self.reload_current_file)
        file_menu.addAction(act_reload)

        file_menu.addSeparator()

        act_save = QAction("&Save", self)
        act_save.setShortcut(QKeySequence("Ctrl+S"))
        act_save.triggered.connect(self.save_file)
        file_menu.addAction(act_save)

        act_save_docx = QAction("Save As &Word (.docx)...", self)
        act_save_docx.setShortcut(QKeySequence("Ctrl+Shift+S"))
        act_save_docx.triggered.connect(lambda: self.save_file_as(".docx"))
        file_menu.addAction(act_save_docx)

        act_save_md = QAction("Save As &Markdown (.md)...", self)
        act_save_md.triggered.connect(lambda: self.save_file_as(".md"))
        file_menu.addAction(act_save_md)

        file_menu.addSeparator()

        act_pdf = QAction("Export &PDF...", self)
        act_pdf.triggered.connect(self.export_pdf)
        file_menu.addAction(act_pdf)
        act_print = QAction("&Print...", self)
        act_print.setShortcut(QKeySequence("Ctrl+Shift+P"))
        act_print.triggered.connect(self.print_document)
        file_menu.addAction(act_print)
        self.preview_action = file_menu.addAction("Print Pre&view…", self.print_preview)
        self.preview_action.setShortcut(QKeySequence("Ctrl+P"))

        act_html = QAction("Export &HTML...", self)
        act_html.triggered.connect(self.export_html)
        file_menu.addAction(act_html)
        file_menu.addAction("Publish &Book or Reading Page...", self.publish_book)

        file_menu.addSeparator()

        act_compare_combine = QAction("Compare && &Combine Documents...", self)
        act_compare_combine.triggered.connect(self._open_compare_combine_dialog)
        file_menu.addAction(act_compare_combine)

        act_author_profile = QAction("Author &Profile...", self)
        act_author_profile.triggered.connect(self._open_author_profile_dialog)
        file_menu.addAction(act_author_profile)

        file_menu.addSeparator()

        act_close_tab = QAction("&Close Tab", self)
        act_close_tab.setShortcut(QKeySequence("Ctrl+W"))
        act_close_tab.triggered.connect(
            lambda: self._on_tab_close_requested(self.tab_widget.currentIndex())
        )
        file_menu.addAction(act_close_tab)

        act_exit = QAction("E&xit", self)
        act_exit.setShortcut(QKeySequence("Ctrl+Q"))
        act_exit.triggered.connect(self.close)
        file_menu.addAction(act_exit)

        # ---- Edit Menu ----
        edit_menu = mb.addMenu("&Edit")
        act_undo = QAction("&Undo", self)
        act_undo.setShortcut(QKeySequence("Ctrl+Z"))
        act_undo.triggered.connect(lambda: self._handle_command("undo", None))
        edit_menu.addAction(act_undo)

        act_redo = QAction("&Redo", self)
        act_redo.setShortcut(QKeySequence("Ctrl+Y"))
        act_redo.triggered.connect(lambda: self._handle_command("redo", None))
        edit_menu.addAction(act_redo)

        edit_menu.addSeparator()

        act_find = QAction("&Find && Replace...", self)
        act_find.setShortcut(QKeySequence("Ctrl+F"))
        act_find.triggered.connect(lambda: self._handle_action("find_replace", None))
        edit_menu.addAction(act_find)

        act_replace = QAction("&Replace...", self)
        act_replace.setShortcut(QKeySequence("Ctrl+H"))
        act_replace.triggered.connect(
            lambda: self._handle_action("find_replace", {"replace_focus": True})
        )
        edit_menu.addAction(act_replace)

        act_clear_fmt = QAction("&Clear Formatting", self)
        act_clear_fmt.triggered.connect(lambda: self._handle_command("clearFormatting", None))
        edit_menu.addAction(act_clear_fmt)

        edit_menu.addSeparator()
        act_cmd_palette = QAction("Command &Palette...", self)
        act_cmd_palette.setShortcut(QKeySequence("Ctrl+K"))
        act_cmd_palette.triggered.connect(self._open_command_palette)
        edit_menu.addAction(act_cmd_palette)

        # ---- Insert Menu ----
        insert_menu = mb.addMenu("&Insert")
        insert_menu.addAction("&Table...", lambda: self._handle_action("insert_table", None))
        tbl_style_menu = insert_menu.addMenu("Table &Style")
        for label, style_key in _TABLE_STYLE_PRESETS:
            tbl_style_menu.addAction(
                label,
                lambda _chk=False, sk=style_key: self._handle_command(
                    "setTableStyle", {"tableStyle": sk}
                ),
            )
        insert_menu.addAction("&Picture...", lambda: self._handle_action("insert_image", None))
        insert_menu.addSeparator()
        insert_menu.addAction("Page &Break", lambda: self._handle_action("insert_page_break", None))
        sec_break_menu = insert_menu.addMenu("Se&ction Break")
        sec_break_menu.addAction(
            "Next Page (&Portrait)",
            lambda: self._handle_action("insert_section_break", "portrait"),
        )
        sec_break_menu.addAction(
            "Next Page (&Landscape)",
            lambda: self._handle_action("insert_section_break", "landscape"),
        )
        insert_menu.addAction(
            "&Horizontal Rule",
            lambda: self._handle_command("setHorizontalRule", None),
        )
        insert_menu.addSeparator()
        act_link = QAction("Hyper&link...", self)
        act_link.setShortcut(QKeySequence("Ctrl+Shift+K"))
        act_link.triggered.connect(lambda: self._handle_action("insert_link", None))
        insert_menu.addAction(act_link)
        insert_menu.addAction(
            "Inline &Equation ($...$)...",
            lambda: self._handle_action("insert_math", {"block": False}),
        )
        insert_menu.addAction(
            "&Display Equation ($$...$$)...",
            lambda: self._handle_action("insert_math", {"block": True}),
        )
        insert_menu.addAction("&Caption...", lambda: self._handle_action("insert_caption", None))
        insert_menu.addAction("Cross-&Reference...", lambda: self._handle_action("insert_cross_ref", None))
        insert_menu.addAction("&Footnote...", lambda: self._handle_action("insert_footnote", None))
        insert_menu.addAction("&Endnote...", lambda: self._handle_action("insert_endnote", None))
        toc_menu = insert_menu.addMenu("Table of &Contents")
        toc_menu.addAction("Insert Table of Contents", lambda: self._handle_command("insertToc", None))
        toc_menu.addAction("Update Table of Contents", lambda: self._handle_command("updateToc", None))
        insert_menu.addSeparator()
        insert_menu.addAction(
            "Page &Setup...",
            lambda: self._handle_action("page_setup_dialog", None),
        )
        insert_menu.addAction(
            "Header, &Footer && Page Numbers...",
            lambda: self._handle_action("header_footer_dialog", None),
        )

        # ---- Review Menu ----
        review_menu = mb.addMenu("&Review")
        review_menu.addAction("New &Comment...", lambda: self._handle_action("add_comment", None))
        review_menu.addAction("&Previous Comment", lambda: self._handle_action("prev_comment", None))
        review_menu.addAction("&Next Comment", lambda: self._handle_action("next_comment", None))
        review_menu.addAction(
            "&Delete Active Comment",
            lambda: self._handle_action("delete_active_comment", None),
        )
        review_menu.addSeparator()

        self.act_track_changes = QAction("&Track Changes", self)
        self.act_track_changes.setCheckable(True)
        self.act_track_changes.triggered.connect(
            lambda checked: self._handle_action("toggle_track_changes", bool(checked))
        )
        review_menu.addAction(self.act_track_changes)

        self.act_spellcheck = QAction("&Spellcheck", self)
        self.act_spellcheck.setCheckable(True)
        self.act_spellcheck.setChecked(bool(self.settings.get("spellcheck_enabled", True)))
        self.act_spellcheck.triggered.connect(
            lambda checked: self._handle_action("toggle_spellcheck", bool(checked))
        )
        review_menu.addAction(self.act_spellcheck)

        review_menu.addSeparator()
        review_menu.addAction("&Accept Change", lambda: self._handle_action("accept_change", None))
        review_menu.addAction("&Reject Change", lambda: self._handle_action("reject_change", None))
        review_menu.addAction("Accept All Chan&ges", lambda: self._handle_action("accept_all_changes", None))
        review_menu.addAction("Reject A&ll Changes", lambda: self._handle_action("reject_all_changes", None))
        review_menu.addSeparator()

        self.act_view_comments = QAction("Comment&s && Track Changes Pane", self)
        self.act_view_comments.setCheckable(True)
        self.act_view_comments.triggered.connect(
            lambda checked: self._handle_action("toggle_comments_dock", bool(checked))
        )
        review_menu.addAction(self.act_view_comments)

        # ---- View Menu ----
        view_menu = mb.addMenu("&View")

        self.act_view_mode_print = QAction("&Print Layout (Paginated)", self)
        self.act_view_mode_print.setCheckable(True)
        self.act_view_mode_print.setToolTip(
            "Toggle between Paginated Print Layout and Continuous View"
        )
        self.act_view_mode_print.setChecked(
            str(self.settings.get("view_mode") or "print").strip().lower() != "continuous"
        )
        self.act_view_mode_print.toggled.connect(
            lambda checked: self._handle_action(
                "view_mode_changed", "print" if checked else "continuous"
            )
        )
        view_menu.addAction(self.act_view_mode_print)

        self.act_view_ruler = QAction("&Ruler", self)
        self.act_view_ruler.setCheckable(True)
        self.act_view_ruler.setChecked(bool(self.settings.get("ruler_visible", False)))
        self.act_view_ruler.triggered.connect(
            lambda checked: self._handle_action("toggle_ruler", bool(checked))
        )
        view_menu.addAction(self.act_view_ruler)
        view_menu.addSeparator()

        self.act_view_navigator = QAction("&Navigator Pane", self)
        self.act_view_navigator.setCheckable(True)
        self.act_view_navigator.triggered.connect(
            lambda checked: self._handle_action("toggle_navigator_dock", bool(checked))
        )
        view_menu.addAction(self.act_view_navigator)

        view_menu.addAction(self.act_view_comments)

        self.act_view_ai = QAction("&AI Assistant Pane", self)
        self.act_view_ai.setCheckable(True)
        self.act_view_ai.triggered.connect(
            lambda checked: self._handle_action("toggle_ai_dock", bool(checked))
        )
        view_menu.addAction(self.act_view_ai)

        self.act_source_split = QAction("&Markdown Source Split", self)
        self.act_source_split.setCheckable(True)
        self.act_source_split.triggered.connect(
            lambda checked: self._handle_action("toggle_source_split", bool(checked))
        )
        view_menu.addAction(self.act_source_split)

        view_menu.addSeparator()
        view_menu.addAction("Toggle &Light / Dark Theme", lambda: self._handle_action("toggle_theme", None))

        theme_sub = view_menu.addMenu("&Theme Preset")
        self._theme_preset_menu = theme_sub
        self._rebuild_theme_preset_menu()

        view_menu.addSeparator()
        act_zin = view_menu.addAction("Zoom &In", lambda: self._step_zoom(10))
        act_zin.setShortcuts([QKeySequence.StandardKey.ZoomIn, QKeySequence("Ctrl+=")])
        act_zout = view_menu.addAction("Zoom &Out", lambda: self._step_zoom(-10))
        act_zout.setShortcut(QKeySequence.StandardKey.ZoomOut)
        act_zreset = view_menu.addAction("Reset Zoom (&100%)", lambda: self._set_zoom(100))
        act_zreset.setShortcut(QKeySequence("Ctrl+0"))

        # ---- AI & Dictation Menu ----
        ai_menu = mb.addMenu("&AI && Dictation")
        ai_menu.addAction(
            "&Toggle AI Chat",
            lambda: self._handle_action("toggle_ai_dock", not self.ai_dock.isVisible()),
        )
        ai_menu.addAction(
            "Suggest Selection Re&write (Track Changes)",
            lambda: self._handle_action("ai_suggest_rewrite", None),
        )
        ai_menu.addAction("AI S&ettings...", lambda: self._handle_action("ai_settings", None))
        ai_menu.addSeparator()
        ai_menu.addAction("&Read Selection Aloud", lambda: self._handle_action("tts_read_selection", None))
        ai_menu.addAction("Read &Document Aloud", lambda: self._handle_action("tts_read_doc", None))
        ai_menu.addAction("Read Last &AI Reply", lambda: self._handle_action("tts_read_ai", None))
        ai_menu.addAction("&Stop Dictation", lambda: self._handle_action("tts_stop", None))
        ai_menu.addAction("Dictation &Properties...", lambda: self._handle_action("tts_properties", None))
        ai_menu.addSeparator()
        act_stt_toggle = ai_menu.addAction(
            "Start / Stop &Speak-to-Text",
            lambda: self._handle_action("stt_toggle", None),
        )
        act_stt_toggle.setShortcut(QKeySequence("Ctrl+Alt+S"))
        ai_menu.addAction(
            "Pause / Resume Speak-to-Text",
            lambda: self._handle_action("stt_pause_resume", None),
        )
        ai_menu.addAction(
            "Speak-to-Text P&roperties...",
            lambda: self._handle_action("stt_properties", None),
        )

        # ---- Help Menu ----
        help_menu = mb.addMenu("&Help")
        help_menu.addAction("Keyboard &Shortcuts", self._show_shortcuts_dialog)
        help_menu.addAction("&About", self._show_about_dialog)

    def _build_status_bar(self) -> None:
        sb = self.statusBar()
        sb.setSizeGripEnabled(True)

        # Persistent live stage indicator for long-running processes (Dictation, AI, Export)
        self.activity_pill = QWidget(self)
        self.activity_pill.setObjectName("ProcessActivityPill")
        act_lay = QHBoxLayout(self.activity_pill)
        act_lay.setContentsMargins(6, 1, 8, 1)
        act_lay.setSpacing(6)

        self.activity_progress = QProgressBar(self.activity_pill)
        self.activity_progress.setRange(0, 0)
        self.activity_progress.setTextVisible(False)
        self.activity_progress.setFixedSize(64, 11)
        act_lay.addWidget(self.activity_progress)

        self.activity_label = QLabel("", self.activity_pill)
        self.activity_label.setStyleSheet("font-weight: 600;")
        act_lay.addWidget(self.activity_label)

        self.activity_pill.setToolTip("Live status of active background tasks (Dictation, AI Assistant, Save/Export)")
        self.activity_pill.hide()
        sb.addWidget(self.activity_pill)

        self.stats_label = QLabel("Page 1 of 1 | Words: 0 | Chars: 0", self)
        self.stats_label.setToolTip("Current page and document word/character count")
        sb.addPermanentWidget(self.stats_label)

        self.view_mode_badge_btn = QPushButton("Print Layout", self)
        self.view_mode_badge_btn.setFlat(True)
        self.view_mode_badge_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.view_mode_badge_btn.setToolTip(
            "Click to switch between Paginated Print Layout and Continuous View"
        )
        self.view_mode_badge_btn.setStyleSheet(
            "QPushButton { border: 1px solid rgba(255,255,255,0.35); border-radius: 4px; "
            "padding: 1px 8px; background: transparent; } "
            "QPushButton:hover { background: rgba(255,255,255,0.14); }"
        )
        self.view_mode_badge_btn.clicked.connect(
            lambda: self._handle_action(
                "view_mode_changed",
                "continuous"
                if str(self.settings.get("view_mode") or "print").strip().lower() != "continuous"
                else "print",
            )
        )
        sb.addPermanentWidget(self.view_mode_badge_btn)

        self.format_badge_label = QLabel(".docx", self)
        self.format_badge_label.setToolTip("Active document file format")
        self.format_badge_label.setStyleSheet(
            "border: 1px solid rgba(255,255,255,0.35); border-radius: 4px; padding: 1px 6px; font-weight: 600;"
        )
        sb.addPermanentWidget(self.format_badge_label)

        self.tc_badge_label = QLabel("Track Changes: OFF", self)
        self.tc_badge_label.setToolTip("Track Changes recording status and pending revision count")
        self.tc_badge_label.setStyleSheet(
            "border: 1px solid rgba(255,255,255,0.35); border-radius: 4px; padding: 1px 6px;"
        )
        sb.addPermanentWidget(self.tc_badge_label)

        init_zoom = max(50, min(200, int(self.settings.get("zoom_pct", 100))))
        self.zoom_slider = QSlider(Qt.Orientation.Horizontal, self)
        self.zoom_slider.setRange(50, 200)
        self.zoom_slider.setSingleStep(5)
        self.zoom_slider.setPageStep(10)
        self.zoom_slider.setFixedWidth(100)
        self.zoom_slider.setValue(init_zoom)
        self.zoom_slider.setToolTip("Zoom (Document or Spreadsheet)")
        sb.addPermanentWidget(self.zoom_slider)

        self.zoom_combo = QComboBox(self)
        self.zoom_combo.setEditable(True)
        self.zoom_combo.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
        self.zoom_combo.addItems(_ZOOM_PRESETS)
        self.zoom_combo.setFixedWidth(84)
        self.zoom_combo.setToolTip("Zoom percentage — select preset or type value")
        self._sync_status_zoom_widgets(init_zoom)
        sb.addPermanentWidget(self.zoom_combo)

        self.zoom_slider.valueChanged.connect(lambda val: self._set_zoom(int(val)))
        self.zoom_combo.textActivated.connect(self._on_status_zoom_text)
        if self.zoom_combo.lineEdit() is not None:
            self.zoom_combo.lineEdit().setCursorPosition(0)
            self.zoom_combo.lineEdit().returnPressed.connect(
                lambda: self._on_status_zoom_text(self.zoom_combo.currentText())
            )

    def set_process_activity(self, key: str, active: bool, message: str = "") -> None:
        """Show or clear a persistent non-expiring status-bar activity indicator."""
        clean_key = str(key or "task").strip() or "task"
        clean_msg = str(message or "").strip()
        if active:
            self._active_processes[clean_key] = clean_msg or "Working..."
            self.activity_label.setText(self._active_processes[clean_key])
            self.activity_pill.setVisible(True)
            return

        self._active_processes.pop(clean_key, None)
        if self._active_processes:
            latest_msg = list(self._active_processes.values())[-1]
            self.activity_label.setText(latest_msg)
            self.activity_pill.setVisible(True)
        else:
            self.activity_label.setText("")
            self.activity_pill.hide()
            if clean_msg:
                self.statusBar().showMessage(clean_msg, 4000)

    def _wire_signals(self) -> None:
        self.tab_widget.currentChanged.connect(self._on_current_tab_changed)
        self.tab_widget.tabCloseRequested.connect(self._on_tab_close_requested)

        self.ribbon.commandTriggered.connect(self._handle_command)
        self.ribbon.actionTriggered.connect(self._handle_action)

        # Dock visibility <-> menu/ribbon sync
        self.navigator_dock.visibilityChanged.connect(
            lambda vis: self._sync_dock_ui_state(navigator=bool(vis))
        )
        self.comments_dock.visibilityChanged.connect(
            lambda vis: self._sync_dock_ui_state(comments=bool(vis))
        )
        self.ai_dock.visibilityChanged.connect(
            lambda vis: self._sync_dock_ui_state(ai=bool(vis))
        )
        if hasattr(self.ai_dock, "speakToTextToggled"):
            self.ai_dock.speakToTextToggled.connect(lambda: self._stt_toggle(prefer_target="ai_chat"))

        # Navigator signals
        self.navigator_dock.headingClicked.connect(self._on_navigator_heading_clicked)

        # Comments & Track Changes dock signals
        self.comments_dock.set_author_requested.connect(self._open_author_profile_dialog)
        self.comments_dock.add_comment_requested.connect(
            lambda: self._handle_action("add_comment", None)
        )
        self.comments_dock.jumpToComment.connect(self._on_jump_to_comment)
        self.comments_dock.replySubmitted.connect(self._on_comment_reply_submitted)
        self.comments_dock.resolveToggled.connect(self._on_comment_resolve_toggled)
        self.comments_dock.deleteThreadRequested.connect(self._on_comment_thread_deleted)
        self.comments_dock.deleteReplyRequested.connect(self._on_comment_reply_deleted)

        self.comments_dock.trackChangesToggled.connect(
            lambda enabled: self._handle_action("toggle_track_changes", bool(enabled))
        )
        self.comments_dock.acceptAllRequested.connect(
            lambda: self._handle_action("accept_all_changes", None)
        )
        self.comments_dock.rejectAllRequested.connect(
            lambda: self._handle_action("reject_all_changes", None)
        )
        self.comments_dock.jumpToChange.connect(self._on_jump_to_change)
        self.comments_dock.acceptChangeRequested.connect(self._on_accept_single_change)
        self.comments_dock.rejectChangeRequested.connect(self._on_reject_single_change)

        # AI dock signals
        self.ai_dock.suggestTrackChangesRequested.connect(self._on_ai_suggest_track_changes)
        self.ai_dock.insertAtCursorRequested.connect(self._on_ai_insert_at_cursor)
        self.ai_dock.applyCommentActionsRequested.connect(self._on_ai_apply_comment_actions)
        self.ai_dock.applySheetPatchRequested.connect(self._on_ai_apply_sheet_patch)
        self.ai_dock.contextHint.connect(lambda msg: self.statusBar().showMessage(msg, 8000))
        self.ai_dock.busyStateChanged.connect(
            lambda active, msg: self.set_process_activity("ai", bool(active), str(msg or ""))
        )
        self.ai_dock.assistantReplyCompleted.connect(self._on_ai_reply_auto_read)

    # ------------------------------------------------------------------ Tab Helpers

    def _current_tab(self) -> Optional[QWidget]:
        return self.tab_widget.currentWidget()

    def _current_word_tab(self) -> Optional[WordDocumentTab]:
        w = self._current_tab()
        return w if isinstance(w, WordDocumentTab) else None

    def _current_sheet_tab(self) -> Optional[QtSpreadsheetTab]:
        w = self._current_tab()
        return w if isinstance(w, QtSpreadsheetTab) else None

    def _iter_word_tabs(self) -> List[WordDocumentTab]:
        tabs: List[WordDocumentTab] = []
        for idx in range(self.tab_widget.count()):
            w = self.tab_widget.widget(idx)
            if isinstance(w, WordDocumentTab):
                tabs.append(w)
        return tabs

    def _tab_display_name(self, tab: QWidget) -> str:
        if isinstance(tab, WordDocumentTab):
            if tab.file_path:
                return os.path.basename(tab.file_path)
            return tab.tab_title or "Document"
        if isinstance(tab, QtSpreadsheetTab):
            if tab.file_path:
                return os.path.basename(tab.file_path)
            return getattr(tab, "tab_title", None) or "Sheet"
        return "Tab"

    def _tab_is_modified(self, tab: QWidget) -> bool:
        if isinstance(tab, WordDocumentTab):
            return bool(tab.is_modified or tab.source_editor.document().isModified())
        if isinstance(tab, QtSpreadsheetTab):
            return bool(tab.is_modified())
        return False

    def _refresh_tab_title(self, tab: QWidget) -> None:
        if self.recovery and not self._tab_is_modified(tab) and getattr(tab, "file_path", None):
            self.recovery.forget(tab)
        idx = self.tab_widget.indexOf(tab)
        if idx < 0:
            return
        prev_clean = self.tab_widget.tabText(idx).lstrip("*")
        name = self._tab_display_name(tab)
        dirty = self._tab_is_modified(tab)
        self.tab_widget.setTabText(idx, f"*{name}" if dirty else name)
        tip = getattr(tab, "file_path", None) or getattr(tab, "source_file_path", None) or name
        self.tab_widget.setTabToolTip(idx, str(tip))
        if idx == self.tab_widget.currentIndex():
            self.setWindowTitle(
                f"{'*' if dirty else ''}{name} — MarkItDown Word & Spreadsheet Processor"
            )
        if (
            prev_clean != name
            and hasattr(self, "ai_dock")
            and hasattr(self.ai_dock, "refresh_open_tabs")
        ):
            self.ai_dock.refresh_open_tabs()

    def _sync_dock_ui_state(
        self,
        *,
        navigator: Optional[bool] = None,
        comments: Optional[bool] = None,
        ai: Optional[bool] = None,
        source_split: Optional[bool] = None,
    ) -> None:
        self.ribbon.syncDockToggles(
            navigator=navigator,
            comments=comments,
            ai=ai,
            source_split=source_split,
        )
        if navigator is not None and hasattr(self, "act_view_navigator"):
            self.act_view_navigator.blockSignals(True)
            self.act_view_navigator.setChecked(navigator)
            self.act_view_navigator.blockSignals(False)
        if comments is not None and hasattr(self, "act_view_comments"):
            self.act_view_comments.blockSignals(True)
            self.act_view_comments.setChecked(comments)
            self.act_view_comments.blockSignals(False)
        if ai is not None and hasattr(self, "act_view_ai"):
            self.act_view_ai.blockSignals(True)
            self.act_view_ai.setChecked(ai)
            self.act_view_ai.blockSignals(False)
        if source_split is not None and hasattr(self, "act_source_split"):
            self.act_source_split.blockSignals(True)
            self.act_source_split.setChecked(source_split)
            self.act_source_split.blockSignals(False)

    def _sync_status_zoom_widgets(self, pct: int) -> None:
        clamped = max(50, min(200, int(pct)))
        self.zoom_slider.blockSignals(True)
        self.zoom_slider.setValue(clamped)
        self.zoom_slider.blockSignals(False)

        label = f"{clamped}%"
        self.zoom_combo.blockSignals(True)
        idx = self.zoom_combo.findText(label)
        if idx >= 0:
            self.zoom_combo.setCurrentIndex(idx)
        else:
            self.zoom_combo.setCurrentText(label)
        if self.zoom_combo.lineEdit() is not None:
            self.zoom_combo.lineEdit().setCursorPosition(0)
        self.zoom_combo.blockSignals(False)

    def _on_status_zoom_text(self, txt: str) -> None:
        cleaned = (txt or "").strip().rstrip("%").strip()
        try:
            self._set_zoom(int(float(cleaned)))
        except ValueError:
            pass

    def _update_tc_badge(self, enabled: bool, count: int = 0) -> None:
        self._last_tc_state = (bool(enabled), int(count))
        state_txt = "ON" if enabled else "OFF"
        suffix = f" ({count})" if count > 0 else ""
        badge_txt = f"Track Changes: {state_txt}{suffix}"
        if self.tc_badge_label.text() != badge_txt:
            self.tc_badge_label.setText(badge_txt)
        if self.act_track_changes.isChecked() != bool(enabled):
            self.act_track_changes.blockSignals(True)
            self.act_track_changes.setChecked(bool(enabled))
            self.act_track_changes.blockSignals(False)

    def _sync_status_view_mode(self, mode: str) -> None:
        is_cont = str(mode or "print").strip().lower() == "continuous"
        if hasattr(self, "view_mode_badge_btn"):
            self.view_mode_badge_btn.setText("Continuous" if is_cont else "Print Layout")
        if hasattr(self, "act_view_mode_print"):
            self.act_view_mode_print.blockSignals(True)
            self.act_view_mode_print.setChecked(not is_cont)
            self.act_view_mode_print.blockSignals(False)

    # ------------------------------------------------------------------ Document / Sheet Creation

    def new_document_tab(self, title: Optional[str] = None) -> WordDocumentTab:
        """Create and focus a blank WordDocumentTab initialized with current settings."""
        if not title:
            self._untitled_doc_seq += 1
            title = f"Document {self._untitled_doc_seq}"

        tab = WordDocumentTab(
            self.web_profile,
            parent=self,
            file_path=None,
            tab_title=title,
            default_save_ext=".docx",
        )
        self._configure_word_tab(tab)

        page_setup = {
            **copy.deepcopy(DEFAULT_PAGE_SETUP),
            "page_size": str(self.settings.get("page_size") or "Letter"),
            "margin": str(self.settings.get("page_margin") or "Normal"),
            "orientation": str(self.settings.get("page_orientation") or "portrait"),
            "columns": max(1, min(3, int(self.settings.get("columns", 1) or 1))),
            "different_first_page": bool(self.settings.get("different_first_page", False)),
            "header_text": str(self.settings.get("header_text") or ""),
            "footer_text": str(self.settings.get("footer_text") or ""),
            "show_page_numbers": bool(self.settings.get("show_page_numbers", True)),
        }
        empty_payload = {
            "doc": {"type": "doc", "content": [{"type": "paragraph"}]},
            "comments": [],
            "page_setup": page_setup,
        }
        tab.load_payload(empty_payload)

        idx = self.tab_widget.addTab(tab, title)
        self.tab_widget.setCurrentIndex(idx)
        self._refresh_tab_title(tab)
        if hasattr(self.ai_dock, "refresh_open_tabs"):
            self.ai_dock.refresh_open_tabs()
        return tab

    def new_spreadsheet_tab(self, title: Optional[str] = None) -> QtSpreadsheetTab:
        """Create and focus a blank QtSpreadsheetTab."""
        if not title:
            self._untitled_sheet_seq += 1
            title = f"Sheet {self._untitled_sheet_seq}"

        tab = QtSpreadsheetTab(self)
        tab.tab_title = title  # type: ignore[attr-defined]
        if hasattr(tab, "set_inline_toolbar_visible"):
            tab.set_inline_toolbar_visible(False)
        if hasattr(tab, "apply_theme"):
            tab.apply_theme(is_dark_theme(self.settings), accent=self._active_accent())
        self._wire_sheet_tab(tab)

        idx = self.tab_widget.addTab(tab, title)
        self.tab_widget.setCurrentIndex(idx)
        self._refresh_tab_title(tab)
        if hasattr(self.ai_dock, "refresh_open_tabs"):
            self.ai_dock.refresh_open_tabs()
        return tab

    def _configure_word_tab(self, tab: WordDocumentTab) -> None:
        tab.set_theme(build_web_theme_payload(self.settings))
        tab.set_zoom(int(self.settings.get("zoom_pct", 100)))
        tab.set_author(str(self.settings.get("comment_author") or "User"))
        tab.set_view_mode(str(self.settings.get("view_mode") or "print"))
        if hasattr(tab, "set_ruler_visible"):
            tab.set_ruler_visible(bool(self.settings.get("ruler_visible", False)))
        if hasattr(tab, "set_spellcheck_enabled"):
            tab.set_spellcheck_enabled(bool(self.settings.get("spellcheck_enabled", True)))

        tab.modifiedChanged.connect(lambda _d, t=tab: self._refresh_tab_title(t))
        tab.selectionStateChanged.connect(lambda st, t=tab: self._on_word_selection_state(t, st))
        tab.outlineUpdated.connect(lambda ol, t=tab: self._on_word_outline(t, ol))
        tab.statsUpdated.connect(lambda st, t=tab: self._on_word_stats(t, st))
        tab.trackChangesUpdated.connect(lambda ch, t=tab: self._on_word_track_changes(t, ch))
        tab.commentClicked.connect(lambda cid, t=tab: self._on_word_comment_clicked(t, cid))
        if hasattr(tab, "dictionaryWordAdded"):
            tab.dictionaryWordAdded.connect(self._on_dictionary_word_added)
        elif hasattr(tab, "dictionaryUpdated"):
            tab.dictionaryUpdated.connect(self._on_dictionary_updated)
        if hasattr(tab, "editLinkRequested"):
            tab.editLinkRequested.connect(
                lambda href, txt, t=tab: self._open_hyperlink_dialog(
                    t, prefill_href=href, prefill_text=txt
                )
            )
        tab.contextMenuRequested.connect(
            lambda pos, t=tab: self._show_word_context_menu(t, pos)
        )
        if hasattr(tab, "fileUrlsDropped"):
            tab.fileUrlsDropped.connect(self._on_file_urls_dropped)

    def _on_dictionary_word_added(self, word: str) -> None:
        cleaned = str(word or "").strip()
        if not cleaned:
            return
        for wtab in self._iter_word_tabs():
            if hasattr(wtab, "accept_dictionary_word"):
                wtab.accept_dictionary_word(cleaned)

    def _on_dictionary_updated(self) -> None:
        for wtab in self._iter_word_tabs():
            if hasattr(wtab, "recheck_spelling"):
                wtab.recheck_spelling()

    def _on_file_urls_dropped(self, paths: list) -> None:
        active_word = self._current_word_tab()
        for path in paths or []:
            if not isinstance(path, str) or not path or not os.path.isfile(path):
                continue
            ext = os.path.splitext(path)[1].lower()
            if active_word is not None and ext in _IMAGE_FILE_EXTS:
                try:
                    data_uri, basename = _read_image_file_as_data_uri(path)
                    active_word.insert_image({"src": data_uri, "alt": basename})
                    self.statusBar().showMessage(f"Inserted image: {basename}", 3000)
                except Exception as exc:
                    QMessageBox.critical(self, "Insert Image Failed", str(exc))
            else:
                self.open_file(path)

    def _wire_sheet_tab(self, tab: QtSpreadsheetTab) -> None:
        tab.modifiedChanged.connect(lambda _d, t=tab: self._refresh_tab_title(t))
        tab.selectionInfoChanged.connect(lambda info, t=tab: self._on_sheet_selection_info(t, info))

        def _sync_sheet_state(st: Optional[dict] = None) -> None:
            if self._current_sheet_tab() is tab:
                payload = dict(st) if isinstance(st, dict) else tab.get_selection_state()
                payload.setdefault("trackChangesEnabled", False)
                if hasattr(self.ribbon, "syncSpreadsheetState"):
                    self.ribbon.syncSpreadsheetState(payload)
                else:
                    self.ribbon.syncSelectionState(payload)
                if hasattr(self.ai_dock, "set_spreadsheet_selection"):
                    self.ai_dock.set_spreadsheet_selection(
                        str(payload.get("selectionLabel") or "A1"),
                        str(payload.get("selectionCoordRef") or payload.get("selectionLabel") or "A1"),
                    )

        if hasattr(tab, "selectionStateChanged"):
            tab.selectionStateChanged.connect(lambda st, t=tab: _sync_sheet_state(st))
        if hasattr(tab, "activeSheetChanged"):
            def _on_active_ws_changed(ws_name: str, t=tab) -> None:
                _sync_sheet_state(None)
                if self._current_sheet_tab() is t:
                    if hasattr(self.ai_dock, "_schedule_context_refresh"):
                        self.ai_dock._schedule_context_refresh(30)
                    if hasattr(self, "statusBar"):
                        self.statusBar().showMessage(f"Active Worksheet: {ws_name}", 2500)

            tab.activeSheetChanged.connect(_on_active_ws_changed)
        if hasattr(tab, "aiReferSelectionRequested"):
            tab.aiReferSelectionRequested.connect(
                lambda mode, ref_text, t=tab: self._handle_sheet_ai_refer(t, ref_text, mode)
            )
        if hasattr(tab, "_replace_shortcut"):
            tab._replace_shortcut.setEnabled(False)
        if hasattr(tab, "zoomChanged"):
            tab.zoomChanged.connect(lambda pct, t=tab: self._on_sheet_zoom_changed(t, pct))
        s_zoom = max(50, min(200, int(self.settings.get("sheet_zoom_pct", 100))))
        if s_zoom != 100 and hasattr(tab, "set_zoom"):
            tab.set_zoom(s_zoom)
        tab.model.sheetModified.connect(lambda: _sync_sheet_state(None))

    # ------------------------------------------------------------------ File Open / Save / Export

    def open_file(self, filepath: Optional[str] = None) -> Optional[QWidget]:
        """Open a Word, Markdown, Spreadsheet, or MarkItDown-supported file into a tab."""
        if filepath is None:
            filepath, _ = QFileDialog.getOpenFileName(
                self,
                "Open Document or Spreadsheet",
                self._default_dialog_dir(),
                "All Supported (*.docx *.md *.markdown *.txt *.xlsx *.xls *.csv *.tsv *.mdsheet *.pdf *.epub *.pptx *.html *.htm);;"
                "Word Documents (*.docx);;"
                "Markdown & Text (*.md *.markdown *.txt);;"
                "Spreadsheets (*.xlsx *.xls *.csv *.tsv *.mdsheet);;"
                "Documents via MarkItDown (*.pdf *.epub *.pptx *.html *.htm);;"
                "All Files (*.*)",
            )
            if not filepath:
                return None

        norm_target = _resolve_norm_path(filepath)
        for idx in range(self.tab_widget.count()):
            w = self.tab_widget.widget(idx)
            w_path = getattr(w, "file_path", None) or getattr(w, "source_file_path", None)
            if w_path and _resolve_norm_path(w_path) == norm_target:
                self.tab_widget.setCurrentIndex(idx)
                disk_path = getattr(w, "file_path", None)
                if (
                    disk_path
                    and os.path.isfile(disk_path)
                    and file_stamp(disk_path) != getattr(w, "saved_stamp", None)
                ):
                    dirty = self._tab_is_modified(w)
                    if not self._headless:
                        msg = (
                            f"'{self._tab_display_name(w)}' is already open with unsaved changes, "
                            "and the file on disk has changed.\n\nReload from disk and discard unsaved changes?"
                            if dirty
                            else f"'{self._tab_display_name(w)}' is already open and the file on disk has changed.\n\nReload from disk?"
                        )
                        ans = QMessageBox.question(
                            self,
                            "File Changed on Disk",
                            msg,
                            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                            QMessageBox.StandardButton.No if dirty else QMessageBox.StandardButton.Yes,
                        )
                        if ans == QMessageBox.StandardButton.Yes:
                            self.reload_tab_from_disk(w, confirm_if_dirty=False)
                return w

        if not os.path.isfile(filepath):
            if not self._headless:
                QMessageBox.warning(self, "Open File", f"File not found:\n{filepath}")
            return None

        ext = os.path.splitext(filepath)[1].lower()
        if ext in _SPREADSHEET_EXTS:
            return self._open_spreadsheet_file(filepath)

        return self._open_document_file(filepath, ext)

    def _open_spreadsheet_file(self, filepath: str) -> Optional[QtSpreadsheetTab]:
        initial_stamp = file_stamp(filepath)
        tab = QtSpreadsheetTab(self)
        tab.tab_title = os.path.basename(filepath)  # type: ignore[attr-defined]
        if hasattr(tab, "set_inline_toolbar_visible"):
            tab.set_inline_toolbar_visible(False)
        if hasattr(tab, "apply_theme"):
            tab.apply_theme(is_dark_theme(self.settings), accent=self._active_accent())
        if not tab.load_file(filepath):
            tab.deleteLater()
            return None
        tab.saved_stamp = initial_stamp if initial_stamp is not None else file_stamp(filepath)
        self._wire_sheet_tab(tab)
        idx = self.tab_widget.addTab(tab, os.path.basename(filepath))
        self.tab_widget.setCurrentIndex(idx)
        self._refresh_tab_title(tab)
        self._sync_watched_files()
        if hasattr(self.ai_dock, "refresh_open_tabs"):
            self.ai_dock.refresh_open_tabs()
        self._add_recent_file(filepath)
        self.statusBar().showMessage(f"Opened {os.path.basename(filepath)}", 4000)
        return tab

    def _open_document_file(self, filepath: str, ext: str) -> Optional[WordDocumentTab]:
        initial_stamp = file_stamp(filepath)
        payload: Optional[dict] = None
        if ext in _DIRECT_DOC_EXTS or self._headless:
            try:
                payload = import_any_document_to_prosemirror(filepath)
            except Exception as exc:
                if not self._headless:
                    QMessageBox.critical(
                        self, "Open Document Failed", f"Could not open '{os.path.basename(filepath)}':\n{exc}"
                    )
                return None
        else:
            payload = self._import_with_progress_dialog(filepath)
            if payload is None:
                return None

        is_direct = ext in _DIRECT_DOC_EXTS
        tab_file_path = filepath if is_direct else None
        default_ext = ".md" if ext in (".md", ".markdown", ".txt") else ".docx"

        tab = WordDocumentTab(
            self.web_profile,
            parent=self,
            file_path=tab_file_path,
            tab_title=os.path.basename(filepath),
            default_save_ext=default_ext,
        )
        tab.source_file_path = filepath
        tab.saved_stamp = initial_stamp if tab.file_path else None
        self._configure_word_tab(tab)
        tab.load_payload(payload)

        # Pre-seed tracked changes from AST for immediate review dock population
        ast_changes = _extract_ast_track_changes(payload.get("doc"))
        if ast_changes:
            tab._track_changes = ast_changes

        idx = self.tab_widget.addTab(tab, os.path.basename(filepath))
        self.tab_widget.setCurrentIndex(idx)
        self._refresh_tab_title(tab)
        self._sync_watched_files()
        if hasattr(self.ai_dock, "refresh_open_tabs"):
            self.ai_dock.refresh_open_tabs()
        self._add_recent_file(filepath)

        comments = list(payload.get("comments") or [])
        has_tc = bool(ast_changes)
        if comments or has_tc:
            self.comments_dock.update_comments(comments)
            self.comments_dock.update_track_changes(ast_changes)
            if has_tc and not comments:
                self.comments_dock.tabs.setCurrentIndex(1)
            else:
                self.comments_dock.tabs.setCurrentIndex(0)
            self.comments_dock.show()
            self.comments_dock.raise_()

        self.statusBar().showMessage(f"Opened {os.path.basename(filepath)}", 4000)
        return tab

    def _import_with_progress_dialog(self, filepath: str) -> Optional[dict]:
        """Run MarkItDown import on a worker thread with a non-blocking progress dialog."""
        from PySide6.QtCore import QEventLoop

        progress = QProgressDialog(
            f"Converting '{os.path.basename(filepath)}'...",
            "Cancel",
            0,
            0,
            self,
        )
        progress.setWindowTitle("Importing Document")
        progress.setWindowModality(Qt.WindowModality.WindowModal)
        progress.setMinimumDuration(200)

        worker = _DocumentImportWorker(filepath, self)
        self._import_workers.append(worker)
        result_box: Dict[str, Any] = {"payload": None, "error": None, "cancelled": False}
        loop = QEventLoop(self)

        def _on_ok(pl: dict) -> None:
            result_box["payload"] = pl
            if loop.isRunning():
                loop.quit()

        def _on_err(msg: str) -> None:
            result_box["error"] = msg
            if loop.isRunning():
                loop.quit()

        def _on_cancel() -> None:
            result_box["cancelled"] = True
            if loop.isRunning():
                loop.quit()

        worker.finishedPayload.connect(_on_ok)
        worker.failedError.connect(_on_err)
        progress.canceled.connect(_on_cancel)
        worker.finished.connect(lambda w=worker: self._cleanup_import_worker(w))

        worker.start()
        loop.exec()
        progress.close()

        if result_box["cancelled"]:
            return None
        if result_box["error"]:
            QMessageBox.critical(
                self,
                "Import Failed",
                f"Could not import '{os.path.basename(filepath)}':\n{result_box['error']}",
            )
            return None
        return result_box["payload"]

    def _cleanup_import_worker(self, worker: _DocumentImportWorker) -> None:
        if worker in self._import_workers:
            self._import_workers.remove(worker)
        worker.deleteLater()

    def _sync_watched_files(self) -> None:
        desired: Dict[str, str] = {}
        for idx in range(self.tab_widget.count()):
            w = self.tab_widget.widget(idx)
            fp = getattr(w, "file_path", None)
            if fp and os.path.isfile(fp):
                norm = _resolve_norm_path(fp)
                if norm and norm not in desired:
                    desired[norm] = fp

        current_paths = list(self._file_watcher.files())
        current_by_norm: Dict[str, List[str]] = {}
        for p in current_paths:
            current_by_norm.setdefault(_resolve_norm_path(p), []).append(p)

        to_remove = [p for norm, paths in current_by_norm.items() if norm not in desired for p in paths]
        if to_remove:
            self._file_watcher.removePaths(to_remove)

        to_add = [fp for norm, fp in desired.items() if norm not in current_by_norm]
        if to_add:
            self._file_watcher.addPaths(to_add)

    def _readd_watched_path(self, path: Optional[str]) -> None:
        if not path or not os.path.isfile(path):
            self._sync_watched_files()
            return
        norm = _resolve_norm_path(path)
        for existing in list(self._file_watcher.files()):
            if _resolve_norm_path(existing) == norm:
                self._file_watcher.removePath(existing)
        self._file_watcher.addPath(path)
        self._sync_watched_files()

    def _on_watched_file_changed(self, path: str) -> None:
        if getattr(self, "_is_closing", False):
            return
        norm = _resolve_norm_path(path)
        if not norm or norm in self._saving_paths:
            return
        self._pending_external_changes.add(norm)
        self._external_change_timer.start()

    def _process_pending_external_changes(self) -> None:
        if getattr(self, "_is_closing", False) or not self._pending_external_changes:
            return
        pending = list(self._pending_external_changes)
        self._pending_external_changes.clear()
        for norm in pending:
            if norm in self._saving_paths or norm in self._prompting_external_paths:
                continue
            matching_tabs = []
            for idx in range(self.tab_widget.count()):
                w = self.tab_widget.widget(idx)
                fp = getattr(w, "file_path", None)
                if fp and _resolve_norm_path(fp) == norm:
                    matching_tabs.append(w)
            if not matching_tabs:
                continue
            for tab in matching_tabs:
                fp = getattr(tab, "file_path", None)
                if not fp:
                    continue
                if os.path.isfile(fp):
                    self._readd_watched_path(fp)
                cur_stamp = file_stamp(fp)
                if cur_stamp == getattr(tab, "saved_stamp", None):
                    continue
                if self._headless:
                    continue
                self._prompting_external_paths.add(norm)
                try:
                    name = self._tab_display_name(tab)
                    dirty = self._tab_is_modified(tab)
                    exists_on_disk = os.path.isfile(fp)
                    box = QMessageBox(self)
                    box.setIcon(QMessageBox.Icon.Warning)
                    box.setWindowTitle("External File Modification")
                    if not exists_on_disk:
                        box.setText(f"'{name}' was moved or deleted outside the application.")
                        box.setInformativeText(
                            "Choose 'Keep Mine' to allow overwriting at this path, or 'Ignore' to warn on save."
                        )
                        btn_reload = None
                    else:
                        msg = f"'{name}' was modified outside the application."
                        if dirty:
                            msg += " You also have unsaved changes in this tab."
                        box.setText(msg)
                        box.setInformativeText(
                            "Reload from disk (discards unsaved tab edits), Keep Mine (allow overwrite), or Ignore?"
                            if dirty
                            else "Reload from disk, Keep Mine (allow overwrite), or Ignore?"
                        )
                        btn_reload = box.addButton("Reload from Disk", QMessageBox.ButtonRole.AcceptRole)
                    btn_keep = box.addButton("Keep Mine (Allow Overwrite)", QMessageBox.ButtonRole.ActionRole)
                    btn_ignore = box.addButton("Ignore", QMessageBox.ButtonRole.RejectRole)
                    box.setDefaultButton(btn_reload if (btn_reload is not None and not dirty) else btn_ignore)
                    box.exec()
                    clicked = box.clickedButton()
                    if btn_reload is not None and clicked is btn_reload:
                        self.reload_tab_from_disk(tab, confirm_if_dirty=False)
                    elif clicked is btn_keep:
                        tab.saved_stamp = file_stamp(fp)
                        self.statusBar().showMessage(f"Keeping editor version of {name}", 4000)
                finally:
                    self._prompting_external_paths.discard(norm)

    def reload_tab_from_disk(self, tab: Optional[QWidget] = None, *, confirm_if_dirty: bool = True) -> bool:
        """Reload an open Word or Spreadsheet tab from its backing file on disk."""
        target = tab if tab is not None else self._current_tab()
        if target is None:
            return False
        path = getattr(target, "file_path", None) or getattr(target, "source_file_path", None)
        if not path or not os.path.isfile(path):
            if not self._headless:
                QMessageBox.warning(
                    self,
                    "Reload from Disk",
                    "This tab has no existing file on disk to reload from.",
                )
            return False

        if confirm_if_dirty and self._tab_is_modified(target) and not self._headless:
            ans = QMessageBox.question(
                self,
                "Reload from Disk",
                f"'{self._tab_display_name(target)}' has unsaved changes.\n\n"
                "Discard unsaved changes and reload from disk?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No,
            )
            if ans != QMessageBox.StandardButton.Yes:
                return False

        if isinstance(target, QtSpreadsheetTab):
            initial_stamp = file_stamp(path)
            if not target.load_file(path):
                return False
            target.saved_stamp = initial_stamp if initial_stamp is not None else file_stamp(path)
            if self.recovery:
                self.recovery.forget(target)
            self._refresh_tab_title(target)
            self._readd_watched_path(path)
            if self._current_sheet_tab() is target:
                self._on_current_tab_changed(self.tab_widget.currentIndex())
            self.statusBar().showMessage(f"Reloaded {os.path.basename(path)}", 4000)
            return True

        if isinstance(target, WordDocumentTab):
            initial_stamp = file_stamp(path)
            ext = os.path.splitext(path)[1].lower()
            if ext in _DIRECT_DOC_EXTS or self._headless:
                try:
                    payload = import_any_document_to_prosemirror(path)
                except Exception as exc:
                    if not self._headless:
                        QMessageBox.critical(
                            self,
                            "Reload Failed",
                            f"Could not reload '{os.path.basename(path)}':\n{exc}",
                        )
                    return False
            else:
                payload = self._import_with_progress_dialog(path)
                if payload is None:
                    return False

            target.source_editor.blockSignals(True)
            target.source_editor.document().setModified(False)
            target.source_editor.blockSignals(False)
            target.docx_baseline = None
            target._capture_import = bool(target.file_path and target.file_path.lower().endswith(".docx"))
            target.load_payload(payload)
            target.saved_stamp = initial_stamp if target.file_path else None
            target.set_dirty(False)

            ast_changes = _extract_ast_track_changes(payload.get("doc"))
            target._track_changes = ast_changes
            if target.source_pane.isVisible() and target.is_ready:
                target._refresh_source_markdown()
            if self.recovery:
                self.recovery.forget(target)
            self._refresh_tab_title(target)
            self._readd_watched_path(target.file_path)
            if self._current_word_tab() is target:
                self.comments_dock.update_comments(list(payload.get("comments") or []))
                self.comments_dock.update_track_changes(ast_changes)
                self._update_tc_badge(target._track_changes_enabled, len(ast_changes))
            self.statusBar().showMessage(f"Reloaded {os.path.basename(path)}", 4000)
            return True

        return False

    def reload_current_file(self) -> bool:
        """Reload the currently active tab from disk."""
        return self.reload_tab_from_disk(self._current_tab(), confirm_if_dirty=True)

    def _changed_on_disk(self, tab, target):
        if not tab.file_path or _resolve_norm_path(target) != _resolve_norm_path(tab.file_path):
            return False
        if file_stamp(target) == getattr(tab, "saved_stamp", None):
            return False
        if not self._headless:
            QMessageBox.warning(self, "File changed on disk",
                                "Another program changed or removed this file. Use Save As to keep your edits separately.")
        return True

    def save_file(self) -> bool:
        """Save the active document or spreadsheet tab, prompting Save As if untitled."""
        sheet = self._current_sheet_tab()
        if sheet is not None:
            if sheet.file_path and not sheet.is_partial_export(sheet.file_path):
                if self._changed_on_disk(sheet, sheet.file_path):
                    return False
                norm_sheet_path = _resolve_norm_path(sheet.file_path)
                self._saving_paths.add(norm_sheet_path)
                try:
                    ok = sheet.save_file(sheet.file_path)
                finally:
                    self._saving_paths.discard(norm_sheet_path)
                    self._pending_external_changes.discard(norm_sheet_path)
                if ok:
                    sheet.saved_stamp = file_stamp(sheet.file_path)
                    self._readd_watched_path(sheet.file_path)
                    self._refresh_tab_title(sheet)
                    self._add_recent_file(sheet.file_path)
                    self.statusBar().showMessage(f"Saved {os.path.basename(sheet.file_path)}", 3000)
                return ok
            return self._save_spreadsheet_as(sheet)

        doc = self._current_word_tab()
        if doc is None:
            return False

        if not doc.file_path:
            return self.save_file_as(default_ext=doc.default_save_ext or ".docx")

        ext = os.path.splitext(doc.file_path)[1].lower()
        if ext in (".md", ".markdown", ".txt"):
            return self._write_word_tab_to_path(doc, doc.file_path, is_markdown=True)
        if ext == ".docx":
            return self._write_word_tab_to_path(doc, doc.file_path, is_markdown=False)
        return self.save_file_as(default_ext=".docx")

    def save_file_as(self, default_ext: str = ".docx") -> bool:
        """Prompt for Save As offering both Word (.docx) and Markdown (.md) formats."""
        sheet = self._current_sheet_tab()
        if sheet is not None:
            return self._save_spreadsheet_as(sheet)

        doc = self._current_word_tab()
        if doc is None:
            return False

        ext_norm = ".md" if str(default_ext).lower() in (".md", ".markdown", ".txt") else ".docx"
        if ext_norm == ".md":
            filters = "Markdown Document (*.md);;Word Document (*.docx);;Text Document (*.txt)"
            selected_filter = "Markdown Document (*.md)"
        else:
            filters = "Word Document (*.docx);;Markdown Document (*.md);;Text Document (*.txt)"
            selected_filter = "Word Document (*.docx)"

        base_hint = doc.file_path or doc.source_file_path
        if base_hint:
            stem = os.path.splitext(base_hint)[0]
            initial_path = f"{stem}{ext_norm}"
        else:
            safe_title = (doc.tab_title or "Document").strip()
            initial_path = os.path.join(self._default_dialog_dir(), f"{safe_title}{ext_norm}")

        out_path, chosen_filter = QFileDialog.getSaveFileName(
            self,
            "Save Document As",
            initial_path,
            filters,
            selected_filter,
        )
        if not out_path:
            return False

        out_ext = os.path.splitext(out_path)[1].lower()
        if not out_ext:
            out_ext = ".md" if "Markdown" in chosen_filter else (".txt" if "Text" in chosen_filter else ".docx")
            out_path += out_ext

        is_md = out_ext in (".md", ".markdown", ".txt")
        return self._write_word_tab_to_path(doc, out_path, is_markdown=is_md)

    def _serialize_word(self, tab, payload, path):
        payload["doc_author"] = self._author_profile()[0]
        if (tab.docx_baseline and tab.saved_stamp and file_stamp(tab.file_path) == tab.saved_stamp
                and preserve_docx_text(tab.file_path, tab.docx_baseline, payload, path)):
            return True
        payload["theme_accent"] = self._active_accent()
        payload["visual_font"] = self.settings.get("visual_font", "Calibri")
        payload["visual_font_size"] = self.settings.get("visual_font_size", 11)
        if not prosemirror_to_docx(payload, path):
            raise OSError("Word conversion failed.")
        return False

    def print_preview(self):
        doc = self._current_word_tab()
        sheet = None if doc is not None else self._current_sheet_tab()
        tab = doc if doc is not None else sheet
        if tab is None:
            QMessageBox.information(self, "Print Preview", "Open a document or spreadsheet to preview its pages.")
            return
        if doc is not None and doc.source_editor.document().isModified():
            QMessageBox.warning(self, "Unapplied Markdown", "Apply your Markdown changes before previewing.")
            return
        from qt_app.print_preview import preview
        preview(self, tab)

    def print_document(self) -> None:
        """Render the active Word document or spreadsheet to PDF and open the system print dialog."""
        doc = self._current_word_tab()
        sheet = None if doc is not None else self._current_sheet_tab()
        tab = doc if doc is not None else sheet
        if tab is None:
            QMessageBox.information(self, "Print", "Open a document or spreadsheet to print.")
            return
        if doc is not None and doc.source_editor.document().isModified():
            QMessageBox.warning(self, "Unapplied Markdown", "Apply your Markdown changes before printing.")
            return

        tmp_dir = tempfile.TemporaryDirectory(prefix="np_print_", ignore_cleanup_errors=True)
        tmp_pdf = os.path.join(tmp_dir.name, "print_job.pdf")
        state: Dict[str, bool] = {"done": False, "ok": False}
        loop = QEventLoop(self)

        def _on_ready(_path: str, ok: bool) -> None:
            state["done"] = True
            state["ok"] = bool(ok)
            if loop.isRunning():
                loop.quit()

        self.set_process_activity("export", True, "Preparing print job...")
        try:
            if sheet is not None:
                sheet.export_pdf(
                    tmp_pdf,
                    callback=_on_ready,
                    all_sheets=(sheet.sheet_count() > 1),
                )
            else:
                doc.export_pdf(tmp_pdf, callback=_on_ready)
            if not state["done"]:
                QTimer.singleShot(60000, loop.quit)
                loop.exec()
            self.set_process_activity("export", False, "")
            if not state["ok"] or not os.path.isfile(tmp_pdf):
                QMessageBox.warning(self, "Print Failed", "Could not prepare the document for printing.")
                return
            from qt_app.print_preview import print_pdf_file

            title = getattr(tab, "tab_title", None) or (
                os.path.basename(tab.file_path) if getattr(tab, "file_path", None) else "Document"
            )
            print_pdf_file(self, tmp_pdf, job_title=title)
        finally:
            self.set_process_activity("export", False, "")
            try:
                tmp_dir.cleanup()
            except Exception:
                pass

    def _write_word_tab_to_path(
        self,
        tab: WordDocumentTab,
        out_path: str,
        is_markdown: bool,
    ) -> bool:
        if self._changed_on_disk(tab, out_path):
            return False
        if tab.source_editor.document().isModified():
            tab.source_pane.show()
            tab.source_editor.setFocus()
            QMessageBox.warning(self, "Unapplied Markdown",
                                "Apply your Markdown changes or refresh the source before saving.")
            return False
        fmt_label = "Markdown" if is_markdown else "Word (.docx)"
        self.set_process_activity("export", True, f"Saving {fmt_label}...")
        norm_out = _resolve_norm_path(out_path)
        self._saving_paths.add(norm_out)
        try:
            payload = tab.get_payload_sync(strict=True)
            if is_markdown:
                md_text = prosemirror_to_markdown(
                    payload,
                    include_deleted=False,
                    include_comments=True,
                )
                def write_text(path):
                    with open(path, "w", encoding="utf-8") as fh:
                        fh.write(md_text)
                save_atomic(out_path, write_text, tab.protected_paths)
            else:
                preserved = False
                def write_docx(path):
                    nonlocal preserved
                    preserved = self._serialize_word(tab, payload, path)
                save_atomic(out_path, write_docx, tab.protected_paths)
            tab.saved_stamp = file_stamp(out_path)
            tab.docx_baseline = payload if not is_markdown else None
        except Exception as exc:
            self.set_process_activity("export", False, "")
            if not self._headless:
                QMessageBox.critical(self, "Save Failed", f"Could not save '{out_path}':\n{exc}")
            return False
        finally:
            self._saving_paths.discard(norm_out)
            self._pending_external_changes.discard(norm_out)

        self.set_process_activity("export", False, f"Saved {os.path.basename(out_path)}")

        old_key = tab.file_path or tab.source_file_path or f"untitled:{id(tab)}"
        tab.file_path = out_path
        tab.source_file_path = out_path
        tab.tab_title = os.path.basename(out_path)
        tab.default_save_ext = ".md" if is_markdown else ".docx"
        tab.set_dirty(False)
        self._readd_watched_path(out_path)
        self._refresh_tab_title(tab)
        self._update_format_badge(tab)
        self._add_recent_file(out_path)
        if old_key != out_path and hasattr(self.ai_dock, "migrate_document_key"):
            self.ai_dock.migrate_document_key(old_key, out_path)
        self.ai_dock.on_active_document_changed(out_path, is_spreadsheet=False)
        if not is_markdown and not preserved and old_key.lower().endswith(".docx"):
            self.statusBar().showMessage("Saved via conversion. Check complex layouts in the saved DOCX.", 9000)
        else:
            self.statusBar().showMessage(f"Saved {os.path.basename(out_path)}", 4000)
        return True

    def _save_spreadsheet_as(self, tab: QtSpreadsheetTab, default_ext: str = ".xlsx") -> bool:
        ext_norm = (default_ext or ".xlsx").lower()
        if not ext_norm.startswith("."):
            ext_norm = "." + ext_norm
        base_stem = (
            os.path.splitext(tab.file_path)[0]
            if tab.file_path
            else os.path.join(self._default_dialog_dir(), self._tab_display_name(tab))
        )
        initial = f"{base_stem}{ext_norm}"
        filter_by_ext = {
            ".xlsx": "Excel Workbook (*.xlsx)",
            ".csv": "CSV File (*.csv)",
            ".tsv": "TSV File (*.tsv)",
            ".mdsheet": "Markdown Sheet (*.mdsheet)",
        }
        selected_filter = filter_by_ext.get(ext_norm, "Excel Workbook (*.xlsx)")
        out_path, chosen = QFileDialog.getSaveFileName(
            self,
            "Save Spreadsheet As",
            initial,
            "Excel Workbook (*.xlsx);;CSV File (*.csv);;TSV File (*.tsv);;Markdown Sheet (*.mdsheet)",
            selected_filter,
        )
        if not out_path:
            return False
        if not os.path.splitext(out_path)[1]:
            if "CSV" in chosen:
                out_path += ".csv"
            elif "TSV" in chosen:
                out_path += ".tsv"
            elif "Markdown" in chosen:
                out_path += ".mdsheet"
            else:
                out_path += ".xlsx"

        if self._changed_on_disk(tab, out_path):
            return False
        if tab.is_partial_export(out_path):
            if QMessageBox.question(
                self, "Export active worksheet?",
                f"Only values and formulas from {tab.active_sheet_name()} will be exported. "
                "Save the workbook separately to keep charts, rules and other sheets. Continue?",
                QMessageBox.Yes | QMessageBox.Cancel, QMessageBox.Cancel,
            ) != QMessageBox.Yes:
                return False
            if tab.export_active_sheet(out_path):
                self.statusBar().showMessage(
                    f"Exported only {tab.active_sheet_name()}. Save the workbook as XLSX or MDSheet.", 8000
                )
            # Never authorize closing a dirty workbook after a single-sheet export.
            return False
        old_key = tab.file_path or f"sheet:{id(tab)}"
        norm_out = _resolve_norm_path(out_path)
        self._saving_paths.add(norm_out)
        try:
            ok = tab.save_file(out_path)
        finally:
            self._saving_paths.discard(norm_out)
            self._pending_external_changes.discard(norm_out)
        if ok:
            tab.saved_stamp = file_stamp(out_path)
            tab.tab_title = os.path.basename(out_path)  # type: ignore[attr-defined]
            self._readd_watched_path(out_path)
            self._refresh_tab_title(tab)
            self._update_format_badge(tab)
            self._add_recent_file(out_path)
            new_key = tab.file_path or out_path
            if old_key != new_key and hasattr(self.ai_dock, "migrate_document_key"):
                self.ai_dock.migrate_document_key(old_key, new_key)
            self.ai_dock.on_active_document_changed(new_key, is_spreadsheet=True)
            self.statusBar().showMessage(f"Saved {os.path.basename(out_path)}", 4000)
        return ok

    def export_pdf(self) -> None:
        """Export the active Word document or spreadsheet to PDF."""
        doc = self._current_word_tab()
        sheet = None if doc is not None else self._current_sheet_tab()
        if doc is None and sheet is None:
            QMessageBox.information(
                self,
                "Export PDF",
                "Open or select a document or spreadsheet tab to export PDF.",
            )
            return

        if sheet is not None:
            tab_title = getattr(sheet, "tab_title", None) or "Spreadsheet"
            initial = (
                os.path.splitext(sheet.file_path)[0] + ".pdf"
                if sheet.file_path
                else os.path.join(self._default_dialog_dir(), f"{tab_title}.pdf")
            )
            out_path, _ = QFileDialog.getSaveFileName(
                self,
                "Export PDF",
                initial,
                "PDF Document (*.pdf)",
            )
            if not out_path:
                return
            if not out_path.lower().endswith(".pdf"):
                out_path += ".pdf"

            def _on_sheet_pdf_done(finished_path: str, success: bool) -> None:
                if success:
                    self.set_process_activity(
                        "export", False, f"Exported PDF: {os.path.basename(finished_path)}"
                    )
                else:
                    self.set_process_activity("export", False, "")
                    QMessageBox.warning(
                        self, "Export PDF Failed", f"Could not write PDF to:\n{finished_path}"
                    )

            self.set_process_activity("export", True, "Exporting PDF...")
            sheet.export_pdf(
                out_path,
                callback=_on_sheet_pdf_done,
                all_sheets=(sheet.sheet_count() > 1),
            )
            return

        if doc.source_editor.document().isModified():
            QMessageBox.warning(self, "Unapplied Markdown", "Apply your Markdown changes before exporting.")
            return
        base_hint = doc.file_path or doc.source_file_path
        initial = (
            os.path.splitext(base_hint)[0] + ".pdf"
            if base_hint
            else os.path.join(self._default_dialog_dir(), f"{doc.tab_title}.pdf")
        )
        out_path, _ = QFileDialog.getSaveFileName(
            self,
            "Export PDF",
            initial,
            "PDF Document (*.pdf)",
        )
        if not out_path:
            return
        if not out_path.lower().endswith(".pdf"):
            out_path += ".pdf"

        doc_id = id(doc)

        def _on_pdf_done(finished_path: str, success: bool) -> None:
            self._exporting_tabs.discard(doc_id)
            if doc._is_closed:
                return
            if success:
                self.set_process_activity(
                    "export", False, f"Exported PDF: {os.path.basename(finished_path)}"
                )
            else:
                self.set_process_activity("export", False, "")
                QMessageBox.warning(self, "Export PDF Failed", f"Could not write PDF to:\n{finished_path}")

        self._exporting_tabs.add(doc_id)
        self.set_process_activity("export", True, "Exporting PDF...")
        doc.export_pdf(out_path, callback=_on_pdf_done)

    def publish_book(self) -> None:
        doc = self._current_word_tab()
        if doc is None:
            QMessageBox.information(self, "Publish", "Select a document to publish.")
            return
        if doc.source_editor.document().isModified():
            QMessageBox.warning(self, "Publish", "Apply or discard the Markdown edits before publishing.")
            return
        dialog = QDialog(self)
        dialog.setWindowTitle("Publish a reading copy")
        form = QFormLayout(dialog)
        title = QLineEdit(os.path.splitext(doc.tab_title)[0])
        author = QLineEdit()
        author.setText(self._author_profile()[0])
        language = QLineEdit("en")
        output = QComboBox()
        output.addItems(["EPUB 3", "Standalone HTML"])
        for label, field in (("Title", title), ("Author", author), ("Language", language), ("Format", output)):
            form.addRow(label, field)
        form.addRow(QLabel("Headings form the contents page. Comments and deleted text are omitted."))
        buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        buttons.accepted.connect(dialog.accept)
        buttons.rejected.connect(dialog.reject)
        form.addRow(buttons)
        if not dialog.exec():
            return
        epub = output.currentIndex() == 0
        ext = ".epub" if epub else ".html"
        base = doc.file_path or os.path.join(self._default_dialog_dir(), doc.tab_title)
        path, _ = QFileDialog.getSaveFileName(self, "Publish", os.path.splitext(base)[0] + ext,
                                              f"{output.currentText()} (*{ext})")
        if not path:
            return
        if not path.lower().endswith(ext):
            path += ext
        try:
            payload = doc.get_payload_sync(strict=True)
            save_atomic(path, lambda staged: publish(payload, staged, title.text(), author.text(),
                                                     language.text().strip(), epub=epub), set())
            self.statusBar().showMessage(f"Published {os.path.basename(path)}", 5000)
        except Exception as exc:
            QMessageBox.critical(self, "Publication failed", str(exc))

    def export_html(self) -> None:
        """Export the active Word document or spreadsheet to standalone HTML."""
        doc = self._current_word_tab()
        sheet = None if doc is not None else self._current_sheet_tab()
        if doc is None and sheet is None:
            QMessageBox.information(
                self,
                "Export HTML",
                "Open or select a document or spreadsheet tab to export HTML.",
            )
            return

        if sheet is not None:
            tab_title = getattr(sheet, "tab_title", None) or "Spreadsheet"
            initial = (
                os.path.splitext(sheet.file_path)[0] + ".html"
                if sheet.file_path
                else os.path.join(self._default_dialog_dir(), f"{tab_title}.html")
            )
            out_path, _ = QFileDialog.getSaveFileName(
                self,
                "Export HTML",
                initial,
                "HTML Document (*.html *.htm)",
            )
            if not out_path:
                return
            if not out_path.lower().endswith((".html", ".htm")):
                out_path += ".html"

            self.set_process_activity("export", True, "Exporting HTML...")
            try:
                sheet.export_html(out_path, all_sheets=(sheet.sheet_count() > 1))
                self.set_process_activity(
                    "export", False, f"Exported HTML: {os.path.basename(out_path)}"
                )
            except Exception as exc:
                self.set_process_activity("export", False, "")
                QMessageBox.critical(self, "Export HTML Failed", str(exc))
            return

        if doc.source_editor.document().isModified():
            QMessageBox.warning(self, "Unapplied Markdown", "Apply your Markdown changes before exporting.")
            return

        base_hint = doc.file_path or doc.source_file_path
        initial = (
            os.path.splitext(base_hint)[0] + ".html"
            if base_hint
            else os.path.join(self._default_dialog_dir(), f"{doc.tab_title}.html")
        )
        out_path, _ = QFileDialog.getSaveFileName(
            self,
            "Export HTML",
            initial,
            "HTML Document (*.html *.htm)",
        )
        if not out_path:
            return
        if not out_path.lower().endswith((".html", ".htm")):
            out_path += ".html"

        self.set_process_activity("export", True, "Exporting HTML...")
        base_dir = os.path.dirname(doc.file_path) if doc.file_path else None

        try:
            payload = doc.get_payload_sync(strict=True)
            md_text = doc.get_markdown_sync(include_deleted=False, include_comments=False, strict=True)
            if EXPORT_MANAGER_AVAILABLE and export_manager is not None:
                try:
                    save_atomic(
                        out_path,
                        lambda staged: export_manager.export_to_html(
                            md_text,
                            staged,
                            theme=self.settings,
                            base_path=base_dir,
                            page_settings=payload.get("page_setup"),
                        ),
                        set(),
                    )
                    self.set_process_activity(
                        "export", False, f"Exported HTML: {os.path.basename(out_path)}"
                    )
                    return
                except RuntimeError:
                    pass

            # Clean fallback when markdown package / export_manager is unavailable
            escaped = _html_mod.escape(md_text)
            fallback_html = (
                "<!DOCTYPE html><html><head><meta charset='utf-8'>"
                f"<title>{_html_mod.escape(doc.tab_title)}</title>"
                "<style>body{font-family:Segoe UI,sans-serif;max-width:800px;margin:40px auto;"
                "line-height:1.6;white-space:pre-wrap;}</style></head>"
                f"<body>{escaped}</body></html>"
            )
            save_atomic(
                out_path,
                lambda staged: Path(staged).write_text(fallback_html, encoding="utf-8"),
                set(),
            )
            self.set_process_activity(
                "export", False, f"Exported HTML: {os.path.basename(out_path)}"
            )
        except Exception as exc:
            self.set_process_activity("export", False, "")
            QMessageBox.critical(self, "Export HTML Failed", str(exc))

    # ------------------------------------------------------------------ Tab Lifecycle & Events

    def _on_tab_close_requested(self, index: int) -> None:
        if index < 0 or index >= self.tab_widget.count():
            return
        widget = self.tab_widget.widget(index)
        if widget is None:
            return

        if not self._headless and self._tab_is_modified(widget):
            name = self._tab_display_name(widget)
            ans = QMessageBox.question(
                self,
                "Unsaved Changes",
                f"'{name}' has unsaved changes. Save before closing?",
                QMessageBox.StandardButton.Save
                | QMessageBox.StandardButton.Discard
                | QMessageBox.StandardButton.Cancel,
                QMessageBox.StandardButton.Save,
            )
            if ans == QMessageBox.StandardButton.Cancel:
                return
            if ans == QMessageBox.StandardButton.Save:
                self.tab_widget.setCurrentIndex(index)
                if not self.save_file():
                    return

        if self.recovery:
            self.recovery.forget(widget)
        if isinstance(widget, WordDocumentTab):
            if widget is self._stt_target_word_tab and self._stt_manager is not None and self._stt_manager.is_active:
                self._stt_stop()
            self._tab_outlines.pop(id(widget), None)
            self._tab_stats.pop(id(widget), None)
            if id(widget) in self._exporting_tabs:
                self._exporting_tabs.discard(id(widget))
                if not self._exporting_tabs:
                    self.set_process_activity("export", False, "")
            widget._mark_closed()
        self.tab_widget.removeTab(index)
        self._sync_watched_files()
        if hasattr(self.ai_dock, "refresh_open_tabs"):
            self.ai_dock.refresh_open_tabs()
        widget.deleteLater()

        if self.tab_widget.count() == 0:
            self.stats_label.setText("Page 1 of 1 | Words: 0 | Chars: 0")
            self.format_badge_label.setText("—")
            self._update_tc_badge(False, 0)
            self.navigator_dock.update_outline([])
            self.navigator_dock.update_stats({})
            self.comments_dock.update_comments([])
            self.comments_dock.update_track_changes([])
            self.comments_dock.set_track_changes_enabled(False)
            if hasattr(self.comments_dock, "reset_selection_state"):
                self.comments_dock.reset_selection_state()
            self.ribbon.syncSelectionState({"trackChangesEnabled": False})
            self._sync_dock_ui_state(source_split=False)
            if hasattr(self.ribbon, "set_mode"):
                self.ribbon.set_mode("word")
            self.ai_dock.on_active_document_changed(None, is_spreadsheet=False)
            self.setWindowTitle("MarkItDown Word & Spreadsheet Processor")

    def _on_current_tab_changed(self, _index: int) -> None:
        tab = self._current_tab()
        if tab is None:
            return
        if hasattr(self.comments_dock, "reset_selection_state"):
            self.comments_dock.reset_selection_state()
        self._refresh_tab_title(tab)
        self._update_format_badge(tab)

        if isinstance(tab, WordDocumentTab):
            if hasattr(self.ribbon, "set_mode"):
                self.ribbon.set_mode("word")
            tab.flush_pending_theme()
            view_mode = str(self.settings.get("view_mode") or "print")
            tab.set_view_mode(view_mode)
            self.ribbon.syncViewMode(view_mode)
            self._sync_status_view_mode(view_mode)
            self.ribbon.syncPageSetup(tab._page_setup)
            cols = max(1, min(3, int((tab._page_setup or {}).get("columns") or 1)))
            if hasattr(self.ribbon, "syncColumns"):
                self.ribbon.syncColumns(cols)
            ruler_vis = bool(self.settings.get("ruler_visible", False))
            if hasattr(self.ribbon, "syncRuler"):
                self.ribbon.syncRuler(ruler_vis)
            spell_on = bool(self.settings.get("spellcheck_enabled", True))
            if hasattr(self.ribbon, "syncSpellcheck"):
                self.ribbon.syncSpellcheck(spell_on)
            self.settings["zoom_pct"] = int(tab._zoom_pct)
            self.ribbon.syncZoom(tab._zoom_pct)
            self._sync_status_zoom_widgets(tab._zoom_pct)
            self.ribbon.syncDockToggles(source_split=tab.source_pane.isVisible())
            self._sync_dock_ui_state(source_split=tab.source_pane.isVisible())
            self.navigator_dock.update_page_setup(tab._page_setup)
            self.comments_dock.update_comments(tab._comments)
            self.comments_dock.update_track_changes(tab._track_changes)
            self.comments_dock.set_track_changes_enabled(tab._track_changes_enabled)
            self._update_tc_badge(tab._track_changes_enabled, len(tab._track_changes))
            if isinstance(getattr(tab, "_last_selection_state", None), dict):
                self.ribbon.syncSelectionState(tab._last_selection_state)
            else:
                self.ribbon.syncSelectionState({"trackChangesEnabled": tab._track_changes_enabled})

            cached_ol = self._tab_outlines.get(id(tab), [])
            self.navigator_dock.update_outline(cached_ol)
            cached_st = self._tab_stats.get(id(tab))
            if isinstance(cached_st, dict):
                self._on_word_stats(tab, cached_st)
            else:
                self.stats_label.setText("Page 1 of 1 | Words: 0 | Chars: 0")

            doc_key = tab.file_path or tab.source_file_path or f"untitled:{id(tab)}"
            self.ai_dock.on_active_document_changed(doc_key, is_spreadsheet=False)
        elif isinstance(tab, QtSpreadsheetTab):
            if hasattr(self.ribbon, "set_mode"):
                self.ribbon.set_mode("spreadsheet")
            if hasattr(tab, "apply_theme"):
                tab.apply_theme(is_dark_theme(self.settings), accent=self._active_accent())
            if hasattr(tab, "_emit_selection_info"):
                tab._flush_selection_info()
            self._update_tc_badge(False, 0)
            self.navigator_dock.update_outline([])
            self.navigator_dock.update_stats({})
            self.comments_dock.update_comments([])
            self.comments_dock.update_track_changes([])
            self.comments_dock.set_track_changes_enabled(False)
            st_state = (
                tab.get_selection_state()
                if hasattr(tab, "get_selection_state")
                else {
                    "trackChangesEnabled": False,
                    "canUndo": tab.model.can_undo(),
                    "canRedo": tab.model.can_redo(),
                }
            )
            st_state.setdefault("trackChangesEnabled", False)
            if hasattr(self.ribbon, "syncSpreadsheetState"):
                self.ribbon.syncSpreadsheetState(st_state)
            else:
                self.ribbon.syncSelectionState(st_state)
            if hasattr(self.ai_dock, "set_spreadsheet_selection"):
                self.ai_dock.set_spreadsheet_selection(
                    str(st_state.get("selectionLabel") or "A1"),
                    str(st_state.get("selectionCoordRef") or st_state.get("selectionLabel") or "A1"),
                )
            self._sync_dock_ui_state(source_split=False)
            s_zoom = tab.zoom_pct() if hasattr(tab, "zoom_pct") else 100
            self.ribbon.syncZoom(s_zoom)
            self._sync_status_zoom_widgets(s_zoom)
            doc_key = tab.file_path or f"sheet:{id(tab)}"
            self.ai_dock.on_active_document_changed(doc_key, is_spreadsheet=True)

    def _update_format_badge(self, tab: QWidget) -> None:
        fp = getattr(tab, "file_path", None)
        if fp:
            ext = os.path.splitext(fp)[1].lower() or ".txt"
            self.format_badge_label.setText(ext)
        elif isinstance(tab, QtSpreadsheetTab):
            self.format_badge_label.setText(".xlsx")
        elif isinstance(tab, WordDocumentTab):
            self.format_badge_label.setText(tab.default_save_ext or ".docx")
        else:
            self.format_badge_label.setText("—")

    # ------------------------------------------------------------------ Word & Sheet Signal Handlers

    def _on_word_selection_state(self, tab: WordDocumentTab, state: dict) -> None:
        cur_page = state.get("currentPage") if isinstance(state, dict) else None
        total_pages = state.get("pageCount") if isinstance(state, dict) else None
        if cur_page is not None or total_pages is not None:
            cached = dict(self._tab_stats.get(id(tab)) or {})
            if total_pages is not None:
                try:
                    cached["pages"] = max(1, int(total_pages))
                except (TypeError, ValueError):
                    pass
            if cur_page is not None:
                try:
                    pages_bound = max(1, int(cached.get("pages") or 1))
                    cached["currentPage"] = max(1, min(pages_bound, int(cur_page)))
                except (TypeError, ValueError):
                    pass
            self._tab_stats[id(tab)] = cached

        if tab is not self._current_word_tab():
            return
        self.ribbon.syncSelectionState(state)
        tc_on = bool(state.get("trackChangesEnabled", tab._track_changes_enabled))
        tab._track_changes_enabled = tc_on
        tc_key = (tc_on, len(tab._track_changes))
        if tc_key != self._last_tc_state:
            self._last_tc_state = tc_key
            self.comments_dock.set_track_changes_enabled(tc_on)
            self._update_tc_badge(tc_on, len(tab._track_changes))

        if cur_page is not None or total_pages is not None:
            cached = self._tab_stats.get(id(tab)) or {}
            words = int(cached.get("words") or 0)
            chars = int(cached.get("chars") or 0)
            pages = max(1, int(cached.get("pages") or 1))
            cp = max(1, min(pages, int(cached.get("currentPage") or 1)))
            stats_txt = f"Page {cp} of {pages} | Words: {words:,} | Chars: {chars:,}"
            if self.stats_label.text() != stats_txt:
                self.stats_label.setText(stats_txt)

    def _on_word_outline(self, tab: WordDocumentTab, outline: list) -> None:
        self._tab_outlines[id(tab)] = list(outline or [])
        if tab is not self._current_word_tab():
            return
        self.navigator_dock.update_outline(outline)

    def _on_word_stats(self, tab: WordDocumentTab, stats: dict) -> None:
        prev = self._tab_stats.get(id(tab)) or {}
        merged = dict(stats or {})
        if "currentPage" not in merged and "currentPage" in prev:
            merged["currentPage"] = prev["currentPage"]
        self._tab_stats[id(tab)] = merged
        if tab is not self._current_word_tab():
            return
        words = int(merged.get("words") or 0)
        chars = int(merged.get("chars") or 0)
        pages = max(1, int(merged.get("pages") or 1))
        cur_page = max(1, min(pages, int(merged.get("currentPage") or 1)))
        stats_txt = f"Page {cur_page} of {pages} | Words: {words:,} | Chars: {chars:,}"
        if self.stats_label.text() != stats_txt:
            self.stats_label.setText(stats_txt)
        merged_stats = {**merged, **dict(tab._page_setup)}
        merged_stats["pages"] = pages
        merged_stats["currentPage"] = cur_page
        self.navigator_dock.update_stats(merged_stats)

    def _on_word_track_changes(self, tab: WordDocumentTab, changes: list) -> None:
        if tab is not self._current_word_tab():
            return
        self.comments_dock.update_track_changes(changes)
        self._update_tc_badge(tab._track_changes_enabled, len(changes or []))

    def _on_word_comment_clicked(self, tab: WordDocumentTab, comment_id: str) -> None:
        if tab is not self._current_word_tab():
            return
        self.comments_dock.show()
        self.comments_dock.raise_()
        self.comments_dock.highlight_comment(comment_id)

    def _on_sheet_selection_info(self, tab: QtSpreadsheetTab, info: str) -> None:
        if tab is not self._current_sheet_tab():
            return
        self.stats_label.setText(info or "Ready")

    def _on_sheet_zoom_changed(self, tab: QtSpreadsheetTab, pct: int) -> None:
        clamped = max(50, min(200, int(pct)))
        self.settings["sheet_zoom_pct"] = clamped
        self._persist_settings()
        if tab is self._current_sheet_tab():
            self.ribbon.syncZoom(clamped)
            self._sync_status_zoom_widgets(clamped)

    # ------------------------------------------------------------------ Ribbon Command & Action Routing

    def _handle_command(self, cmd: str, args: Any) -> None:
        if cmd in ("ribbonUndo", "ribbonRedo"):
            cmd = "undo" if cmd == "ribbonUndo" else "redo"
        elif cmd in ("undo", "redo"):
            fw = QApplication.focusWidget() or self.focusWidget()
            if isinstance(fw, (QLineEdit, QPlainTextEdit, QTextEdit)):
                in_proxy = False
                parent_w = fw.parentWidget()
                while parent_w is not None:
                    if isinstance(parent_w, QWebEngineView):
                        in_proxy = True
                        break
                    parent_w = parent_w.parentWidget()
                if not in_proxy:
                    if cmd == "undo":
                        fw.undo()
                    else:
                        fw.redo()
                    return

        sheet = self._current_sheet_tab()
        if sheet is not None:
            if cmd == "undo":
                sheet.undo()
            elif cmd == "redo":
                sheet.redo()
            elif cmd == "toggleBold":
                sheet.toggle_bold()
            elif cmd == "toggleItalic":
                sheet.toggle_italic()
            elif cmd == "toggleUnderline":
                sheet.toggle_underline()
            elif cmd == "setTextAlign" and isinstance(args, dict):
                sheet.set_alignment(str(args.get("align") or "left"))
            elif cmd == "clearFormatting":
                sheet.clear_formatting()
            return

        doc = self._current_word_tab()
        if doc is not None:
            doc.exec_cmd(cmd, args)

    def _persist_settings(self) -> None:
        if not self._headless:
            save_app_settings(self.settings)

    def _handle_action(self, action: str, payload: Any) -> None:
        if action == "new_doc":
            self.new_document_tab()
            return
        if action == "new_sheet":
            self.new_spreadsheet_tab()
            return
        if action == "open":
            self.open_file()
            return
        if action == "save":
            self.save_file()
            return
        if action == "save_as_docx":
            self.save_file_as(".docx")
            return
        if action == "save_as_md":
            self.save_file_as(".md")
            return
        if action == "print_document":
            self.print_document()
            return
        if action == "print_preview":
            self.print_preview()
            return
        if action == "export_pdf":
            self.export_pdf()
            return
        if action == "publish_book":
            self.publish_book()
            return
        if action == "export_html":
            self.export_html()
            return
        if action == "compare_combine":
            self._open_compare_combine_dialog()
            return
        if action == "toggle_theme":
            self.settings = toggle_theme_mode(self.settings)
            self._persist_settings()
            self._apply_theme_to_window()
            return
        if action == "apply_theme_preset":
            self._apply_theme_preset(str(payload))
            return
        if action == "customize_theme":
            dlg = ThemeCustomizerDialog(self.settings, self)
            if dlg.exec() == QDialog.DialogCode.Accepted:
                self.settings = dlg.updated_settings()
                self._persist_settings()
                self._apply_theme_to_window()
            return
        if action == "view_mode_changed":
            norm = "continuous" if str(payload or "").strip().lower() == "continuous" else "print"
            self.settings["view_mode"] = norm
            self._persist_settings()
            self.ribbon.syncViewMode(norm)
            self._sync_status_view_mode(norm)
            for wtab in self._iter_word_tabs():
                wtab.set_view_mode(norm)
            return
        if action == "toggle_navigator_dock":
            vis = bool(payload) if payload is not None else (not self.navigator_dock.isVisible())
            self.navigator_dock.setVisible(vis)
            if vis:
                self.navigator_dock.raise_()
            return
        if action == "toggle_comments_dock":
            vis = bool(payload) if payload is not None else (not self.comments_dock.isVisible())
            self.comments_dock.setVisible(vis)
            if vis:
                self.comments_dock.raise_()
            return
        if action == "toggle_ai_dock":
            vis = bool(payload) if payload is not None else (not self.ai_dock.isVisible())
            self.ai_dock.setVisible(vis)
            if vis:
                self.ai_dock.raise_()
            return
        if action == "zoom_changed":
            try:
                self._set_zoom(int(payload))
            except (TypeError, ValueError):
                pass
            return
        if action == "ai_settings":
            tab_idx = int(payload.get("tab", 0)) if isinstance(payload, dict) else 0
            dlg = AISettingsQtDialog(self, self.ai_dock.settings, initial_tab=tab_idx)
            dlg.settingsSaved.connect(self.ai_dock._on_settings_saved)
            dlg.exec()
            return
        if action == "tts_read_selection":
            self._tts_read_selection()
            return
        if action == "tts_read_doc":
            self._tts_read_document()
            return
        if action == "tts_read_ai":
            self._tts_read_last_ai()
            return
        if action == "tts_stop":
            self.set_process_activity("dictation", False, "Stopping dictation...")
            self.ribbon.setDictationState(False)
            if self.tts_manager is not None:
                self.tts_manager.stop()
            return
        if action == "tts_properties":
            dlg = DictationPropertiesQtDialog(self, manager=self.tts_manager)
            dlg.exec()
            return
        if action == "stt_toggle":
            self._stt_toggle()
            return
        if action == "stt_pause_resume":
            self._stt_pause_resume()
            return
        if action == "stt_properties":
            self._open_stt_properties()
            return

        if action == "open_command_palette":
            self._open_command_palette()
            return
        if action == "toggle_ruler":
            vis = bool(payload) if payload is not None else (not bool(self.settings.get("ruler_visible", False)))
            self.settings["ruler_visible"] = vis
            self._persist_settings()
            for wtab in self._iter_word_tabs():
                if hasattr(wtab, "set_ruler_visible"):
                    wtab.set_ruler_visible(vis)
            if hasattr(self.ribbon, "syncRuler"):
                self.ribbon.syncRuler(vis)
            if hasattr(self, "act_view_ruler"):
                self.act_view_ruler.blockSignals(True)
                self.act_view_ruler.setChecked(vis)
                self.act_view_ruler.blockSignals(False)
            return
        if action == "toggle_spellcheck":
            enabled = (
                bool(payload)
                if payload is not None
                else (not bool(self.settings.get("spellcheck_enabled", True)))
            )
            self.settings["spellcheck_enabled"] = enabled
            self._persist_settings()
            for wtab in self._iter_word_tabs():
                if hasattr(wtab, "set_spellcheck_enabled"):
                    wtab.set_spellcheck_enabled(enabled)
            if hasattr(self.ribbon, "syncSpellcheck"):
                self.ribbon.syncSpellcheck(enabled)
            if hasattr(self, "act_spellcheck"):
                self.act_spellcheck.blockSignals(True)
                self.act_spellcheck.setChecked(enabled)
                self.act_spellcheck.blockSignals(False)
            return
        if action == "find_replace":
            replace_focus = bool(payload.get("replace_focus")) if isinstance(payload, dict) else False
            sheet = self._current_sheet_tab()
            if sheet is not None:
                if hasattr(sheet, "show_find_bar"):
                    try:
                        sheet.show_find_bar(replace_focus=replace_focus)
                    except TypeError:
                        sheet.show_find_bar()
                return
            doc = self._current_word_tab()
            if doc is not None:
                doc.show_find_bar(replace_focus=replace_focus)
            return

        # Spreadsheet-specific ribbon actions
        if action in (
            "save_as_xlsx",
            "save_as_csv",
            "save_as_tsv",
            "save_as_mdsheet",
        ) or action.startswith("sheet_"):
            sheet = self._current_sheet_tab()
            if sheet is None:
                return
            if self._handle_spreadsheet_action(sheet, action, payload):
                return

        # Word-document-specific actions
        doc = self._current_word_tab()
        if doc is None:
            return

        if action == "insert_table":
            if isinstance(payload, dict) and "rows" in payload and "cols" in payload:
                doc.insert_table(int(payload["rows"]), int(payload["cols"]))
            else:
                dlg = _TableSizeDialog(self)
                if dlg.exec() == QDialog.DialogCode.Accepted:
                    r, c = dlg.values()
                    doc.insert_table(r, c)
        elif action == "insert_image":
            self._insert_image_dialog(doc)
        elif action == "insert_shape":
            doc.insert_shape(payload if isinstance(payload, dict) else {})
        elif action == "insert_page_break":
            doc.insert_page_break(None)
        elif action == "insert_section_break":
            doc.insert_section_break(str(payload or "landscape"))
        elif action == "insert_landscape_break":
            doc.insert_section_break("landscape")
        elif action == "insert_math":
            block = bool(payload.get("block")) if isinstance(payload, dict) else False
            dlg = _MathInputDialog(block=block, parent=self)
            if dlg.exec() == QDialog.DialogCode.Accepted:
                latex, is_blk = dlg.values()
                if latex:
                    doc.insert_math(latex, block=is_blk)
        elif action == "insert_link":
            self._open_hyperlink_dialog(doc)
        elif action == "add_comment":
            self._add_comment_to_word_tab(doc)
        elif action == "prev_comment":
            self._navigate_comment(doc, -1)
        elif action == "next_comment":
            self._navigate_comment(doc, 1)
        elif action in ("delete_active_comment", "delete_comment"):
            cid = ""
            if doc.is_ready:
                snap = doc.get_context_snapshot_sync()
                if isinstance(snap, dict):
                    cid = str(snap.get("activeCommentId") or "").strip()
            if not cid:
                cid = str(
                    getattr(self.comments_dock, "_highlighted_comment_id", None) or ""
                ).strip()
            if cid:
                self._on_comment_thread_deleted(cid)
        elif action == "toggle_track_changes":
            enabled = bool(payload)
            doc.set_track_changes(enabled)
            self.comments_dock.set_track_changes_enabled(enabled)
            self.ribbon.syncSelectionState({"trackChangesEnabled": enabled})
            self._update_tc_badge(enabled, len(doc._track_changes))
        elif action == "accept_change":
            cid = self._resolve_active_change_id(doc)
            if cid:
                doc.accept_change(cid)
        elif action == "reject_change":
            cid = self._resolve_active_change_id(doc)
            if cid:
                doc.reject_change(cid)
        elif action == "accept_all_changes":
            doc.accept_all_changes()
        elif action == "reject_all_changes":
            doc.reject_all_changes()
        elif action == "toggle_source_split":
            doc.toggle_source_split()
            vis = doc.source_pane.isVisible()
            self._sync_dock_ui_state(source_split=vis)
        elif action == "page_size_changed":
            val = str(payload or "Letter")
            self.settings["page_size"] = val
            self._persist_settings()
            doc.set_page_setup({"page_size": val})
            if hasattr(self.ribbon, "syncPageSetup"):
                self.ribbon.syncPageSetup(doc._page_setup)
            self.navigator_dock.update_page_setup(doc._page_setup)
        elif action == "page_margin_changed":
            val = str(payload or "Normal")
            self.settings["page_margin"] = val
            self._persist_settings()
            doc.set_page_setup({"margin": val})
            if hasattr(self.ribbon, "syncPageSetup"):
                self.ribbon.syncPageSetup(doc._page_setup)
            self.navigator_dock.update_page_setup(doc._page_setup)
        elif action == "page_orientation_changed":
            val = "landscape" if str(payload).lower() == "landscape" else "portrait"
            self.settings["page_orientation"] = val
            self._persist_settings()
            doc.set_page_setup({"orientation": val})
            if hasattr(self.ribbon, "syncPageSetup"):
                self.ribbon.syncPageSetup(doc._page_setup)
            self.navigator_dock.update_page_setup(doc._page_setup)
        elif action == "columns_changed":
            try:
                cols = max(1, min(3, int(payload or 1)))
            except (TypeError, ValueError):
                cols = 1
            self.settings["columns"] = cols
            self._persist_settings()
            if hasattr(doc, "set_columns"):
                doc.set_columns(cols)
            else:
                doc.set_page_setup({"columns": cols})
            if hasattr(self.ribbon, "syncColumns"):
                self.ribbon.syncColumns(cols)
            self.navigator_dock.update_page_setup(doc._page_setup)
        elif action == "page_setup_dialog":
            self._open_page_setup_dialog(doc)
        elif action == "header_footer_dialog":
            dlg = _HeaderFooterDialog(doc._page_setup, self)
            if dlg.exec() == QDialog.DialogCode.Accepted:
                vals = dlg.values()
                self.settings.update(vals)
                self._persist_settings()
                doc.set_page_setup(vals)
                cols = max(1, min(3, int(vals.get("columns") or 1)))
                if hasattr(self.ribbon, "syncColumns"):
                    self.ribbon.syncColumns(cols)
                self.navigator_dock.update_page_setup(doc._page_setup)
        elif action == "insert_caption":
            self._insert_caption_dialog(doc)
        elif action == "insert_cross_ref":
            self._insert_cross_ref_dialog(doc)
        elif action == "insert_footnote":
            text, ok = QInputDialog.getMultiLineText(
                self,
                "Insert Footnote",
                "Footnote text:",
            )
            if ok:
                doc.exec_cmd("insertFootnote", {"text": text.strip()})
        elif action == "insert_endnote":
            text, ok = QInputDialog.getMultiLineText(
                self,
                "Insert Endnote",
                "Endnote text:",
            )
            if ok:
                doc.exec_cmd("insertEndnote", {"text": text.strip()})
        elif action == "table_cell_bg":
            self._set_table_cell_shading(doc)
        elif action == "ai_suggest_rewrite":
            self._trigger_ai_rewrite_prompt(doc)

    def _handle_spreadsheet_action(
        self,
        sheet: QtSpreadsheetTab,
        action: str,
        payload: Any,
    ) -> bool:
        simple_dispatch = {
            "sheet_chart": lambda: show_chart(sheet),
            "sheet_charts": lambda: saved_charts(sheet),
            "sheet_validate": lambda: edit_rule(sheet, "number_range"),
            "sheet_highlight": lambda: edit_rule(sheet, "highlight_above"),
            "sheet_cut": sheet._cut_selection,
            "sheet_copy": sheet._copy_selection,
            "sheet_paste": sheet._paste_clipboard,
            "sheet_paste_values": sheet.paste_values_only,
            "sheet_clear_cells": sheet._clear_selected_cells,
            "sheet_toggle_bold": sheet.toggle_bold,
            "sheet_toggle_italic": sheet.toggle_italic,
            "sheet_toggle_underline": sheet.toggle_underline,
            "sheet_clear_format": sheet.clear_formatting,
            "sheet_align_left": lambda: sheet.set_alignment("left"),
            "sheet_align_center": lambda: sheet.set_alignment("center"),
            "sheet_align_right": lambda: sheet.set_alignment("right"),
            "sheet_fmt_general": lambda: sheet.set_number_format("general"),
            "sheet_fmt_currency": lambda: sheet.set_number_format("currency"),
            "sheet_fmt_percent": lambda: sheet.set_number_format("percent"),
            "sheet_fmt_fixed2": lambda: sheet.set_number_format("fixed2"),
            "sheet_dec_inc": sheet.increase_decimals,
            "sheet_dec_dec": sheet.decrease_decimals,
            "sheet_insert_row": sheet.insert_row_above,
            "sheet_delete_row": sheet.delete_selected_rows,
            "sheet_insert_col": sheet.insert_col_left,
            "sheet_delete_col": sheet.delete_selected_cols,
            "sheet_fill_down": sheet.fill_down,
            "sheet_fill_right": sheet.fill_right,
            "sheet_formula_sum": lambda: sheet.insert_quick_formula("SUM"),
            "sheet_formula_avg": lambda: sheet.insert_quick_formula("AVERAGE"),
            "sheet_formula_count": lambda: sheet.insert_quick_formula("COUNT"),
            "sheet_formula_min": lambda: sheet.insert_quick_formula("MIN"),
            "sheet_formula_max": lambda: sheet.insert_quick_formula("MAX"),
            "sheet_sort_az": lambda: sheet.sort_active_column(ascending=True),
            "sheet_sort_za": lambda: sheet.sort_active_column(ascending=False),
            "sheet_autofit_cols": sheet.auto_fit_columns,
            "sheet_reset_sizes": sheet.reset_header_sizes,
            "sheet_freeze_panes": sheet.freeze_panes_at_selection,
            "sheet_unfreeze_panes": sheet.unfreeze_panes,
            "sheet_copy_markdown": sheet.copy_markdown_table,
            "save_as_xlsx": lambda: self._save_spreadsheet_as(sheet, ".xlsx"),
            "save_as_csv": lambda: self._save_spreadsheet_as(sheet, ".csv"),
            "save_as_tsv": lambda: self._save_spreadsheet_as(sheet, ".tsv"),
            "save_as_mdsheet": lambda: self._save_spreadsheet_as(sheet, ".mdsheet"),
        }
        fn = simple_dispatch.get(action)
        if fn is not None:
            fn()
            return True
        if action == "sheet_text_color":
            sheet._apply_style("fg", str(payload).strip() if payload else None)
            return True
        if action == "sheet_fill_color":
            sheet._apply_style("bg", str(payload).strip() if payload else None)
            return True
        if action == "sheet_toggle_wrap":
            flag = bool(payload) if payload is not None else None
            sheet.toggle_wrap_text(flag)
            return True
        if action == "sheet_insert_function_template":
            sheet.insert_quick_formula(str(payload or "IF"))
            return True
        if action == "sheet_freeze_top_row":
            flag = bool(payload) if payload is not None else None
            sheet.toggle_freeze_top_row(flag)
            return True
        if action == "sheet_freeze_first_col":
            flag = bool(payload) if payload is not None else None
            sheet.toggle_freeze_first_column(flag)
            return True
        if action == "sheet_ai_refer_selection":
            self._handle_sheet_ai_refer(sheet, sheet.get_ai_selection_reference_text("refer"), "refer")
            return True
        if action == "sheet_ai_populate_selection":
            self._handle_sheet_ai_refer(sheet, sheet.get_ai_selection_reference_text("populate"), "populate")
            return True
        if action == "sheet_ai_formula_selection":
            self._handle_sheet_ai_refer(sheet, sheet.get_ai_selection_reference_text("formula"), "formula")
            return True
        return False

    def _handle_sheet_ai_refer(
        self,
        sheet: QtSpreadsheetTab,
        ref_text: str,
        mode: str = "refer",
    ) -> None:
        self.ai_dock.show()
        self.ai_dock.raise_()
        if hasattr(self.ribbon, "syncDockToggles"):
            self.ribbon.syncDockToggles(ai=True)
        text = (ref_text or "").strip()
        if not text and hasattr(sheet, "get_ai_selection_reference_text"):
            text = sheet.get_ai_selection_reference_text(mode)
        if hasattr(self.ai_dock, "stage_spreadsheet_prompt"):
            norm_mode = (mode or "refer").strip().lower()
            if norm_mode == "refer":
                self.ai_dock.stage_spreadsheet_prompt(text, append_at_cursor=True)
            else:
                self.ai_dock.stage_spreadsheet_prompt(text + (" " if not text.endswith(" ") else ""), append_at_cursor=False)

    def _open_page_setup_dialog(self, doc: Optional[WordDocumentTab] = None) -> None:
        target = doc if doc is not None else self._current_word_tab()
        if target is None:
            return
        dlg = _PageSetupDialog(target._page_setup, self)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return
        vals = dlg.values()
        cols = max(1, min(3, int(vals.get("columns") or 1)))
        self.settings["page_size"] = vals["page_size"]
        self.settings["page_orientation"] = vals["orientation"]
        self.settings["page_margin"] = vals["margin"]
        self.settings["columns"] = cols
        self.settings["different_first_page"] = bool(vals.get("different_first_page", False))
        self.settings["header_text"] = vals["header_text"]
        self.settings["footer_text"] = vals["footer_text"]
        self.settings["show_page_numbers"] = vals["show_page_numbers"]
        self._persist_settings()
        if vals["margin"] == target._page_setup.get("margin"):
            for side in ("top", "bottom", "left", "right"):
                key = f"margin_{side}_in"
                vals[key] = target._page_setup.get(key)
        target.set_page_setup(vals)
        self.ribbon.syncPageSetup(target._page_setup)
        if hasattr(self.ribbon, "syncColumns"):
            self.ribbon.syncColumns(cols)
        self.navigator_dock.update_page_setup(target._page_setup)

    def _insert_caption_dialog(self, doc: WordDocumentTab) -> None:
        dlg = _CaptionDialog(self)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return
        label, text = dlg.values()
        if hasattr(doc, "insert_caption"):
            doc.insert_caption(label, text)

    def _set_table_cell_shading(self, doc: WordDocumentTab) -> None:
        color = QColorDialog.getColor(QColor("#fef08a"), self, "Select Cell Shading Color")
        if color.isValid():
            doc.exec_cmd("tableSetCellBg", {"color": color.name()})

    def _insert_cross_ref_dialog(self, doc: WordDocumentTab) -> None:
        caps = doc.list_captions_sync() if hasattr(doc, "list_captions_sync") else []
        if not caps:
            QMessageBox.information(
                self,
                "Insert Cross-Reference",
                "No captions were found in this document.\nInsert a Caption first (Insert -> Caption...).",
            )
            return
        labels = [
            f"{c.get('label', 'Figure')} {c.get('number', idx + 1)}: {c.get('text', '')}".rstrip(": ")
            for idx, c in enumerate(caps)
            if isinstance(c, dict)
        ]
        dict_caps = [c for c in caps if isinstance(c, dict)]
        if not dict_caps:
            return
        choice, ok = QInputDialog.getItem(
            self,
            "Insert Cross-Reference",
            "Select caption to reference:",
            labels,
            0,
            False,
        )
        if not ok or choice not in labels:
            return
        selected = dict_caps[labels.index(choice)]
        target_id = str(selected.get("captionId") or selected.get("id") or "").strip()
        if target_id and hasattr(doc, "insert_cross_ref"):
            doc.insert_cross_ref(target_id)

    def _open_hyperlink_dialog(
        self,
        doc: WordDocumentTab,
        prefill_href: str = "",
        prefill_text: str = "",
    ) -> None:
        href = str(prefill_href or "").strip()
        text = str(prefill_text or "").strip()
        if not href and not text and doc.is_ready:
            snap = doc.get_context_snapshot_sync()
            if isinstance(snap, dict):
                href = str(snap.get("linkHref") or "").strip()
                text = str(snap.get("linkText") or snap.get("selectedText") or "").strip()

        dlg = _HyperlinkDialog(href=href, text=text, parent=self)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return
        new_href, new_text, removed = dlg.values()
        if removed or not new_href:
            doc.exec_cmd("unsetLink", None)
        else:
            args: Dict[str, Any] = {"href": new_href}
            if new_text or not href:
                args["text"] = new_text
            doc.exec_cmd("setLink", args)

    def _open_command_palette(self) -> None:
        doc = self._current_word_tab()
        selected_text = doc.get_selected_text_sync() if doc is not None else ""

        def _trigger_clip(web_action: QWebEnginePage.WebAction) -> None:
            cur_doc = self._current_word_tab()
            if cur_doc is not None:
                cur_doc.trigger_web_action(web_action)
                return
            sheet = self._current_sheet_tab()
            if sheet is not None:
                if web_action == QWebEnginePage.WebAction.Copy:
                    sheet._copy_selection()
                elif web_action == QWebEnginePage.WebAction.Paste:
                    sheet._paste_clipboard()
                elif web_action == QWebEnginePage.WebAction.SelectAll:
                    sheet.table_view.selectAll()

        def _send_selection_to_ai() -> None:
            if selected_text.strip():
                self._context_transfer_to_chat(selected_text)
            else:
                self.ai_dock.show()
                self.ai_dock.raise_()

        def _switch_harness(name: str) -> None:
            if hasattr(self.ai_dock, "harness_combo"):
                idx = self.ai_dock.harness_combo.findText(name)
                if idx >= 0:
                    self.ai_dock.harness_combo.setCurrentIndex(idx)
            self.ai_dock.show()
            self.ai_dock.raise_()
            self.statusBar().showMessage(f"Assistant Harness: {name}", 3000)

        entries: List[CommandEntry] = [
            # File
            CommandEntry("file.new_doc", "New Word Document", "File", "Ctrl+N", lambda: self.new_document_tab(), "create blank document"),
            CommandEntry("file.new_sheet", "New Spreadsheet", "File", "Ctrl+Shift+N", lambda: self.new_spreadsheet_tab(), "create blank sheet excel"),
            CommandEntry("file.open", "Open File...", "File", "Ctrl+O", lambda: self.open_file(), "open docx markdown csv"),
            CommandEntry("file.reload", "Reload from Disk", "File", "", self.reload_current_file, "reload refresh disk revert"),
            CommandEntry("file.save", "Save", "File", "Ctrl+S", self.save_file, "save document"),
            CommandEntry("file.save_docx", "Save As Word (.docx)...", "File", "Ctrl+Shift+S", lambda: self.save_file_as(".docx"), "export word"),
            CommandEntry("file.save_md", "Save As Markdown (.md)...", "File", "", lambda: self.save_file_as(".md"), "export markdown"),
            CommandEntry("file.publish", "Publish Book or Reading Page", "File", "", self.publish_book, "epub html contents"),
            CommandEntry("file.author_profile", "Author Profile...", "File", "", self._open_author_profile_dialog, "author name initials profile word"),
            CommandEntry("file.export_pdf", "Export PDF...", "File", "", self.export_pdf, "print pdf"),
            CommandEntry("file.print", "File: Print...", "File", "Ctrl+Shift+P", self.print_document, "print physical printer"),
            CommandEntry("file.print_preview", "Print Preview", "File", "Ctrl+P",
                         self.print_preview, "print pdf layout"),
            # Edit
            CommandEntry("edit.undo", "Undo", "Edit", "Ctrl+Z", lambda: self._handle_command("undo", None), "revert"),
            CommandEntry("edit.redo", "Redo", "Edit", "Ctrl+Y", lambda: self._handle_command("redo", None), "repeat"),
            CommandEntry("edit.find", "Find & Replace...", "Edit", "Ctrl+F", lambda: self._handle_action("find_replace", None), "search"),
            CommandEntry("edit.replace", "Replace...", "Edit", "Ctrl+H", lambda: self._handle_action("find_replace", {"replace_focus": True}), "find replace"),
            CommandEntry("edit.copy", "Copy", "Edit", "Ctrl+C", lambda: _trigger_clip(QWebEnginePage.WebAction.Copy), "clipboard"),
            CommandEntry("edit.paste", "Paste", "Edit", "Ctrl+V", lambda: _trigger_clip(QWebEnginePage.WebAction.Paste), "clipboard"),
            CommandEntry("edit.select_all", "Select All", "Edit", "Ctrl+A", lambda: _trigger_clip(QWebEnginePage.WebAction.SelectAll), "selection"),
            # Format
            CommandEntry("format.bold", "Bold", "Format", "Ctrl+B", lambda: self._handle_command("toggleBold", None), "strong font"),
            CommandEntry("format.italic", "Italic", "Format", "Ctrl+I", lambda: self._handle_command("toggleItalic", None), "emphasis font"),
            CommandEntry("format.underline", "Underline", "Format", "Ctrl+U", lambda: self._handle_command("toggleUnderline", None), "font"),
            CommandEntry("format.strike", "Strikethrough", "Format", "", lambda: self._handle_command("toggleStrike", None), "strikeout"),
            CommandEntry("format.h1", "Heading 1", "Format", "", lambda: self._handle_command("setHeading", {"level": 1}), "title h1"),
            CommandEntry("format.h2", "Heading 2", "Format", "", lambda: self._handle_command("setHeading", {"level": 2}), "subtitle h2"),
            CommandEntry("format.h3", "Heading 3", "Format", "", lambda: self._handle_command("setHeading", {"level": 3}), "section h3"),
            CommandEntry("format.align_left", "Align Left", "Format", "", lambda: self._handle_command("setTextAlign", {"align": "left"}), "paragraph"),
            CommandEntry("format.align_center", "Align Center", "Format", "", lambda: self._handle_command("setTextAlign", {"align": "center"}), "paragraph"),
            CommandEntry("format.align_right", "Align Right", "Format", "", lambda: self._handle_command("setTextAlign", {"align": "right"}), "paragraph"),
            CommandEntry("format.align_justify", "Align Justify", "Format", "", lambda: self._handle_command("setTextAlign", {"align": "justify"}), "paragraph"),
            CommandEntry("format.bullet_list", "Bullet List", "Format", "", lambda: self._handle_command("toggleBulletList", None), "unordered list"),
            CommandEntry("format.ordered_list", "Numbered List", "Format", "", lambda: self._handle_command("toggleOrderedList", None), "ordered list"),
            CommandEntry("format.task_list", "Checklist", "Format", "", lambda: self._handle_command("toggleTaskList", None), "todo task list"),
        ]

        for label, style_key in _TABLE_STYLE_PRESETS:
            entries.append(
                CommandEntry(
                    f"format.table_style.{style_key}",
                    f"Table Style: {label}",
                    "Format",
                    "",
                    lambda sk=style_key: self._handle_command("setTableStyle", {"tableStyle": sk}),
                    "table preset",
                )
            )

        entries.extend(
            [
                # Insert
                CommandEntry("insert.table", "Insert Table...", "Insert", "", lambda: self._handle_action("insert_table", None), "grid"),
                CommandEntry("insert.image", "Insert Picture...", "Insert", "", lambda: self._handle_action("insert_image", None), "image photo"),
                CommandEntry("insert.hyperlink", "Insert / Edit Hyperlink...", "Insert", "Ctrl+Shift+K", lambda: self._handle_action("insert_link", None), "link url web address"),
                CommandEntry("insert.remove_hyperlink", "Remove Hyperlink", "Insert", "", lambda: self._handle_command("unsetLink", None), "unlink remove link"),
                CommandEntry("insert.shape_hline", "Insert Horizontal Line", "Insert", "", lambda: self._handle_action("insert_shape", {"shapeType": "hline", "width": 480, "height": 18}), "shape line divider rule"),
                CommandEntry("insert.shape_vline", "Insert Vertical Line", "Insert", "", lambda: self._handle_action("insert_shape", {"shapeType": "vline", "width": 20, "height": 140, "wrap": "left", "align": "left"}), "shape vertical line divider"),
                CommandEntry("insert.shape_sig", "Insert Signature Line", "Insert", "", lambda: self._handle_action("insert_shape", {"shapeType": "hline", "width": 260, "height": 18, "align": "left", "label": "Signature"}), "shape line contract signature form"),
                CommandEntry("insert.shape_arrow", "Insert Arrow", "Insert", "", lambda: self._handle_action("insert_shape", {"shapeType": "arrow", "width": 240, "height": 24}), "shape line arrow"),
                CommandEntry("insert.shape_rect", "Insert Rectangle Box", "Insert", "", lambda: self._handle_action("insert_shape", {"shapeType": "rect", "width": 260, "height": 90}), "shape box rectangle form"),
                CommandEntry("insert.shape_ellipse", "Insert Circle / Oval", "Insert", "", lambda: self._handle_action("insert_shape", {"shapeType": "ellipse", "width": 140, "height": 100}), "shape circle oval"),
                CommandEntry("insert.math_inline", "Insert Inline Equation ($...$)...", "Insert", "", lambda: self._handle_action("insert_math", {"block": False}), "latex math"),
                CommandEntry("insert.math_block", "Insert Display Equation ($$...$$)...", "Insert", "", lambda: self._handle_action("insert_math", {"block": True}), "latex math"),
                CommandEntry("insert.page_break", "Insert Page Break", "Insert", "", lambda: self._handle_action("insert_page_break", None), "new page"),
                CommandEntry("insert.sec_portrait", "Insert Section Break (Portrait)", "Insert", "", lambda: self._handle_action("insert_section_break", "portrait"), "section"),
                CommandEntry("insert.sec_landscape", "Insert Section Break (Landscape)", "Insert", "", lambda: self._handle_action("insert_section_break", "landscape"), "section"),
                CommandEntry("insert.caption", "Insert Caption...", "Insert", "", lambda: self._handle_action("insert_caption", None), "figure table equation"),
                CommandEntry("insert.cross_ref", "Insert Cross-Reference...", "Insert", "", lambda: self._handle_action("insert_cross_ref", None), "caption reference link"),
                CommandEntry("insert.footnote", "Insert Footnote...", "Insert", "", lambda: self._handle_action("insert_footnote", None), "note reference"),
                CommandEntry("insert.endnote", "Insert Endnote...", "Insert", "", lambda: self._handle_action("insert_endnote", None), "note reference"),
                CommandEntry("insert.toc", "Insert Table of Contents", "Insert", "", lambda: self._handle_command("insertToc", None), "toc headings outline"),
                CommandEntry("insert.update_toc", "Update Table of Contents", "Insert", "", lambda: self._handle_command("updateToc", None), "toc refresh"),
                # Layout
                CommandEntry("layout.cols_1", "Columns: 1 Column", "Layout", "", lambda: self._handle_action("columns_changed", 1), "single column"),
                CommandEntry("layout.cols_2", "Columns: 2 Columns", "Layout", "", lambda: self._handle_action("columns_changed", 2), "two columns"),
                CommandEntry("layout.cols_3", "Columns: 3 Columns", "Layout", "", lambda: self._handle_action("columns_changed", 3), "three columns"),
                CommandEntry("layout.portrait", "Orientation: Portrait", "Layout", "", lambda: self._handle_action("page_orientation_changed", "portrait"), "vertical page"),
                CommandEntry("layout.landscape", "Orientation: Landscape", "Layout", "", lambda: self._handle_action("page_orientation_changed", "landscape"), "horizontal page"),
                CommandEntry("layout.margins_normal", "Margins: Normal", "Layout", "", lambda: self._handle_action("page_margin_changed", "Normal"), "page margin"),
                CommandEntry("layout.margins_narrow", "Margins: Narrow", "Layout", "", lambda: self._handle_action("page_margin_changed", "Narrow"), "page margin"),
                CommandEntry("layout.margins_wide", "Margins: Wide", "Layout", "", lambda: self._handle_action("page_margin_changed", "Wide"), "page margin"),
                CommandEntry("layout.page_setup", "Page Setup...", "Layout", "", lambda: self._handle_action("page_setup_dialog", None), "columns margins headers footers"),
                # Review
                CommandEntry(
                    "review.track_changes",
                    "Toggle Track Changes",
                    "Review",
                    "",
                    lambda: self._handle_action(
                        "toggle_track_changes",
                        not bool(doc._track_changes_enabled) if doc is not None else True,
                    ),
                    "redlines revisions",
                ),
                CommandEntry("review.accept_change", "Accept Change", "Review", "", lambda: self._handle_action("accept_change", None), "track changes"),
                CommandEntry("review.reject_change", "Reject Change", "Review", "", lambda: self._handle_action("reject_change", None), "track changes"),
                CommandEntry("review.add_comment", "Add Comment...", "Review", "", lambda: self._handle_action("add_comment", None), "annotation note"),
                CommandEntry("review.compare_combine", "Compare & Combine Documents...", "Review", "", self._open_compare_combine_dialog, "compare combine merge diff word"),
                CommandEntry("review.spellcheck", "Toggle Spellcheck", "Review", "", lambda: self._handle_action("toggle_spellcheck", None), "spelling dictionary"),
                # View
                CommandEntry("view.print_layout", "Print Layout (Paginated)", "View", "", lambda: self._handle_action("view_mode_changed", "print"), "pages view mode"),
                CommandEntry("view.continuous", "Continuous View", "View", "", lambda: self._handle_action("view_mode_changed", "continuous"), "scroll view mode"),
                CommandEntry("view.ruler", "Toggle Ruler", "View", "", lambda: self._handle_action("toggle_ruler", None), "margins tab stops"),
                CommandEntry("view.theme", "Toggle Dark / Light Mode", "View", "", lambda: self._handle_action("toggle_theme", None), "appearance color"),
                CommandEntry("view.navigator", "Toggle Navigator Pane", "View", "", lambda: self._handle_action("toggle_navigator_dock", None), "outline headings"),
                CommandEntry("view.comments_dock", "Toggle Comments & Track Changes Pane", "View", "", lambda: self._handle_action("toggle_comments_dock", None), "review dock"),
                CommandEntry("view.ai_dock", "Toggle AI Assistant Pane", "View", "", lambda: self._handle_action("toggle_ai_dock", None), "chat assistant dock"),
                # Dictation
                CommandEntry("dictation.read_doc", "Read Document Aloud", "Dictation", "", lambda: self._handle_action("tts_read_doc", None), "tts speak voice"),
                CommandEntry("dictation.read_sel", "Read Selection Aloud", "Dictation", "", lambda: self._handle_action("tts_read_selection", None), "tts speak voice"),
                CommandEntry("dictation.stop", "Stop Dictation", "Dictation", "", lambda: self._handle_action("tts_stop", None), "tts mute cancel"),
                # Speak-to-Text
                CommandEntry("stt.toggle", "Start / Stop Speak-to-Text", "Speak-to-Text", "Ctrl+Alt+S", lambda: self._handle_action("stt_toggle", None), "mic speech voice transcribe earlybird"),
                CommandEntry("stt.pause", "Pause / Resume Speak-to-Text", "Speak-to-Text", "", lambda: self._handle_action("stt_pause_resume", None), "mic pause resume speech"),
                CommandEntry("stt.properties", "Speak-to-Text Properties...", "Speak-to-Text", "", lambda: self._handle_action("stt_properties", None), "mic settings earlybird"),
                # AI
                CommandEntry("ai.send_selection", "Send Selection to AI", "AI", "", _send_selection_to_ai, "quote chat prompt"),
                CommandEntry("ai.suggest_rewrite", "Suggest Rewrite (Track Changes)", "AI", "", lambda: self._handle_action("ai_suggest_rewrite", None), "ai edit redline"),
            ]
        )

        enabled_actions = list(self.ai_dock.settings.get_enabled_context_actions() or [])
        for idx, action_item in enumerate(enabled_actions):
            if not isinstance(action_item, dict):
                continue
            name = str(action_item.get("name") or "AI Action").strip() or "AI Action"
            prompt = str(action_item.get("prompt") or "")
            if not prompt.strip() and "transfer" in name.lower():
                cb = lambda t=selected_text: self._context_transfer_to_chat(t)
            else:
                cb = lambda a=dict(action_item), t=selected_text: self._context_run_ai_action(a, t)
            entries.append(
                CommandEntry(
                    f"ai.custom.{idx}",
                    f"AI Action: {name}",
                    "AI",
                    "",
                    cb,
                    "custom context action",
                )
            )

        for idx, hname in enumerate(self.ai_dock.settings.get_harness_names() or []):
            entries.append(
                CommandEntry(
                    f"ai.harness.{idx}",
                    f"Switch Assistant Harness: {hname}",
                    "AI",
                    "",
                    lambda hn=hname: _switch_harness(hn),
                    "persona preset instruction harness",
                )
            )

        if doc is not None:
            try:
                snap_for_palette = doc.get_context_snapshot_sync() if doc.is_ready else {}
            except Exception:
                snap_for_palette = {}
            if isinstance(snap_for_palette, dict) and snap_for_palette.get("inImage"):
                entries.extend(
                    [
                        CommandEntry("image.align_left", "Align Image Left", "Image", "", lambda d=doc: d.exec_cmd("setImageAlign", {"align": "left"}), "picture position"),
                        CommandEntry("image.align_center", "Align Image Center", "Image", "", lambda d=doc: d.exec_cmd("setImageAlign", {"align": "center"}), "picture position"),
                        CommandEntry("image.align_right", "Align Image Right", "Image", "", lambda d=doc: d.exec_cmd("setImageAlign", {"align": "right"}), "picture position"),
                        CommandEntry("image.wrap_block", "Image Wrap: Block (Top & Bottom)", "Image", "", lambda d=doc: d.exec_cmd("setImageWrap", {"wrap": "block"}), "picture wrap"),
                        CommandEntry("image.wrap_left", "Image Wrap: Float Left", "Image", "", lambda d=doc: d.exec_cmd("setImageWrap", {"wrap": "left"}), "picture float wrap"),
                        CommandEntry("image.wrap_right", "Image Wrap: Float Right", "Image", "", lambda d=doc: d.exec_cmd("setImageWrap", {"wrap": "right"}), "picture float wrap"),
                        CommandEntry("image.size_50", "Resize Image to 50% Page Width", "Image", "", lambda d=doc: d.exec_cmd("setImageSizePreset", {"preset": 50}), "picture size width"),
                        CommandEntry("image.size_reset", "Reset Image to Original Size", "Image", "", lambda d=doc: d.exec_cmd("resetImageSize"), "picture size reset"),
                        CommandEntry("image.move_up", "Move Image Up", "Image", "Alt+Up", lambda d=doc: d.exec_cmd("moveImageUp"), "picture reorder"),
                        CommandEntry("image.move_down", "Move Image Down", "Image", "Alt+Down", lambda d=doc: d.exec_cmd("moveImageDown"), "picture reorder"),
                        CommandEntry("image.rotate_right", "Rotate Image Right 90°", "Image", "", lambda d=doc: d.exec_cmd("rotateImage", {"delta": 90}), "picture rotate orientation"),
                        CommandEntry("image.rotate_left", "Rotate Image Left 90°", "Image", "", lambda d=doc: d.exec_cmd("rotateImage", {"delta": -90}), "picture rotate orientation"),
                    ]
                )
            if isinstance(snap_for_palette, dict) and snap_for_palette.get("inShape"):
                entries.extend(
                    [
                        CommandEntry("shape.align_left", "Align Shape Left", "Shape", "", lambda d=doc: d.exec_cmd("setShapeAlign", {"align": "left"}), "shape line position"),
                        CommandEntry("shape.align_center", "Align Shape Center", "Shape", "", lambda d=doc: d.exec_cmd("setShapeAlign", {"align": "center"}), "shape line position"),
                        CommandEntry("shape.align_right", "Align Shape Right", "Shape", "", lambda d=doc: d.exec_cmd("setShapeAlign", {"align": "right"}), "shape line position"),
                        CommandEntry("shape.wrap_block", "Shape Wrap: Block", "Shape", "", lambda d=doc: d.exec_cmd("setShapeWrap", {"wrap": "block"}), "shape wrap"),
                        CommandEntry("shape.wrap_left", "Shape Wrap: Float Left", "Shape", "", lambda d=doc: d.exec_cmd("setShapeWrap", {"wrap": "left"}), "shape float wrap"),
                        CommandEntry("shape.wrap_right", "Shape Wrap: Float Right", "Shape", "", lambda d=doc: d.exec_cmd("setShapeWrap", {"wrap": "right"}), "shape float wrap"),
                        CommandEntry("shape.move_up", "Move Shape Up", "Shape", "Alt+Up", lambda d=doc: d.exec_cmd("moveShapeUp"), "shape reorder"),
                        CommandEntry("shape.move_down", "Move Shape Down", "Shape", "Alt+Down", lambda d=doc: d.exec_cmd("moveShapeDown"), "shape reorder"),
                        CommandEntry("shape.rotate_right", "Rotate Shape Right 90°", "Shape", "", lambda d=doc: d.exec_cmd("rotateShape", {"delta": 90}), "shape arrow rotate"),
                        CommandEntry("shape.rotate_left", "Rotate Shape Left 90°", "Shape", "", lambda d=doc: d.exec_cmd("rotateShape", {"delta": -90}), "shape arrow rotate"),
                    ]
                )

        if active_sheet := self._current_sheet_tab():
            entries.extend(
                [
                    CommandEntry("sheet.autosum", "AutoSum Selected Range", "Spreadsheet", "", lambda s=active_sheet: s.insert_quick_formula("SUM"), "sum formula"),
                    CommandEntry("sheet.sort_az", "Sort Active Column A-Z", "Spreadsheet", "", lambda s=active_sheet: s.sort_active_column(True), "sort ascending"),
                    CommandEntry("sheet.sort_za", "Sort Active Column Z-A", "Spreadsheet", "", lambda s=active_sheet: s.sort_active_column(False), "sort descending"),
                    CommandEntry("sheet.insert_row", "Insert Row Above", "Spreadsheet", "", lambda s=active_sheet: s.insert_row_above(), "add row"),
                    CommandEntry("sheet.insert_col", "Insert Column Left", "Spreadsheet", "", lambda s=active_sheet: s.insert_col_left(), "add column"),
                    CommandEntry("sheet.autofit", "Auto-Fit Columns", "Spreadsheet", "", lambda s=active_sheet: s.auto_fit_columns(), "width resize"),
                    CommandEntry("sheet.wrap", "Toggle Wrap Text", "Spreadsheet", "", lambda s=active_sheet: s.toggle_wrap_text(), "wrap text multiline"),
                    CommandEntry("sheet.fill_down", "Fill Down", "Spreadsheet", "Ctrl+D", lambda s=active_sheet: s.fill_down(), "fill copy down"),
                    CommandEntry("sheet.fill_right", "Fill Right", "Spreadsheet", "Ctrl+R", lambda s=active_sheet: s.fill_right(), "fill copy right"),
                    CommandEntry("sheet.freeze", "Toggle Freeze Top Row", "Spreadsheet", "", lambda s=active_sheet: s.toggle_freeze_top_row(), "freeze header"),
                    CommandEntry("sheet.freeze_col", "Toggle Freeze First Column", "Spreadsheet", "", lambda s=active_sheet: s.toggle_freeze_first_column(), "freeze column"),
                    CommandEntry("sheet.freeze_panes", "Freeze Panes at Selection", "Spreadsheet", "", lambda s=active_sheet: s.freeze_panes_at_selection(), "freeze panes"),
                    CommandEntry("sheet.unfreeze", "Unfreeze Panes", "Spreadsheet", "", lambda s=active_sheet: s.unfreeze_panes(), "unfreeze panes"),
                    CommandEntry("sheet.add_sheet", "Add Worksheet", "Spreadsheet", "", lambda s=active_sheet: s.add_sheet(), "new tab sheet worksheet"),
                    CommandEntry("sheet.charts", "Worksheet Charts", "Data", "", lambda: saved_charts(active_sheet), "edit plot graph"),
                    CommandEntry("sheet.chart", "Chart from Selection", "Data", "", lambda: show_chart(active_sheet), "plot graph bar line"),
                    CommandEntry("sheet.validate", "Data Validation", "Data", "", lambda: edit_rule(active_sheet, "number_range"), "number limits"),
                    CommandEntry("sheet.highlight", "Conditional Formatting", "Data", "", lambda: edit_rule(active_sheet, "highlight_above"), "highlight threshold"),
                    CommandEntry("sheet.ai_refer", "Refer Selection in AI Chat", "AI", "", lambda s=active_sheet: self._handle_sheet_ai_refer(s, s.get_ai_selection_reference_text("refer"), "refer"), "cell column row reference"),
                    CommandEntry("sheet.ai_populate", "Ask AI to Populate Selection...", "AI", "", lambda s=active_sheet: self._handle_sheet_ai_refer(s, s.get_ai_selection_reference_text("populate"), "populate"), "populate fill cells"),
                ]
            )

        dlg = CommandPaletteDialog(
            entries,
            dark=is_dark_theme(self.settings),
            accent=self._active_accent(),
            parent=self,
        )
        dlg.exec()

    # ------------------------------------------------------------------ Comments & Track Changes Helpers

    def _insert_image_dialog(self, doc: WordDocumentTab) -> None:
        img_path, _ = QFileDialog.getOpenFileName(
            self,
            "Insert Picture",
            self._default_dialog_dir(),
            "Images (*.png *.jpg *.jpeg *.gif *.bmp *.webp *.svg);;All Files (*.*)",
        )
        if not img_path or not os.path.isfile(img_path):
            return
        try:
            data_uri, basename = _read_image_file_as_data_uri(img_path)
            doc.insert_image({"src": data_uri, "alt": basename})
        except Exception as exc:
            QMessageBox.critical(self, "Insert Image Failed", str(exc))

    def _edit_selected_image_metadata(self, doc: WordDocumentTab, img_attrs: Optional[dict] = None) -> None:
        attrs = dict(img_attrs or {})
        dlg = QDialog(self)
        dlg.setWindowTitle("Image Caption & Alt Text")
        dlg.setMinimumWidth(380)
        form = QFormLayout(dlg)
        cap_edit = QLineEdit(str(attrs.get("caption") or ""), dlg)
        cap_edit.setPlaceholderText("Optional caption shown beneath the image")
        alt_edit = QLineEdit(str(attrs.get("alt") or ""), dlg)
        alt_edit.setPlaceholderText("Alternative description for export & accessibility")
        form.addRow("Caption:", cap_edit)
        form.addRow("Alt Text:", alt_edit)
        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            dlg,
        )
        buttons.accepted.connect(dlg.accept)
        buttons.rejected.connect(dlg.reject)
        form.addRow(buttons)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            cap_val = cap_edit.text().strip()
            alt_val = alt_edit.text().strip()
            doc.exec_cmd(
                "updateImageAttrs",
                {"caption": cap_val or None, "alt": alt_val},
            )

    def _replace_selected_image(self, doc: WordDocumentTab) -> None:
        img_path, _ = QFileDialog.getOpenFileName(
            self,
            "Replace Picture",
            self._default_dialog_dir(),
            "Images (*.png *.jpg *.jpeg *.gif *.bmp *.webp *.svg);;All Files (*.*)",
        )
        if not img_path or not os.path.isfile(img_path):
            return
        try:
            data_uri, basename = _read_image_file_as_data_uri(img_path)
            doc.exec_cmd(
                "updateImageAttrs",
                {"src": data_uri, "alt": basename, "width": None, "height": None},
            )
        except Exception as exc:
            QMessageBox.critical(self, "Replace Image Failed", str(exc))

    def _save_selected_image_as(self, img_attrs: Optional[dict]) -> None:
        attrs = dict(img_attrs or {})
        src = str(attrs.get("src") or "").strip()
        if not src:
            return
        suggested = str(attrs.get("alt") or "image.png").strip() or "image.png"
        if "." not in os.path.basename(suggested):
            suggested += ".png"
        out_path, _ = QFileDialog.getSaveFileName(
            self,
            "Save Image As",
            os.path.join(self._default_dialog_dir(), suggested),
            "PNG Image (*.png);;JPEG Image (*.jpg *.jpeg);;All Files (*.*)",
        )
        if not out_path:
            return
        try:
            if src.startswith("data:") and "," in src:
                _, b64_part = src.split(",", 1)
                raw = base64.b64decode(b64_part)
                with open(out_path, "wb") as fh:
                    fh.write(raw)
            elif os.path.isfile(src):
                with open(src, "rb") as rf, open(out_path, "wb") as wf:
                    wf.write(rf.read())
            else:
                QMessageBox.information(self, "Save Image", "External URL images cannot be saved directly.")
                return
            self.statusBar().showMessage(f"Saved image to {os.path.basename(out_path)}", 3000)
        except Exception as exc:
            QMessageBox.critical(self, "Save Image Failed", str(exc))

    def _edit_selected_shape_label(self, doc: WordDocumentTab, shape_attrs: Optional[dict] = None) -> None:
        current = str((shape_attrs or {}).get("label") or "")
        text, ok = QInputDialog.getText(
            self,
            "Edit Shape Label",
            "Label or signature caption (leave blank to clear):",
            QLineEdit.EchoMode.Normal,
            current,
        )
        if ok:
            doc.exec_cmd("updateShapeAttrs", {"label": text.strip()})

    def _resolve_active_change_id(self, doc: WordDocumentTab) -> Optional[str]:
        if doc.is_ready:
            snap = doc.get_context_snapshot_sync()
            if isinstance(snap, dict):
                snap_cid = str(snap.get("activeChangeId") or "").strip()
                if snap_cid:
                    return snap_cid
            cid = doc._run_js_sync(
                """(() => {
                    const sel = window.getSelection && window.getSelection();
                    const anchor = sel && sel.anchorNode;
                    const el = anchor ? (anchor.nodeType === 1 ? anchor : anchor.parentElement) : null;
                    const hit = el && el.closest ? el.closest('[data-change-id]') : null;
                    return hit ? (hit.getAttribute('data-change-id') || '') : '';
                })()"""
            )
            if cid:
                return str(cid)
        if doc._track_changes:
            first = doc._track_changes[0]
            if isinstance(first, dict):
                return str(first.get("changeId") or first.get("id") or "") or None
        return None

    def _add_comment_to_word_tab(self, doc: WordDocumentTab) -> None:
        text, ok = QInputDialog.getMultiLineText(
            self,
            "New Comment",
            "Enter comment text for the current selection:",
        )
        if not ok or not text.strip():
            return

        cid = comments_manager.next_comment_id(doc._comments, "c")
        res = doc.add_comment_on_selection(cid)
        if not res.get("ok"):
            QMessageBox.information(
                self,
                "Add Comment",
                "Select text or place the cursor inside a word to attach a comment.",
            )
            return

        author, initials, _email = self._author_profile()
        quote = str(res.get("quote") or "")
        thread = {
            "id": cid,
            "author": author,
            "initials": initials,
            "date": comments_manager.now_iso_utc(),
            "text": text.strip(),
            "quote": quote,
            "context": quote,
            "in_table": False,
            "resolved": False,
            "replies": [],
        }
        doc._comments.append(thread)
        doc.set_comments_meta(doc._comments)
        doc.set_dirty(True)
        self.comments_dock.update_comments(doc._comments)
        self.comments_dock.show()
        self.comments_dock.raise_()
        self.comments_dock.highlight_comment(cid)

    def _author_profile(self) -> Tuple[str, str, str]:
        name = str(self.settings.get("comment_author") or "User").strip() or "User"
        initials = (
            str(self.settings.get("author_initials") or "").strip()
            or comments_manager.make_initials(name)
        )
        email = str(self.settings.get("author_email") or "").strip()
        return (name, initials, email)

    def _open_author_profile_dialog(self) -> None:
        name, initials, email = self._author_profile()
        dlg = AuthorProfileDialog(
            name=name,
            initials=initials,
            email=email,
            dark=is_dark_theme(self.settings),
            accent=self._active_accent(),
            parent=self,
        )
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return
        new_name, new_initials, new_email = dlg.values()
        self.settings["comment_author"] = new_name
        self.settings["author_initials"] = new_initials
        self.settings["author_email"] = new_email
        self._persist_settings()
        self.comments_dock.set_author_name(new_name)
        for wtab in self._iter_word_tabs():
            wtab.set_author(new_name)
        self.statusBar().showMessage(f"Author profile updated: {new_name} ({new_initials})", 3500)

    def _open_compare_combine_dialog(self) -> None:
        doc = self._current_word_tab()
        if doc is None:
            QMessageBox.information(
                self,
                "Compare & Combine",
                "Open or select a Word document tab to compare and combine.",
            )
            return
        if doc.source_editor.document().isModified():
            QMessageBox.warning(
                self,
                "Unapplied Markdown",
                "Apply or discard your Markdown source edits before comparing documents.",
            )
            return
        try:
            base_payload = doc.get_payload_sync(strict=True)
        except RuntimeError as exc:
            QMessageBox.warning(self, "Compare & Combine", str(exc))
            return

        dlg = CompareCombineDialog(
            base_title=doc.tab_title or "Document",
            base_payload=base_payload,
            default_dir=self._default_dialog_dir(),
            dark=is_dark_theme(self.settings),
            accent=self._active_accent(),
            parent=self,
        )
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return
        res = dlg.result_data()
        if not isinstance(res, dict):
            return

        merged_doc = res.get("merged_doc")
        merged_comments = list(res.get("merged_comments") or [])
        page_setup = res.get("page_setup") or copy.deepcopy(
            base_payload.get("page_setup") or DEFAULT_PAGE_SETUP
        )
        ast_changes = _extract_ast_track_changes(merged_doc)
        ins_cnt = int(res.get("insertions_count") or 0)
        del_cnt = int(res.get("deletions_count") or 0)

        if dlg.open_as_new():
            new_tab = self.new_document_tab(f"Combined - {doc.tab_title}")
            new_tab.load_payload(
                {
                    "doc": merged_doc,
                    "comments": merged_comments,
                    "page_setup": page_setup,
                }
            )
            new_tab._track_changes = ast_changes
            new_tab.set_dirty(True)
            status_msg = (
                f"Opened combined copy (+{ins_cnt}/-{del_cnt}, {len(merged_comments)} comment threads)"
            )
        else:
            ok = doc.apply_structured_track_changes(merged_doc)
            if not ok:
                QMessageBox.warning(
                    self,
                    "Compare & Combine",
                    "Could not apply tracked changes to the current document.",
                )
                return
            doc._comments = list(merged_comments)
            doc.set_comments_meta(doc._comments)
            doc._track_changes = ast_changes
            doc.set_dirty(True)
            status_msg = (
                f"Combined changes into current document (+{ins_cnt}/-{del_cnt}, {len(doc._comments)} comment threads)"
            )

        self.comments_dock.update_comments(merged_comments)
        self.comments_dock.update_track_changes(ast_changes)
        if ast_changes and not merged_comments:
            self.comments_dock.tabs.setCurrentIndex(1)
        else:
            self.comments_dock.tabs.setCurrentIndex(0)
        self.comments_dock.show()
        self.comments_dock.raise_()
        self.statusBar().showMessage(status_msg, 5000)

    def _prompt_author_name(self) -> None:
        self._open_author_profile_dialog()

    def _on_navigator_heading_clicked(self, index: int) -> None:
        doc = self._current_word_tab()
        if doc is not None:
            doc.scroll_to_heading(index)

    def _on_jump_to_comment(self, cid: str) -> None:
        doc = self._current_word_tab()
        if doc is not None:
            doc.scroll_to_comment(cid)
            self.comments_dock.highlight_comment(cid)

    def _on_comment_reply_submitted(self, cid: str, reply_text: str) -> None:
        doc = self._current_word_tab()
        if doc is None or not reply_text.strip():
            return
        author, initials, _email = self._author_profile()
        for thread in doc._comments:
            if isinstance(thread, dict) and str(thread.get("id") or "") == cid:
                replies = thread.setdefault("replies", [])
                replies.append(
                    {
                        "id": comments_manager.next_comment_id(replies, "r"),
                        "author": author,
                        "initials": initials,
                        "date": comments_manager.now_iso_utc(),
                        "text": reply_text.strip(),
                    }
                )
                break
        doc.set_comments_meta(doc._comments)
        doc.set_dirty(True)
        self.comments_dock.update_comments(doc._comments)

    def _on_comment_resolve_toggled(self, cid: str) -> None:
        doc = self._current_word_tab()
        if doc is None:
            return
        for thread in doc._comments:
            if isinstance(thread, dict) and str(thread.get("id") or "") == cid:
                thread["resolved"] = not bool(thread.get("resolved"))
                break
        doc.set_comments_meta(doc._comments)
        doc.set_dirty(True)
        self.comments_dock.update_comments(doc._comments)

    def _navigate_comment(self, doc: WordDocumentTab, step: int) -> None:
        comments = [
            c
            for c in (doc._comments or [])
            if isinstance(c, dict) and str(c.get("id") or "").strip()
        ]
        if not comments:
            self.statusBar().showMessage("No comments in document.", 2500)
            return
        ids = [str(c["id"]).strip() for c in comments]
        cur_id = str(getattr(self.comments_dock, "_highlighted_comment_id", None) or "").strip()
        if cur_id in ids:
            idx = (ids.index(cur_id) + step) % len(ids)
        else:
            idx = (len(ids) - 1) if step < 0 else 0
        target_id = ids[idx]
        doc.scroll_to_comment(target_id)
        self.comments_dock.show()
        self.comments_dock.raise_()
        self.comments_dock.highlight_comment(target_id)

    def _on_comment_thread_deleted(self, cid: str) -> None:
        doc = self._current_word_tab()
        if doc is None:
            return
        doc._comments = [
            c for c in doc._comments if not (isinstance(c, dict) and str(c.get("id") or "") == cid)
        ]
        if getattr(self.comments_dock, "_highlighted_comment_id", None) == cid:
            self.comments_dock._highlighted_comment_id = None
        doc.remove_comment_mark(cid)
        doc.set_comments_meta(doc._comments)
        doc.set_dirty(True)
        self.comments_dock.update_comments(doc._comments)

    def _on_comment_reply_deleted(self, cid: str, rid: str) -> None:
        doc = self._current_word_tab()
        if doc is None:
            return
        for thread in doc._comments:
            if isinstance(thread, dict) and str(thread.get("id") or "") == cid:
                thread["replies"] = [
                    r
                    for r in (thread.get("replies") or [])
                    if not (isinstance(r, dict) and str(r.get("id") or "") == rid)
                ]
                break
        doc.set_comments_meta(doc._comments)
        doc.set_dirty(True)
        self.comments_dock.update_comments(doc._comments)

    def _on_jump_to_change(self, change_id: str) -> None:
        doc = self._current_word_tab()
        if doc is not None:
            doc.scroll_to_change(change_id)

    def _on_accept_single_change(self, change_id: str) -> None:
        doc = self._current_word_tab()
        if doc is not None:
            doc.accept_change(change_id)

    def _on_reject_single_change(self, change_id: str) -> None:
        doc = self._current_word_tab()
        if doc is not None:
            doc.reject_change(change_id)

    # ------------------------------------------------------------------ Word Context Menu

    def build_word_context_menu(
        self,
        doc: WordDocumentTab,
        snapshot: Optional[dict] = None,
    ) -> QMenu:
        """Build the native right-click QMenu for a WordDocumentTab."""
        snap = snapshot if isinstance(snapshot, dict) else doc.get_context_snapshot_sync()
        sel_text = str(snap.get("selectedText") or "")
        has_sel = bool(snap.get("hasSelection") and sel_text.strip())
        in_table = bool(snap.get("inTable"))
        table_style = str(snap.get("tableStyle") or "modern")
        active_tc_id = str(snap.get("activeChangeId") or "").strip()
        active_tc_kind = str(snap.get("activeChangeKind") or "").strip().lower()
        active_comment_id = str(snap.get("activeCommentId") or "").strip()
        cur_highlight = str(snap.get("highlight") or "").strip().lower()

        misspelled = str(snap.get("misspelledWord") or "").strip()
        sugs = [str(s) for s in (snap.get("spellSuggestions") or []) if str(s).strip()]
        if misspelled and not sugs:
            try:
                sugs = [str(s) for s in get_spell_checker().suggest(misspelled, limit=6) if str(s).strip()]
            except Exception:
                sugs = []
        s_from = snap.get("spellFrom")
        s_to = snap.get("spellTo")
        in_link = bool(snap.get("inLink") or snap.get("linkHref"))
        link_href = str(snap.get("linkHref") or "").strip()
        link_text = str(snap.get("linkText") or "")
        in_image = bool(snap.get("inImage"))
        img_attrs = snap.get("imageAttrs") if isinstance(snap.get("imageAttrs"), dict) else {}
        in_shape = bool(snap.get("inShape"))
        shape_attrs = snap.get("shapeAttrs") if isinstance(snap.get("shapeAttrs"), dict) else {}

        menu = QMenu(self)

        # 1. Spelling section (prepended when right-clicking a misspelled word)
        if misspelled and s_from is not None and s_to is not None:
            def _replace_word(replacement: str) -> None:
                if hasattr(doc, "replace_range_text"):
                    doc.replace_range_text(int(s_from), int(s_to), replacement)

            def _add_to_dict(word: str = misspelled) -> None:
                get_spell_checker().add_to_dictionary(word, async_save=True)
                self._on_dictionary_word_added(word)

            if sugs:
                for sug in sugs:
                    menu.addAction(
                        sug,
                        lambda _chk=False, r=sug: _replace_word(r),
                    )
            else:
                no_sug_act = menu.addAction("(No spelling suggestions)")
                no_sug_act.setEnabled(False)

            menu.addAction(
                f"Add '{misspelled}' to Dictionary",
                lambda _chk=False, w=misspelled: _add_to_dict(w),
            )
            menu.addAction(
                "Ignore in Document",
                lambda _chk=False, w=misspelled: doc.ignore_spellcheck_word(w),
            )
            menu.addSeparator()

        # 2. Contextual Track Changes actions (only when cursor / click is on a tracked change)
        if active_tc_id:
            if active_tc_kind == "insertion":
                accept_lbl, reject_lbl = "Accept Insertion", "Reject Insertion"
            elif active_tc_kind == "deletion":
                accept_lbl, reject_lbl = "Accept Deletion", "Reject Deletion"
            else:
                accept_lbl, reject_lbl = "Accept Change", "Reject Change"
            menu.addAction(
                accept_lbl,
                lambda _chk=False, cid=active_tc_id: doc.accept_change(cid),
            )
            menu.addAction(
                reject_lbl,
                lambda _chk=False, cid=active_tc_id: doc.reject_change(cid),
            )
            menu.addSeparator()

        # 3. Image context actions (when an image is selected)
        if in_image:
            cur_align = str(img_attrs.get("align") or "center")
            cur_wrap = str(img_attrs.get("wrap") or "block")

            align_menu = menu.addMenu("Align Image")
            align_group = QActionGroup(align_menu)
            align_group.setExclusive(True)
            for lbl, key in (("Left", "left"), ("Center", "center"), ("Right", "right")):
                act = QAction(lbl, align_menu)
                act.setCheckable(True)
                act.setChecked(cur_align == key)
                act.triggered.connect(lambda _chk=False, k=key: doc.exec_cmd("setImageAlign", {"align": k}))
                align_group.addAction(act)
                align_menu.addAction(act)

            wrap_menu = menu.addMenu("Text Wrapping")
            wrap_group = QActionGroup(wrap_menu)
            wrap_group.setExclusive(True)
            for lbl, key in (
                ("Block (Top && Bottom)", "block"),
                ("Float Left (Text Wraps Right)", "left"),
                ("Float Right (Text Wraps Left)", "right"),
            ):
                act = QAction(lbl, wrap_menu)
                act.setCheckable(True)
                act.setChecked(cur_wrap == key)
                act.triggered.connect(lambda _chk=False, k=key: doc.exec_cmd("setImageWrap", {"wrap": k}))
                wrap_group.addAction(act)
                wrap_menu.addAction(act)

            size_menu = menu.addMenu("Image Size")
            for lbl, preset in (
                ("25% Page Width", 25),
                ("50% Page Width", 50),
                ("75% Page Width", 75),
                ("100% Page Width", 100),
                ("Original Size", "reset"),
            ):
                size_menu.addAction(
                    lbl,
                    lambda _chk=False, p=preset: doc.exec_cmd("setImageSizePreset", {"preset": p}),
                )

            menu.addAction("Move Image Up", lambda: doc.exec_cmd("moveImageUp"))
            menu.addAction("Move Image Down", lambda: doc.exec_cmd("moveImageDown"))
            irot_menu = menu.addMenu("Rotate Image")
            irot_menu.addAction("Rotate Right 90°", lambda: doc.exec_cmd("rotateImage", {"delta": 90}))
            irot_menu.addAction("Rotate Left 90°", lambda: doc.exec_cmd("rotateImage", {"delta": -90}))
            irot_menu.addAction("Rotate 180°", lambda: doc.exec_cmd("rotateImage", {"delta": 180}))
            irot_menu.addSeparator()
            irot_menu.addAction("Reset Rotation (0°)", lambda: doc.exec_cmd("setImageRotation", {"rotation": 0}))
            menu.addSeparator()
            menu.addAction(
                "Edit Caption && Alt Text...",
                lambda _chk=False, ia=dict(img_attrs): self._edit_selected_image_metadata(doc, ia),
            )
            menu.addAction("Replace Image...", lambda: self._replace_selected_image(doc))
            menu.addAction(
                "Save Image As...",
                lambda _chk=False, ia=dict(img_attrs): self._save_selected_image_as(ia),
            )
            menu.addAction("Delete Image", lambda: doc.exec_cmd("deleteSelectedImage"))
            menu.addSeparator()

        # 4. Shape / Line context actions (when a shape or line is selected)
        if in_shape:
            cur_stype = str(shape_attrs.get("shapeType") or "hline")
            cur_sstyle = str(shape_attrs.get("strokeStyle") or "solid")
            cur_sw = int(shape_attrs.get("strokeWidth") or 2)
            cur_salign = str(shape_attrs.get("align") or "center")
            cur_swrap = str(shape_attrs.get("wrap") or "block")

            stype_menu = menu.addMenu("Shape Type")
            stype_group = QActionGroup(stype_menu)
            stype_group.setExclusive(True)
            for lbl, key in (
                ("Horizontal Line", "hline"),
                ("Vertical Line", "vline"),
                ("Arrow", "arrow"),
                ("Rectangle Box", "rect"),
                ("Rounded Box", "roundRect"),
                ("Circle / Oval", "ellipse"),
            ):
                act = QAction(lbl, stype_menu)
                act.setCheckable(True)
                act.setChecked(cur_stype == key)
                act.triggered.connect(lambda _chk=False, k=key: doc.exec_cmd("updateShapeAttrs", {"shapeType": k}))
                stype_group.addAction(act)
                stype_menu.addAction(act)

            sstyle_menu = menu.addMenu("Line Style")
            sstyle_group = QActionGroup(sstyle_menu)
            sstyle_group.setExclusive(True)
            for lbl, key in (("Solid", "solid"), ("Dashed", "dashed"), ("Dotted", "dotted"), ("Double", "double")):
                act = QAction(lbl, sstyle_menu)
                act.setCheckable(True)
                act.setChecked(cur_sstyle == key)
                act.triggered.connect(lambda _chk=False, k=key: doc.exec_cmd("updateShapeAttrs", {"strokeStyle": k}))
                sstyle_group.addAction(act)
                sstyle_menu.addAction(act)

            sw_menu = menu.addMenu("Line Thickness")
            sw_group = QActionGroup(sw_menu)
            sw_group.setExclusive(True)
            for px_val in (1, 2, 3, 5):
                act = QAction(f"{px_val} px", sw_menu)
                act.setCheckable(True)
                act.setChecked(cur_sw == px_val)
                act.triggered.connect(lambda _chk=False, wv=px_val: doc.exec_cmd("updateShapeAttrs", {"strokeWidth": wv}))
                sw_group.addAction(act)
                sw_menu.addAction(act)

            salign_menu = menu.addMenu("Align Shape")
            salign_group = QActionGroup(salign_menu)
            salign_group.setExclusive(True)
            for lbl, key in (("Left", "left"), ("Center", "center"), ("Right", "right")):
                act = QAction(lbl, salign_menu)
                act.setCheckable(True)
                act.setChecked(cur_salign == key)
                act.triggered.connect(lambda _chk=False, k=key: doc.exec_cmd("setShapeAlign", {"align": k}))
                salign_group.addAction(act)
                salign_menu.addAction(act)

            swrap_menu = menu.addMenu("Text Wrapping")
            swrap_group = QActionGroup(swrap_menu)
            swrap_group.setExclusive(True)
            for lbl, key in (
                ("Block (Top && Bottom)", "block"),
                ("Float Left (Text Wraps Right)", "left"),
                ("Float Right (Text Wraps Left)", "right"),
            ):
                act = QAction(lbl, swrap_menu)
                act.setCheckable(True)
                act.setChecked(cur_swrap == key)
                act.triggered.connect(lambda _chk=False, k=key: doc.exec_cmd("setShapeWrap", {"wrap": k}))
                swrap_group.addAction(act)
                swrap_menu.addAction(act)

            menu.addAction("Move Shape Up", lambda: doc.exec_cmd("moveShapeUp"))
            menu.addAction("Move Shape Down", lambda: doc.exec_cmd("moveShapeDown"))
            srot_menu = menu.addMenu("Rotate Shape")
            srot_menu.addAction("Rotate Right 90°", lambda: doc.exec_cmd("rotateShape", {"delta": 90}))
            srot_menu.addAction("Rotate Left 90°", lambda: doc.exec_cmd("rotateShape", {"delta": -90}))
            srot_menu.addAction("Rotate +45°", lambda: doc.exec_cmd("rotateShape", {"delta": 45}))
            srot_menu.addSeparator()
            for lbl, deg in (("0° (Right)", 0), ("90° (Down)", 90), ("180° (Left)", 180), ("270° (Up)", 270)):
                srot_menu.addAction(lbl, lambda _chk=False, d_val=deg: doc.exec_cmd("setShapeRotation", {"rotation": d_val}))
            menu.addSeparator()
            menu.addAction(
                "Edit Shape Label...",
                lambda _chk=False, sa=dict(shape_attrs): self._edit_selected_shape_label(doc, sa),
            )
            menu.addAction("Delete Shape", lambda: doc.exec_cmd("deleteSelectedShape"))
            menu.addSeparator()

        # 5. Hyperlink actions (when cursor / click is on a link)
        if in_link and link_href:
            def _open_link(u: str = link_href, t: WordDocumentTab = doc) -> None:
                if u.startswith("#"):
                    t._run_js(f"window.editorAPI && window.editorAPI.openLink({json.dumps(u)});")
                else:
                    t._on_open_link_requested(u)

            menu.addAction("Open Hyperlink", _open_link)
            menu.addAction(
                "Edit Hyperlink...",
                lambda _chk=False, t=doc, u=link_href, tx=link_text: self._open_hyperlink_dialog(
                    t, prefill_href=u, prefill_text=tx
                ),
            )
            menu.addAction(
                "Copy Link Address",
                lambda _chk=False, u=link_href: QApplication.clipboard().setText(u),
            )
            menu.addAction("Remove Hyperlink", lambda: doc.exec_cmd("unsetLink", None))
            menu.addSeparator()

        # 6. Clipboard actions (pruned)
        act_cut = menu.addAction(
            "Cut",
            lambda: doc.trigger_web_action(QWebEnginePage.WebAction.Cut),
        )
        act_cut.setEnabled(has_sel)
        act_copy = menu.addAction(
            "Copy",
            lambda: doc.trigger_web_action(QWebEnginePage.WebAction.Copy),
        )
        act_copy.setEnabled(has_sel)
        menu.addAction(
            "Paste",
            lambda: doc.trigger_web_action(QWebEnginePage.WebAction.Paste),
        )
        menu.addAction(
            "Paste as Plain Text",
            lambda: doc.trigger_web_action(QWebEnginePage.WebAction.PasteAndMatchStyle),
        )

        # 7. Highlight, Formatting, and contextual Table submenus
        menu.addSeparator()
        hl_menu = menu.addMenu("Highlight")
        for name, hex_c in _HIGHLIGHT_SWATCHES:
            hl_act = QAction(
                make_color_bar_icon(hex_c, size=14, mode="swatch"),
                name,
                hl_menu,
            )
            hl_act.setCheckable(True)
            hl_act.setChecked(cur_highlight == hex_c.lower())
            hl_act.triggered.connect(
                lambda _chk=False, col=hex_c: doc.exec_cmd("setHighlight", {"color": col})
            )
            hl_menu.addAction(hl_act)
        hl_menu.addSeparator()
        hl_menu.addAction("Remove Highlight", lambda: doc.exec_cmd("unsetHighlight", None))

        fmt_menu = menu.addMenu("Formatting")
        fmt_menu.addAction("Bold", lambda: doc.exec_cmd("toggleBold"))
        fmt_menu.addAction("Italic", lambda: doc.exec_cmd("toggleItalic"))
        fmt_menu.addAction("Underline", lambda: doc.exec_cmd("toggleUnderline"))
        fmt_menu.addAction("Strikethrough", lambda: doc.exec_cmd("toggleStrike"))
        fmt_menu.addSeparator()
        fmt_menu.addAction("Clear Formatting", lambda: doc.exec_cmd("clearFormatting"))

        if in_table:
            tbl_menu = menu.addMenu("Table")
            tbl_menu.addAction("Add Row Above", lambda: doc.exec_cmd("tableAddRowBefore"))
            tbl_menu.addAction("Add Row Below", lambda: doc.exec_cmd("tableAddRowAfter"))
            tbl_menu.addAction("Add Column Left", lambda: doc.exec_cmd("tableAddColBefore"))
            tbl_menu.addAction("Add Column Right", lambda: doc.exec_cmd("tableAddColAfter"))
            tbl_menu.addSeparator()
            tbl_menu.addAction("Delete Row", lambda: doc.exec_cmd("tableDeleteRow"))
            tbl_menu.addAction("Delete Column", lambda: doc.exec_cmd("tableDeleteCol"))
            tbl_menu.addSeparator()
            tbl_menu.addAction("Merge Cells", lambda: doc.exec_cmd("tableMergeCells"))
            tbl_menu.addAction("Split Cell", lambda: doc.exec_cmd("tableSplitCell"))
            tbl_menu.addAction("Toggle Header Row", lambda: doc.exec_cmd("tableToggleHeaderRow"))
            tbl_menu.addSeparator()
            tbl_menu.addAction("Cell Shading…", lambda: self._set_table_cell_shading(doc))
            tbl_menu.addAction("Clear Cell Shading", lambda: doc.exec_cmd("tableSetCellBg", {"color": ""}))
            tbl_menu.addSeparator()
            style_menu = tbl_menu.addMenu("Table Style")
            style_group = QActionGroup(style_menu)
            style_group.setExclusive(True)
            for label, key in _TABLE_STYLE_PRESETS:
                st_act = QAction(label, style_menu)
                st_act.setCheckable(True)
                st_act.setChecked(table_style == key)
                st_act.triggered.connect(
                    lambda _chk=False, k=key: doc.exec_cmd("setTableStyle", {"tableStyle": k})
                )
                style_group.addAction(st_act)
                style_menu.addAction(st_act)
            tbl_menu.addSeparator()
            tbl_menu.addAction("Delete Table", lambda: doc.exec_cmd("deleteTable"))

        # 8. Insert Link & Comments
        menu.addSeparator()
        if not in_link:
            menu.addAction(
                "Insert Hyperlink...",
                lambda _chk=False, t=doc: self._open_hyperlink_dialog(t),
            )
        menu.addAction("Add Comment...", lambda: self._add_comment_to_word_tab(doc))
        if active_comment_id:
            menu.addAction(
                "Open Comment",
                lambda _chk=False, cid=active_comment_id: self._on_word_comment_clicked(doc, cid),
            )

        # 9. Compact AI Actions & Read Aloud submenus
        menu.addSeparator()
        ai_menu = menu.addMenu("AI Actions")
        enabled_actions = list(self.ai_dock.settings.get_enabled_context_actions() or [])
        has_transfer = any(
            isinstance(a, dict)
            and (
                str(a.get("name") or "").strip().lower() == "transfer to chat"
                or (
                    not str(a.get("prompt") or "").strip()
                    and "transfer" in str(a.get("name") or "").lower()
                )
            )
            for a in enabled_actions
        )
        if not has_transfer:
            act_transfer = ai_menu.addAction(
                "Transfer to Chat",
                lambda _chk=False, t=sel_text: self._context_transfer_to_chat(t),
            )
            act_transfer.setEnabled(has_sel)

        for action_item in enabled_actions:
            if not isinstance(action_item, dict):
                continue
            name = str(action_item.get("name") or "AI Action").strip() or "AI Action"
            prompt = str(action_item.get("prompt") or "")
            if not prompt.strip() and "transfer" in name.lower():
                act = ai_menu.addAction(
                    name,
                    lambda _chk=False, t=sel_text: self._context_transfer_to_chat(t),
                )
            else:
                act = ai_menu.addAction(
                    name,
                    lambda _chk=False, a=dict(action_item), t=sel_text: self._context_run_ai_action(
                        a, t
                    ),
                )
            act.setEnabled(has_sel)

        ai_menu.addSeparator()
        act_rewrite = ai_menu.addAction(
            "Suggest Rewrite (Track Changes)",
            lambda _chk=False, t=sel_text: self._trigger_ai_rewrite_prompt(doc, explicit_text=t),
        )
        act_rewrite.setEnabled(bool(has_sel or doc is not None))
        ai_menu.addAction(
            "Customize AI Actions...",
            lambda: self._handle_action("ai_settings", {"tab": 2}),
        )

        tts_menu = menu.addMenu("Read Aloud")
        act_read_sel = tts_menu.addAction(
            "Read Selection Aloud",
            lambda _chk=False, t=sel_text: self._tts_read_selection(explicit_text=t),
        )
        act_read_sel.setEnabled(has_sel)
        tts_menu.addAction("Read Document Aloud", self._tts_read_document)
        tts_menu.addAction("Stop Reading", lambda: self._handle_action("tts_stop", None))

        return menu

    def _show_word_context_menu(self, doc: WordDocumentTab, global_pos: QPoint) -> None:
        def _open(snapshot: dict) -> None:
            if doc._is_closed:
                return
            if self._active_context_menu is not None:
                try:
                    self._active_context_menu.close()
                    self._active_context_menu.deleteLater()
                except Exception:
                    pass
                self._active_context_menu = None
            menu = self.build_word_context_menu(doc, snapshot=snapshot)
            self._active_context_menu = menu
            menu.popup(global_pos)

        doc.get_context_snapshot_async(_open)

    def _context_transfer_to_chat(self, selected_text: str) -> None:
        self.ai_dock.show()
        self.ai_dock.raise_()
        self.ai_dock.stage_quoted_selection(selected_text)

    def _context_run_ai_action(self, action_dict: dict, selected_text: str) -> None:
        self.ai_dock.show()
        self.ai_dock.raise_()
        self.ai_dock.run_context_action(
            str((action_dict or {}).get("name") or "AI Action"),
            str((action_dict or {}).get("prompt") or ""),
            selected_text,
        )

    # ------------------------------------------------------------------ AI Integration

    def _tab_doc_key(self, tab: Optional[QWidget]) -> Optional[str]:
        if isinstance(tab, WordDocumentTab):
            return tab.file_path or tab.source_file_path or f"untitled:{id(tab)}"
        if isinstance(tab, QtSpreadsheetTab):
            return tab.file_path or f"sheet:{id(tab)}"
        return None

    def _tab_clean_title(self, tab: Optional[QWidget]) -> str:
        if isinstance(tab, WordDocumentTab):
            return os.path.basename(tab.file_path) if tab.file_path else (tab.tab_title or "Untitled")
        if isinstance(tab, QtSpreadsheetTab):
            return self._tab_display_name(tab)
        return ""

    def _extract_tab_context(
        self, tab: Optional[QWidget], include_comments: bool = True, **options
    ) -> Tuple[Optional[str], str, str, bool]:
        if isinstance(tab, WordDocumentTab):
            doc_key = self._tab_doc_key(tab)
            title = self._tab_clean_title(tab)
            from core.ai_context import document_context
            ctx = document_context(tab.get_payload_sync(strict=True),
                                   include_comments=include_comments, **options)
            return (doc_key, title, ctx, False)

        if isinstance(tab, QtSpreadsheetTab):
            doc_key = self._tab_doc_key(tab)
            title = self._tab_clean_title(tab)
            options.pop('revisions', None)
            ctx = tab.get_ai_context(**options)
            return (doc_key, title, ctx, True)

        return (None, "", "", False)

    def _extract_tab_context_size(
        self, tab: Optional[QWidget], include_comments: bool = True
    ) -> Tuple[Optional[str], int, bool]:
        if isinstance(tab, WordDocumentTab):
            doc_key = self._tab_doc_key(tab)
            char_count = tab.get_cached_char_count()
            comments = list(getattr(tab, "_comments", None) or [])
            if include_comments and comments:
                for c in comments:
                    if not isinstance(c, dict):
                        continue
                    char_count += (
                        len(str(c.get("text") or ""))
                        + len(str(c.get("quote") or ""))
                        + len(str(c.get("author") or ""))
                        + 32
                    )
                    for r in c.get("replies") or []:
                        if isinstance(r, dict):
                            char_count += (
                                len(str(r.get("text") or ""))
                                + len(str(r.get("author") or ""))
                                + 20
                            )
            return (doc_key, char_count, False)

        if isinstance(tab, QtSpreadsheetTab):
            doc_key = self._tab_doc_key(tab)
            char_cnt = (
                tab.get_cached_context_char_count()
                if hasattr(tab, "get_cached_context_char_count")
                else len(tab.get_ai_context())
            )
            return (doc_key, char_cnt, True)

        return (None, 0, False)

    def _provide_ai_context(self, include_comments: bool = True, **options) -> Tuple[Optional[str], str, str, bool]:
        return self._extract_tab_context(self._current_tab(), include_comments=include_comments, **options)

    def _provide_ai_context_size(self, include_comments: bool = True) -> Tuple[Optional[str], int, bool]:
        return self._extract_tab_context_size(self._current_tab(), include_comments=include_comments)

    def _list_open_tabs_for_ai(self, include_comments: bool = True) -> List[Dict[str, Any]]:
        tabs: List[Dict[str, Any]] = []
        for i in range(self.tab_widget.count()):
            w = self.tab_widget.widget(i)
            if not isinstance(w, (WordDocumentTab, QtSpreadsheetTab)):
                continue
            key = self._tab_doc_key(w)
            title = self._tab_clean_title(w)
            _, char_count, is_sheet = self._extract_tab_context_size(w, include_comments=include_comments)
            tabs.append(
                {
                    "key": key,
                    "title": title,
                    "is_spreadsheet": is_sheet,
                    "char_count": int(char_count or 0),
                }
            )
        return tabs

    def _provide_tab_context_by_key(
        self, tab_key: str, include_comments: bool = True, **options
    ) -> Optional[Tuple[Optional[str], str, str, bool]]:
        if not tab_key:
            return None
        for i in range(self.tab_widget.count()):
            w = self.tab_widget.widget(i)
            if self._tab_doc_key(w) == tab_key:
                return self._extract_tab_context(w, include_comments=include_comments, reference=True, **options)
        return None

    def _trigger_ai_rewrite_prompt(
        self,
        doc: WordDocumentTab,
        explicit_text: Optional[str] = None,
    ) -> None:
        self.ai_dock.show()
        self.ai_dock.raise_()
        sel = (explicit_text or "").strip() or doc.get_selected_text_sync().strip()
        if sel:
            prompt = (
                "Please rewrite the following selected excerpt for clarity, flow, and conciseness. "
                "Keep the same number of paragraphs. Return only the revised text:\n\n"
                f"```text\n{sel}\n```"
            )
        else:
            if not self.ai_dock.include_doc_cb.isChecked():
                self.statusBar().showMessage("Enable Include Document before sending a full-document rewrite.", 8000)
            prompt = (
                "Please suggest an improved rewrite of the current document for clarity and flow. "
                "Return only the revised Markdown text."
            )
        self.ai_dock.input_edit.setPlainText(prompt)
        self.ai_dock.input_edit.setFocus()

    def _on_ai_suggest_track_changes(self, ai_text: str) -> None:
        doc = self._current_word_tab()
        if doc is None:
            QMessageBox.information(
                self,
                "Suggest Track Changes",
                "Switch to a Word document tab to apply AI rewrite suggestions as Track Changes.",
            )
            return

        revised = extract_ai_rewrite_text(ai_text or "")
        if not revised.strip():
            return

        try:
            selected = doc.get_selected_text_sync(strict=True)
        except RuntimeError as exc:
            self.statusBar().showMessage(str(exc), 6000)
            return
        if selected:
            # Preserve paragraph boundaries where possible; fall back to AST diff preview if needed.
            norm_selected = selected.replace("\r\n", "\n")
            norm_revised = revised.replace("\r\n", "\n")
            before = norm_selected.split("\n")
            after = norm_revised.split("\n")
            aligned_pairs: Optional[List[Tuple[str, str]]] = None
            if len(before) == len(after):
                aligned_pairs = list(zip(before, after))
            else:
                collapsed_after = re.sub(r"\n{2,}", "\n", norm_revised).split("\n")
                if len(before) == len(collapsed_after):
                    aligned_pairs = list(zip(before, collapsed_after))
                else:
                    compact_before = [line for line in before if line != ""]
                    compact_after = [line for line in after if line != ""]
                    if compact_before and len(compact_before) == len(compact_after):
                        pairs: List[Tuple[str, str]] = []
                        after_iter = iter(compact_after)
                        for b_line in before:
                            if b_line == "":
                                pairs.append(("", ""))
                            else:
                                pairs.append((b_line, next(after_iter)))
                        aligned_pairs = pairs

            ok = False
            if aligned_pairs is not None:
                hunks = []
                for index, (old, new) in enumerate(aligned_pairs):
                    if index:
                        hunks.append({"op": "equal", "text": "\n"})
                    hunks.extend(compute_track_change_hunks(old, new, author="AI Assistant"))
                ok = doc.apply_ai_suggestion(hunks, replace_selection=True)
            if ok:
                summary_msg = "Applied AI rewrite as Track Changes"
            else:
                try:
                    payload = doc.get_payload_sync(strict=True)
                except RuntimeError as exc:
                    self.statusBar().showMessage(str(exc), 6000)
                    return
                blocks = list((payload.get("doc") or {}).get("content") or [])
                sel_norm = re.sub(r"\s+", " ", norm_selected).strip()
                match_span: Optional[Tuple[int, int]] = None
                if sel_norm and blocks:
                    block_texts = [re.sub(r"\s+", " ", _pm_block_plain_for_selection(b)).strip() for b in blocks]
                    for start_i in range(len(blocks)):
                        acc_parts: List[str] = []
                        for end_j in range(start_i + 1, len(blocks) + 1):
                            if block_texts[end_j - 1]:
                                acc_parts.append(block_texts[end_j - 1])
                            joined = " ".join(acc_parts)
                            if joined == sel_norm:
                                match_span = (start_i, end_j)
                                break
                            if len(joined) > len(sel_norm) and not sel_norm.startswith(joined):
                                break
                        if match_span is not None:
                            break
                if match_span is not None:
                    s_idx, e_idx = match_span
                    sub_payload = {
                        "doc": {"type": "doc", "content": blocks[s_idx:e_idx]},
                        "comments": [],
                        "page_setup": payload.get("page_setup") or {},
                    }
                    diff_result = compute_ast_track_changes(
                        sub_payload,
                        revised,
                        author="AI Assistant",
                    )
                    merged_blocks = list((diff_result.get("merged_doc") or {}).get("content") or [])
                    target_merged_doc = {
                        "type": "doc",
                        "content": blocks[:s_idx] + merged_blocks + blocks[e_idx:],
                    }
                else:
                    self.statusBar().showMessage(
                        "Rewrite skipped. Could not map AI track changes to the current selection.",
                        8000,
                    )
                    return

                if not self._headless:
                    dlg = AIDiffPreviewDialog(
                        diff_result,
                        dark=is_dark_theme(self.settings),
                        accent=self._active_accent(),
                        parent=self,
                    )
                    if dlg.exec() != QDialog.DialogCode.Accepted:
                        return
                ok = doc.apply_structured_track_changes(target_merged_doc)
                if not ok:
                    self.statusBar().showMessage(
                        "Rewrite skipped. Could not apply AI track changes to selection.", 8000
                    )
                    return
                summary_msg = (
                    f"Applied AI Track Changes "
                    f"(+{diff_result['insertions_count']}/-{diff_result['deletions_count']})"
                )
        else:
            try:
                payload = doc.get_payload_sync(strict=True)
            except RuntimeError as exc:
                self.statusBar().showMessage(str(exc), 6000)
                return
            diff_result = compute_ast_track_changes(
                payload,
                revised,
                author="AI Assistant",
            )
            if not self._headless:
                dlg = AIDiffPreviewDialog(
                    diff_result,
                    dark=is_dark_theme(self.settings),
                    accent=self._active_accent(),
                    parent=self,
                )
                if dlg.exec() != QDialog.DialogCode.Accepted:
                    return
            ok = doc.apply_structured_track_changes(diff_result["merged_doc"])
            summary_msg = (
                f"Applied AI Track Changes "
                f"(+{diff_result['insertions_count']}/-{diff_result['deletions_count']})"
            )

        if ok:
            self.comments_dock.show()
            self.comments_dock.raise_()
            self.comments_dock.tabs.setCurrentIndex(1)
            self.statusBar().showMessage(summary_msg, 4000)

    def _on_ai_insert_at_cursor(self, ai_text: str) -> None:
        doc = self._current_word_tab()
        if doc is None:
            QMessageBox.information(
                self,
                "Insert at Cursor",
                "Switch to a Word document tab to insert text at the cursor.",
            )
            return
        doc.insert_text_at_cursor(ai_text or "")

    def _on_ai_apply_comment_actions(self, ai_text: str) -> None:
        doc = self._current_word_tab()
        if doc is None:
            QMessageBox.information(
                self,
                "Apply Comment Updates",
                "Switch to a Word document tab to apply AI comment replies or updates.",
            )
            return

        actions = extract_ai_comment_actions(ai_text or "")
        if not actions:
            self.statusBar().showMessage("No structured comment actions found in AI reply.", 3500)
            return

        by_id: Dict[str, dict] = {
            str(c.get("id") or "").strip().lower(): c
            for c in (doc._comments or [])
            if isinstance(c, dict) and str(c.get("id") or "").strip()
        }

        applied = 0
        unanchored = 0
        last_cid: Optional[str] = None
        ai_author = "AI Assistant"
        ai_initials = comments_manager.make_initials(ai_author)

        for act in actions:
            kind = act.get("action")
            if kind in ("reply", "resolve", "edit"):
                cid = str(act.get("comment_id") or "").strip()
                thread = by_id.get(cid.lower())
                if thread is None:
                    continue
                if kind == "reply":
                    replies = thread.setdefault("replies", [])
                    replies.append(
                        {
                            "id": comments_manager.next_comment_id(replies, "r"),
                            "author": ai_author,
                            "initials": ai_initials,
                            "date": comments_manager.now_iso_utc(),
                            "text": str(act.get("text") or "").strip(),
                        }
                    )
                    applied += 1
                    last_cid = str(thread.get("id") or cid)
                elif kind == "resolve":
                    thread["resolved"] = bool(act.get("resolved", True))
                    applied += 1
                    last_cid = str(thread.get("id") or cid)
                elif kind == "edit":
                    thread["text"] = str(act.get("text") or "").strip()
                    applied += 1
                    last_cid = str(thread.get("id") or cid)
            elif kind == "add":
                new_cid = comments_manager.next_comment_id(doc._comments, "c")
                quote = str(act.get("quote") or "").strip()
                text = str(act.get("text") or "").strip()
                if not text:
                    continue
                res: Dict[str, Any] = {"ok": False, "commentId": new_cid, "quote": quote}
                sel_text = (doc.get_selected_text_sync() or "").strip()
                if quote:
                    res = doc.add_comment_on_quote(new_cid, quote)
                    if not res.get("ok") and sel_text and quote.lower() == sel_text.lower():
                        res = doc.add_comment_on_selection(new_cid)
                elif sel_text:
                    res = doc.add_comment_on_selection(new_cid)
                if res.get("ok") and not quote:
                    quote = str(res.get("quote") or sel_text)
                anchored = bool(res.get("ok"))
                if not anchored:
                    unanchored += 1
                thread = {
                    "id": new_cid,
                    "author": ai_author,
                    "initials": ai_initials,
                    "date": comments_manager.now_iso_utc(),
                    "text": text,
                    "quote": quote,
                    "context": quote,
                    "in_table": False,
                    "resolved": False,
                    "anchored": anchored,
                    "replies": [],
                }
                doc._comments.append(thread)
                by_id[new_cid.lower()] = thread
                applied += 1
                last_cid = new_cid

        if applied > 0:
            doc.set_comments_meta(doc._comments)
            doc.set_dirty(True)
            self.comments_dock.update_comments(doc._comments)
            self.comments_dock.show()
            self.comments_dock.raise_()
            self.comments_dock.tabs.setCurrentIndex(0)
            if last_cid:
                self.comments_dock.highlight_comment(last_cid)
            msg = f"Applied {applied} AI comment update(s)"
            if unanchored:
                msg += f" ({unanchored} unanchored)"
            self.statusBar().showMessage(msg, 4000)
        else:
            self.statusBar().showMessage("No matching comment threads found for AI comment updates.", 3500)

    def _on_ai_apply_sheet_patch(self, ai_text: str) -> None:
        sheet = self._current_sheet_tab()
        if sheet is None:
            QMessageBox.information(
                self,
                "Apply to Sheet",
                "Switch to a Spreadsheet tab to apply AI cell edits.",
            )
            return
        applied, msg = sheet.apply_ai_patch(ai_text)
        self.statusBar().showMessage(msg, 4000)
        if applied == 0 and msg and msg != "Cancelled.":
            QMessageBox.information(self, "Apply to Sheet", msg)

    # ------------------------------------------------------------------ TTS Dictation

    def _on_tts_status_threadsafe(self, msg: str) -> None:
        self._ttsStatusSignal.emit(str(msg))

    def _on_tts_state_threadsafe(self, speaking: bool) -> None:
        self._ttsStateSignal.emit(bool(speaking))

    def _on_tts_status_ui(self, msg: str) -> None:
        text = str(msg or "").strip()
        if not text:
            return
        lower = text.lower()
        is_terminal = (
            lower in ("ready", "dictation complete", "dictation stopped", "nothing readable to dictate.")
            or lower.startswith("tts error:")
            or lower.startswith("audio playback error:")
            or lower.startswith("saved custom voice")
        )
        if is_terminal:
            self.set_process_activity("dictation", False, text)
            self.ribbon.setDictationState(False)
        else:
            self.set_process_activity("dictation", True, text)
            self.ribbon.setDictationState(True, text)

    def _on_tts_state_ui(self, speaking: bool) -> None:
        if speaking:
            cur_msg = self._active_processes.get("dictation") or "Preparing dictation..."
            self.set_process_activity("dictation", True, cur_msg)
            self.ribbon.setDictationState(True, cur_msg)
        else:
            self.set_process_activity("dictation", False)
            self.ribbon.setDictationState(False)

    def _tts_ensure_available(self) -> bool:
        if not TTS_AVAILABLE or self.tts_manager is None:
            QMessageBox.information(
                self,
                "Dictation Unavailable",
                "The TTS dictation module is unavailable because optional audio dependencies are missing.",
            )
            return False
        if not REVERB_TTS_AVAILABLE and not self.tts_manager.settings.voice_id.startswith("windows:"):
            QMessageBox.information(
                self,
                "Reverb-TTS Not Installed",
                "The 'reverb-tts' package is not installed in this environment.\n"
                "You can still configure Dictation Properties, or install reverb-tts to enable speech synthesis.",
            )
            return False
        return True

    def _tts_read_selection(self, explicit_text: Optional[str] = None) -> None:
        if not self._tts_ensure_available():
            return

        text_to_speak = (explicit_text or "").strip()
        clean_md = True

        if not text_to_speak:
            doc = self._current_word_tab()
            if doc is not None:
                text_to_speak = doc.get_selected_text_sync().strip()
                if not text_to_speak:
                    QMessageBox.information(
                        self,
                        "Read Selection",
                        "Please select text in the document to read aloud.",
                    )
                    return
            else:
                sheet = self._current_sheet_tab()
                if sheet is not None:
                    text_to_speak = sheet.speech_text(selection=True)
                    clean_md = False
                    if not text_to_speak:
                        QMessageBox.information(self, "Read Selection", "Selected cells are empty.")
                        return
                else:
                    return

        self._pause_stt_for_tts()
        self.set_process_activity("dictation", True, "Preparing dictation...")
        self.ribbon.setDictationState(True, "Preparing dictation...")
        QApplication.processEvents()
        started = self.tts_manager.speak(text_to_speak, clean_markdown=clean_md, tag="selection")
        if not started:
            self.set_process_activity("dictation", False)
            self.ribbon.setDictationState(False)

    def _tts_read_document(self) -> None:
        if not self._tts_ensure_available():
            return

        text_to_speak = ""
        doc = self._current_word_tab()
        if doc is not None:
            text_to_speak = doc.get_markdown_sync(include_deleted=False, include_comments=False)
            if not text_to_speak.strip():
                QMessageBox.information(self, "Read Document", "The document is empty.")
                return
        else:
            sheet = self._current_sheet_tab()
            if sheet is not None:
                text_to_speak = sheet.speech_text()
                if not text_to_speak.strip():
                    QMessageBox.information(self, "Read Document", "The spreadsheet is empty.")
                    return
            else:
                return

        self._pause_stt_for_tts()
        self.set_process_activity("dictation", True, "Preparing document dictation...")
        self.ribbon.setDictationState(True, "Preparing document dictation...")
        QApplication.processEvents()
        started = self.tts_manager.speak(text_to_speak, clean_markdown=doc is not None, tag="document")
        if not started:
            self.set_process_activity("dictation", False)
            self.ribbon.setDictationState(False)

    def _tts_read_last_ai(self) -> None:
        if not self._tts_ensure_available():
            return
        reply = self.ai_dock.get_last_assistant_reply().strip()
        if not reply:
            QMessageBox.information(self, "Read AI Reply", "No assistant reply is available yet.")
            return
        self._pause_stt_for_tts()
        self.set_process_activity("dictation", True, "Preparing AI reply dictation...")
        self.ribbon.setDictationState(True, "Preparing AI reply dictation...")
        QApplication.processEvents()
        started = self.tts_manager.speak(reply, clean_markdown=True, tag="ai_reply")
        if not started:
            self.set_process_activity("dictation", False)
            self.ribbon.setDictationState(False)

    def _on_ai_reply_auto_read(self, reply_text: str) -> None:
        text = str(reply_text or "").strip()
        if not text:
            return
        if (
            TTS_AVAILABLE
            and self.tts_manager is not None
            and bool(getattr(self.tts_manager.settings, "auto_read_ai_replies", False))
            and (REVERB_TTS_AVAILABLE or self.tts_manager.settings.voice_id.startswith("windows:"))
        ):
            self._pause_stt_for_tts()
            self.set_process_activity("dictation", True, "Reading AI reply...")
            self.ribbon.setDictationState(True, "Reading AI reply...")
            started = self.tts_manager.speak(text, clean_markdown=True, tag="ai_reply")
            if not started:
                self.set_process_activity("dictation", False)
                self.ribbon.setDictationState(False)

    # ------------------------------------------------------------------ Speak-to-Text (Earlybird-29M)

    def _ensure_stt_manager(self) -> Any:
        if self._stt_manager is None:
            from core.stt_engine import get_stt_manager

            mgr = get_stt_manager()
            mgr.add_state_listener(self._on_stt_state_threadsafe)
            mgr.add_status_listener(self._on_stt_status_threadsafe)
            mgr.add_level_listener(self._on_stt_level_threadsafe)
            mgr.add_partial_listener(self._on_stt_partial_threadsafe)
            mgr.add_commit_listener(self._on_stt_commit_threadsafe)
            self._stt_manager = mgr
        return self._stt_manager

    def _on_stt_state_threadsafe(self, state: str) -> None:
        self._sttStateSignal.emit(str(state or "idle"))

    def _on_stt_status_threadsafe(self, msg: str) -> None:
        self._sttStatusSignal.emit(str(msg or ""))

    def _on_stt_level_threadsafe(self, rms: float, peak: float) -> None:
        self._sttLevelSignal.emit(float(rms), float(peak))

    def _on_stt_partial_threadsafe(self, text: str, guess_words: list) -> None:
        self._sttPartialSignal.emit(str(text or ""), list(guess_words or []))

    def _on_stt_commit_threadsafe(self, final_text: str) -> None:
        self._sttCommitSignal.emit(str(final_text or ""))

    def _pause_stt_for_tts(self) -> None:
        if self._stt_manager is not None and self._stt_manager.state == "listening":
            self._stt_manager.pause()

    def _stt_target_is_valid(self) -> bool:
        if self._stt_target_kind == "ai_chat":
            return True
        if self._stt_target_kind == "word":
            tab = self._stt_target_word_tab
            return tab is not None and not getattr(tab, "_is_closed", False) and self.tab_widget.indexOf(tab) >= 0
        return False

    def _on_stt_state_ui(self, state: str) -> None:
        st = str(state or "idle").strip().lower()
        active = st in ("loading", "listening", "paused", "finalizing")
        stage = self._active_processes.get("stt", "")
        self.stt_bar.set_state(st, stage)
        if hasattr(self.ribbon, "setSpeakToTextState"):
            self.ribbon.setSpeakToTextState(st, stage)
        if hasattr(self.ai_dock, "set_stt_state"):
            self.ai_dock.set_stt_state(active, is_target=(self._stt_target_kind == "ai_chat"), stage_text=stage)
        if st in ("loading", "finalizing"):
            self.set_process_activity("stt", True, stage or ("Loading Earlybird..." if st == "loading" else "Finalizing utterance..."))
        elif st == "idle":
            self.set_process_activity("stt", False)
            self._stt_target_kind = None
            self._stt_target_word_tab = None
        elif st == "error":
            self.set_process_activity("stt", False, stage or "Speak-to-Text error")
            self._stt_target_kind = None
            self._stt_target_word_tab = None
        else:
            self.set_process_activity("stt", False)

    def _on_stt_status_ui(self, msg: str) -> None:
        text = str(msg or "").strip()
        if not text:
            return
        if text.lower().startswith("speak-to-text error:"):
            self.set_process_activity("stt", False, text)
            QMessageBox.warning(self, "Speak-to-Text Error", text)
            return
        mgr = self._stt_manager
        if mgr is not None and mgr.state in ("loading", "finalizing"):
            self.set_process_activity("stt", True, text)
            self.stt_bar.set_state(mgr.state, text)
        elif text.lower().startswith("discarded"):
            self.statusBar().showMessage(text, 2500)

    def _on_stt_level_ui(self, rms: float, peak: float) -> None:
        self.stt_bar.set_level(rms, peak)

    def _on_stt_partial_ui(self, text: str, guess_words: list) -> None:
        self.stt_bar.set_partial(text, guess_words)

    def _on_stt_commit_ui(self, final_text: str) -> None:
        clean = str(final_text or "").strip()
        if not clean:
            return
        auto_space = bool(getattr(self._stt_manager.settings, "auto_space", True)) if self._stt_manager is not None else True
        if self._stt_target_kind == "ai_chat":
            self.ai_dock.insert_dictated_text(clean, auto_space=auto_space)
            return
        if self._stt_target_kind == "word":
            tab = self._stt_target_word_tab
            if tab is not None and not getattr(tab, "_is_closed", False) and self.tab_widget.indexOf(tab) >= 0:
                tab.insert_dictated_text(clean, auto_space=auto_space)
            else:
                self._stt_stop()

    def _stt_toggle(self, prefer_target: Optional[str] = None, stream_factory: Any = None) -> None:
        mgr = self._ensure_stt_manager()
        if mgr.is_active:
            self._stt_stop()
            return

        # Select safe target: Word document or AI Chat prompt (never spreadsheet cells).
        ai_focused = hasattr(self.ai_dock, "input_edit") and self.ai_dock.input_edit.hasFocus()
        if prefer_target == "ai_chat" or ai_focused:
            self._stt_target_kind = "ai_chat"
            self._stt_target_word_tab = None
            self.ai_dock.show()
            self.ai_dock.raise_()
            self.ai_dock.input_edit.setFocus()
            self.stt_bar.set_target("AI Chat")
        elif self._current_word_tab() is not None:
            self._stt_target_kind = "word"
            self._stt_target_word_tab = self._current_word_tab()
            self.stt_bar.set_target("Document")
        elif self.ai_dock.isVisible():
            self._stt_target_kind = "ai_chat"
            self._stt_target_word_tab = None
            self.stt_bar.set_target("AI Chat")
        else:
            QMessageBox.information(
                self,
                "Speak-to-Text",
                "Speak-to-Text inserts into Word documents and the AI Chat prompt.\n"
                "Open the AI Chat sidebar or switch to a Word document to start.",
            )
            if hasattr(self.ribbon, "setSpeakToTextState"):
                self.ribbon.setSpeakToTextState("idle")
            if hasattr(self.ai_dock, "set_stt_state"):
                self.ai_dock.set_stt_state(False, is_target=False)
            return

        # Avoid microphone loopback if Read Aloud is active.
        if self.tts_manager is not None:
            try:
                if getattr(self.tts_manager, "is_speaking", False):
                    self.tts_manager.stop()
            except Exception:
                pass

        mgr.start(stream_factory=stream_factory)

    def _stt_pause_resume(self) -> None:
        if self._stt_manager is None or not self._stt_manager.is_active:
            return
        self._stt_manager.toggle_pause()

    def _stt_discard(self) -> None:
        if self._stt_manager is not None and self._stt_manager.is_active:
            self._stt_manager.discard_current_utterance()

    def _schedule_stt_prewarm(self) -> None:
        if getattr(self, "_is_closing", False) or getattr(self, "_headless", False):
            return
        try:
            self._ensure_stt_manager().prewarm_async()
        except Exception:
            pass

    def _stt_stop(self) -> None:
        if self._stt_manager is not None:
            self._stt_manager.stop(wait=False)

    def _open_stt_properties(self) -> None:
        mgr = self._ensure_stt_manager()
        dlg = SpeakToTextPropertiesDialog(self, manager=mgr)
        dlg.exec()

    # ------------------------------------------------------------------ Theme & Zoom

    def _active_accent(self) -> str:
        return str(
            self.settings.get("accent") or self.settings.get("accent_purple") or "#5b21b6"
        )

    def _rebuild_theme_preset_menu(self) -> None:
        if not hasattr(self, "_theme_preset_menu"):
            return
        self._theme_preset_menu.clear()
        active_name = str(self.settings.get("theme_name") or "").strip()
        for preset_name in THEME_PALETTES:
            act = self._theme_preset_menu.addAction(
                preset_name,
                lambda _chk=False, p=preset_name: self._handle_action(
                    "apply_theme_preset", p
                ),
            )
            act.setCheckable(True)
            act.setChecked(preset_name == active_name)
        self._theme_preset_menu.addSeparator()
        self._theme_preset_menu.addAction(
            "Customize Theme Colors...",
            lambda: self._handle_action("customize_theme", None),
        )

    def _apply_theme_preset(self, palette_name: str) -> None:
        self.settings = apply_palette(self.settings, palette_name)
        self._persist_settings()
        self._apply_theme_to_window()

    def _apply_theme_to_window(self, immediate: bool = False) -> None:
        if immediate:
            self._do_apply_theme_to_window()
            return
        if self._theme_apply_pending:
            return
        self._theme_apply_pending = True
        QTimer.singleShot(0, self._do_apply_theme_to_window)

    def _do_apply_theme_to_window(self) -> None:
        self._theme_apply_pending = False
        qss = build_qt_stylesheet(self.settings)
        pal = build_qt_palette(self.settings)
        app = QApplication.instance()
        if app is not None and hasattr(app, "setStyleSheet"):
            if hasattr(app, "setPalette"):
                app.setPalette(pal)
            app.setStyleSheet(qss)
            if self.styleSheet():
                self.setStyleSheet("")
        else:
            self.setPalette(pal)
            self.setStyleSheet(qss)

        dark = is_dark_theme(self.settings)
        accent = self._active_accent()
        theme_name = str(self.settings.get("theme_name") or "")
        theme_fg = str(self.settings.get("visual_fg") or "")
        self.ribbon.syncTheme(dark, theme_name=theme_name, accent=accent, fg=theme_fg)
        self._rebuild_theme_preset_menu()
        if hasattr(self.ai_dock, "apply_theme"):
            self.ai_dock.apply_theme(dark, accent=accent)
        if hasattr(self.comments_dock, "apply_theme"):
            self.comments_dock.apply_theme(dark, accent=accent)
        if hasattr(self, "stt_bar"):
            self.stt_bar.apply_theme(dark, accent=accent)

        # Update status bar badges with contrasting border & foreground against status_bg
        fallback_pal = THEME_PALETTES["Midnight Slate"] if dark else THEME_PALETTES["Royal Purple"]
        status_bg = str(self.settings.get("status_bg") or fallback_pal["status_bg"])
        status_fg = str(self.settings.get("status_fg") or fallback_pal["status_fg"])
        sb_col = QColor(status_bg)
        is_light_sb = False
        if sb_col.isValid():
            lum = (0.299 * sb_col.red() + 0.587 * sb_col.green() + 0.114 * sb_col.blue()) / 255.0
            is_light_sb = lum > 0.55
        badge_border = "rgba(15,23,42,0.35)" if is_light_sb else "rgba(255,255,255,0.35)"
        badge_hover = "rgba(15,23,42,0.10)" if is_light_sb else "rgba(255,255,255,0.14)"
        pill_bg = "rgba(15,23,42,0.08)" if is_light_sb else "rgba(255,255,255,0.10)"

        if hasattr(self, "view_mode_badge_btn"):
            self.view_mode_badge_btn.setStyleSheet(
                f"QPushButton {{ border: 1px solid {badge_border}; border-radius: 4px; "
                f"padding: 1px 8px; background: transparent; color: {status_fg}; }} "
                f"QPushButton:hover {{ background: {badge_hover}; }}"
            )
        if hasattr(self, "format_badge_label"):
            self.format_badge_label.setStyleSheet(
                f"border: 1px solid {badge_border}; border-radius: 4px; "
                f"padding: 1px 6px; font-weight: 600; color: {status_fg};"
            )
        if hasattr(self, "tc_badge_label"):
            self.tc_badge_label.setStyleSheet(
                f"border: 1px solid {badge_border}; border-radius: 4px; "
                f"padding: 1px 6px; color: {status_fg};"
            )
        if hasattr(self, "activity_pill"):
            self.activity_pill.setStyleSheet(
                f"QWidget#ProcessActivityPill {{ border: 1px solid {badge_border}; "
                f"border-radius: 4px; background: {pill_bg}; }} "
                f"QProgressBar {{ border: 1px solid {badge_border}; border-radius: 3px; background: transparent; }} "
                f"QProgressBar::chunk {{ background: {accent}; border-radius: 2px; }}"
            )
        if hasattr(self, "activity_label"):
            self.activity_label.setStyleSheet(
                f"font-weight: 600; color: {status_fg}; background: transparent;"
            )

        for idx in range(self.tab_widget.count()):
            w = self.tab_widget.widget(idx)
            if isinstance(w, QtSpreadsheetTab) and hasattr(w, "apply_theme"):
                w.apply_theme(dark, accent=accent)

        web_theme = build_web_theme_payload(self.settings)
        for tab in self._iter_word_tabs():
            tab._pending_theme = dict(web_theme)
            tab._theme_dirty_for_web = True

        cur_doc = self._current_word_tab()
        if cur_doc is not None and cur_doc.is_ready:
            QTimer.singleShot(30, cur_doc.flush_pending_theme)

    def _set_zoom(self, pct: int) -> None:
        clamped = max(50, min(200, int(pct)))
        doc = self._current_word_tab()
        sheet = self._current_sheet_tab()
        if sheet is not None:
            self.settings["sheet_zoom_pct"] = clamped
            self._persist_settings()
            if hasattr(sheet, "set_zoom"):
                sheet.set_zoom(clamped)
        elif doc is not None:
            self.settings["zoom_pct"] = clamped
            self._persist_settings()
            doc.set_zoom(clamped)
        else:
            self.settings["zoom_pct"] = clamped
            self._persist_settings()
        self.ribbon.syncZoom(clamped)
        self._sync_status_zoom_widgets(clamped)

    def _step_zoom(self, delta: int) -> None:
        sheet = self._current_sheet_tab()
        if sheet is not None:
            cur = (
                sheet.zoom_pct()
                if hasattr(sheet, "zoom_pct")
                else int(self.settings.get("sheet_zoom_pct", 100))
            )
        else:
            doc = self._current_word_tab()
            cur = int(doc._zoom_pct) if doc is not None else int(self.settings.get("zoom_pct", 100))
        self._set_zoom(cur + delta)

    # ------------------------------------------------------------------ Recent Files & Session

    def _default_dialog_dir(self) -> str:
        tab = self._current_tab()
        fp = getattr(tab, "file_path", None) or getattr(tab, "source_file_path", None)
        if fp and os.path.exists(os.path.dirname(fp)):
            return os.path.dirname(fp)
        return str(Path.home())

    @staticmethod
    def _load_recent_files() -> List[str]:
        if not _RECENT_FILES_PATH.is_file():
            return []
        try:
            with open(_RECENT_FILES_PATH, "r", encoding="utf-8") as fh:
                data = json.load(fh)
            if isinstance(data, list):
                return [str(p) for p in data if isinstance(p, str) and p.strip()][:10]
        except Exception:
            pass
        return []

    def _save_recent_files(self) -> None:
        if self._headless:
            return
        try:
            with open(_RECENT_FILES_PATH, "w", encoding="utf-8") as fh:
                json.dump(self._recent_files[:10], fh, indent=2)
        except Exception:
            pass

    def _add_recent_file(self, filepath: str) -> None:
        if not filepath:
            return
        abs_p = os.path.abspath(filepath)
        norm = os.path.normcase(abs_p)
        filtered = [p for p in self._recent_files if os.path.normcase(os.path.abspath(p)) != norm]
        self._recent_files = [abs_p] + filtered[:9]
        self._save_recent_files()
        self._rebuild_recent_menu()

    def _rebuild_recent_menu(self) -> None:
        if not hasattr(self, "recent_menu"):
            return
        self.recent_menu.clear()
        existing = [p for p in self._recent_files if os.path.isfile(p)]
        if not existing:
            empty_act = self.recent_menu.addAction("(No recent files)")
            empty_act.setEnabled(False)
            return
        for p in existing:
            label = f"{os.path.basename(p)}  —  {p}".replace("&", "&&")
            self.recent_menu.addAction(
                label,
                lambda _chk=False, fp=p: self.open_file(fp),
            )
        self.recent_menu.addSeparator()
        self.recent_menu.addAction("Clear Recent Files", self._clear_recent_files)

    def _clear_recent_files(self) -> None:
        self._recent_files = []
        self._save_recent_files()
        self._rebuild_recent_menu()

    def restore_session_tabs(self) -> int:
        """Restore saved session file paths cleanly; returns number of tabs opened."""
        if not SESSION_MANAGER_AVAILABLE or session_manager is None:
            return 0
        opened = 0
        try:
            mgr = session_manager.get_session_manager()
            if not mgr.has_saved_session():
                self._session_loaded = True
                return 0
            state = mgr.load_session()
            self._session_loaded = True
            if not state.caching_enabled:
                return 0
            active_fp = getattr(state, "active_file_path", None)
            if not active_fp:
                for t in state.tabs:
                    if getattr(t, "current_mode", "") == "active" and getattr(t, "file_path", None):
                        active_fp = t.file_path
                        break
            if not active_fp and 0 <= state.active_tab_index < len(state.tabs):
                active_fp = getattr(state.tabs[state.active_tab_index], "file_path", None)
            if not active_fp:
                active_fp = self.settings.get("session_active_file_path")
            target_active_norm = _resolve_norm_path(active_fp) if active_fp else ""

            for tab_st in state.tabs:
                fp = getattr(tab_st, "file_path", None)
                if fp and os.path.isfile(fp):
                    if self.open_file(fp) is not None:
                        opened += 1
            if opened:
                matched_idx = -1
                if target_active_norm:
                    for idx in range(self.tab_widget.count()):
                        w = self.tab_widget.widget(idx)
                        w_path = getattr(w, "file_path", None) or getattr(w, "source_file_path", None)
                        if w_path and _resolve_norm_path(w_path) == target_active_norm:
                            matched_idx = idx
                            break
                if matched_idx >= 0:
                    self.tab_widget.setCurrentIndex(matched_idx)
                elif 0 <= state.active_tab_index < self.tab_widget.count():
                    self.tab_widget.setCurrentIndex(state.active_tab_index)
            self._sync_watched_files()
        except Exception:
            return opened
        return opened

    def _save_session_tabs(self) -> None:
        if self._cli_launch_mode:
            return
        if self._headless or not SESSION_MANAGER_AVAILABLE or session_manager is None:
            return
        try:
            mgr = session_manager.get_session_manager()
            if not self._session_loaded:
                mgr.load_session()
                self._session_loaded = True
            if not mgr.is_caching_enabled():
                return
            mgr.state.tabs = []
            cur_widget_idx = self.tab_widget.currentIndex()
            saved_active_idx = 0
            active_file_path = ""
            for idx in range(self.tab_widget.count()):
                w = self.tab_widget.widget(idx)
                fp = getattr(w, "file_path", None)
                if not fp:
                    continue
                tab_type = "spreadsheet" if isinstance(w, QtSpreadsheetTab) else "document"
                is_active = (idx == cur_widget_idx)
                saved_idx = mgr.add_tab(
                    session_manager.TabState(
                        file_path=fp,
                        current_mode="active" if is_active else "source",
                        is_modified=self._tab_is_modified(w),
                        tab_type=tab_type,
                    )
                )
                if is_active:
                    saved_active_idx = saved_idx
                    active_file_path = _resolve_norm_path(fp)
            mgr.set_active_tab(saved_active_idx)
            mgr.state.active_file_path = active_file_path  # type: ignore[attr-defined]
            if self.settings.get("session_active_file_path", "") != active_file_path:
                self.settings["session_active_file_path"] = active_file_path
                self._persist_settings()
            mgr.save_session()
        except Exception:
            pass

    # ------------------------------------------------------------------ Help Dialogs

    def _show_shortcuts_dialog(self) -> None:
        QMessageBox.information(
            self,
            "Keyboard Shortcuts",
            "Ctrl+N: New Word Document\n"
            "Ctrl+Shift+N: New Spreadsheet\n"
            "Ctrl+O: Open File\n"
            "Ctrl+S: Save\n"
            "Ctrl+Shift+S: Save As\n"
            "Ctrl+W: Close Tab\n"
            "Ctrl+F: Find & Replace\n"
            "Ctrl+P: Print Preview\n"
            "Ctrl+Shift+P: Print\n"
            "Ctrl+Shift+K: Insert / Edit Hyperlink\n"
            "Ctrl+K: Command Palette\n"
            "Ctrl+B / I / U: Bold / Italic / Underline\n"
            "Ctrl+Z / Y: Undo / Redo\n"
            "Ctrl+Arrows / Ctrl+Home / Ctrl+End: Jump to data edge (Spreadsheet)\n"
            "Ctrl+= / Ctrl+- / Ctrl+0 / Ctrl+Scroll: Zoom\n"
            "Ctrl+Shift+A: Toggle AI Assistant\n"
            "Ctrl+Alt+D: Read Aloud / Stop\n"
            "Ctrl+Alt+S: Speak-to-Text (Start / Stop)",
        )

    def _show_about_dialog(self) -> None:
        QMessageBox.about(
            self,
            "About MarkItDown Word & Spreadsheet Processor",
            "PySide6 + TipTap WYSIWYG Word Processor & Formula Spreadsheet Shell.\n"
            "Supports .docx (with comments & Track Changes), .md, .xlsx/.csv/.tsv/.mdsheet, "
            "PDF/HTML/EPUB export, AI Assistant, Reverb-TTS read-aloud, and offline Earlybird-29M Speak-to-Text.",
        )

    # ------------------------------------------------------------------ Drag & Drop / Close

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        if event.mimeData().hasUrls():
            for url in event.mimeData().urls():
                if url.isLocalFile():
                    event.acceptProposedAction()
                    return
        super().dragEnterEvent(event)

    def dropEvent(self, event: QDropEvent) -> None:
        if event.mimeData().hasUrls():
            opened_any = False
            for url in event.mimeData().urls():
                if url.isLocalFile():
                    path = url.toLocalFile()
                    if path and os.path.isfile(path):
                        self.open_file(path)
                        opened_any = True
            if opened_any:
                event.acceptProposedAction()
                return
        super().dropEvent(event)

    def closeEvent(self, event) -> None:
        if not self._headless:
            for idx in range(self.tab_widget.count()):
                w = self.tab_widget.widget(idx)
                if w is not None and self._tab_is_modified(w):
                    name = self._tab_display_name(w)
                    ans = QMessageBox.question(
                        self,
                        "Unsaved Changes",
                        f"'{name}' has unsaved changes. Save before exiting?",
                        QMessageBox.StandardButton.Save
                        | QMessageBox.StandardButton.Discard
                        | QMessageBox.StandardButton.Cancel,
                        QMessageBox.StandardButton.Save,
                    )
                    if ans == QMessageBox.StandardButton.Cancel:
                        event.ignore()
                        return
                    if ans == QMessageBox.StandardButton.Save:
                        self.tab_widget.setCurrentIndex(idx)
                        if not self.save_file():
                            event.ignore()
                            return

        self._is_closing = True
        timer = getattr(self, "_external_change_timer", None)
        if timer is not None:
            try:
                timer.stop()
            except Exception:
                pass
        pending = getattr(self, "_pending_external_changes", None)
        if pending is not None:
            pending.clear()
        watcher = getattr(self, "_file_watcher", None)
        if watcher is not None:
            try:
                watched_files = list(watcher.files())
                if watched_files:
                    watcher.removePaths(watched_files)
                watched_dirs = list(watcher.directories())
                if watched_dirs:
                    watcher.removePaths(watched_dirs)
            except Exception:
                pass

        self._save_session_tabs()
        if self.recovery:
            self.recovery.close()

        if self.tts_manager is not None:
            try:
                self.tts_manager.remove_status_listener(self._on_tts_status_threadsafe)
                self.tts_manager.remove_state_listener(self._on_tts_state_threadsafe)
                self.tts_manager.stop()
            except Exception:
                pass

        if self._stt_manager is not None:
            try:
                self._stt_manager.remove_state_listener(self._on_stt_state_threadsafe)
                self._stt_manager.remove_status_listener(self._on_stt_status_threadsafe)
                self._stt_manager.remove_level_listener(self._on_stt_level_threadsafe)
                self._stt_manager.remove_partial_listener(self._on_stt_partial_threadsafe)
                self._stt_manager.remove_commit_listener(self._on_stt_commit_threadsafe)
                self._stt_manager.stop(timeout_s=3.0)
            except Exception:
                pass

        try:
            self.ai_dock.cleanup()
        except Exception:
            pass

        for worker in list(self._import_workers):
            try:
                if worker.isRunning():
                    worker.wait(1500)
            except Exception:
                pass

        for tab in self._iter_word_tabs():
            tab._mark_closed()

        super().closeEvent(event)


def main(argv: Optional[List[str]] = None) -> int:
    """Application entrypoint; registers ``app://`` scheme before QApplication creation."""
    if os.environ.get("MARKITDOWN_DISABLE_GPU_RASTER") == "1":
        os.environ.setdefault("QTWEBENGINE_CHROMIUM_FLAGS", "--disable-gpu-rasterization")
    register_app_scheme()

    args = list(sys.argv if argv is None else argv)
    app = QApplication.instance()
    if app is None:
        app = QApplication(args)
    app.setApplicationName("MarkItDown Word & Spreadsheet Processor")

    window = NoteProcessorWindow()

    raw_cli_paths = [a for a in args[1:] if a and not a.startswith("-")]
    cli_files = [a for a in raw_cli_paths if os.path.isfile(a)]
    missing_cli_files = [a for a in raw_cli_paths if not os.path.isfile(a)]

    window._cli_launch_mode = bool(raw_cli_paths)
    if raw_cli_paths:
        opened_cli = 0
        for fp in cli_files:
            if window.open_file(fp) is not None:
                opened_cli += 1
        if opened_cli == 0 and window.tab_widget.count() == 0:
            window.new_document_tab()
    else:
        restored = window.restore_session_tabs()
        if restored == 0:
            window.new_document_tab()

    window.show()
    if missing_cli_files:
        QMessageBox.warning(
            window,
            "File Not Found",
            "The following CLI file path(s) could not be found:\n" + "\n".join(missing_cli_files),
        )
    window.recovery.offer()
    return int(app.exec())


if __name__ == "__main__":
    raise SystemExit(main())
