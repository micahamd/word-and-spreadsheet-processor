"""PySide6 QWebEngineView word-processor document tab, custom scheme handler, and WebChannel bridge."""

from concurrent.futures import ThreadPoolExecutor
import copy
import json
import os
import posixpath
import shutil
import tempfile
from typing import Any, Callable, Dict, List, Optional

import PySide6.QtWebChannel  # noqa: F401  # Registers :/qtwebchannel/qwebchannel.js resource
from PySide6.QtCore import (
    QCoreApplication,
    QEventLoop,
    QFile,
    QIODevice,
    QMarginsF,
    QObject,
    QPoint,
    QSizeF,
    Qt,
    QTimer,
    QUrl,
    Signal,
    Slot,
)
from PySide6.QtGui import (
    QColor,
    QContextMenuEvent,
    QDesktopServices,
    QDragEnterEvent,
    QDragMoveEvent,
    QDropEvent,
    QKeySequence,
    QPageLayout,
    QPageSize,
    QShortcut,
    QShowEvent,
)
from PySide6.QtWebChannel import QWebChannel
from PySide6.QtWebEngineCore import (
    QWebEnginePage,
    QWebEngineProfile,
    QWebEngineSettings,
    QWebEngineUrlRequestJob,
    QWebEngineUrlScheme,
    QWebEngineUrlSchemeHandler,
)
from PySide6.QtWebEngineWidgets import QWebEngineView
from PySide6.QtWidgets import (
    QCheckBox,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPlainTextEdit,
    QMessageBox,
    QPushButton,
    QSplitter,
    QVBoxLayout,
    QWidget,
)

from core.docx_ast import DEFAULT_PAGE_SETUP, MARGIN_INCHES, PAGE_DIMENSIONS
from core.markdown_ast import markdown_to_prosemirror, prosemirror_to_markdown
from core.pdf_export import merge_section_pdfs
from core.spellcheck import get_spell_checker

_APP_SCHEME_REGISTERED = False

_DEFAULT_ASSETS_DIR = os.path.realpath(
    os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets", "editor")
)

_MIME_TYPES: Dict[str, bytes] = {
    ".html": b"text/html",
    ".htm": b"text/html",
    ".js": b"application/javascript",
    ".mjs": b"application/javascript",
    ".css": b"text/css",
    ".woff2": b"font/woff2",
    ".woff": b"font/woff",
    ".ttf": b"font/ttf",
    ".png": b"image/png",
    ".svg": b"image/svg+xml",
    ".jpg": b"image/jpeg",
    ".jpeg": b"image/jpeg",
    ".gif": b"image/gif",
    ".webp": b"image/webp",
    ".json": b"application/json",
}

_PAGE_SIZE_IDS: Dict[str, QPageSize.PageSizeId] = {
    "letter": QPageSize.PageSizeId.Letter,
    "a4": QPageSize.PageSizeId.A4,
    "legal": QPageSize.PageSizeId.Legal,
}

_PAGE_DIM_CANON: Dict[str, str] = {k.lower(): k for k in PAGE_DIMENSIONS}
_MARGIN_CANON: Dict[str, str] = {k.lower(): k for k in MARGIN_INCHES}


def register_app_scheme() -> None:
    """Idempotently register the ``app://`` scheme before QApplication creation."""
    global _APP_SCHEME_REGISTERED
    if _APP_SCHEME_REGISTERED:
        return
    existing = QWebEngineUrlScheme.schemeByName(b"app")
    if existing.name().isEmpty():
        scheme = QWebEngineUrlScheme(b"app")
        scheme.setSyntax(QWebEngineUrlScheme.Syntax.Host)
        scheme.setFlags(
            QWebEngineUrlScheme.Flag.LocalAccessAllowed
            | QWebEngineUrlScheme.Flag.SecureScheme
            | QWebEngineUrlScheme.Flag.FetchApiAllowed
            | QWebEngineUrlScheme.Flag.CorsEnabled
        )
        QWebEngineUrlScheme.registerScheme(scheme)
    _APP_SCHEME_REGISTERED = True


class EditorSchemeHandler(QWebEngineUrlSchemeHandler):
    """Serves bundled TipTap assets and Qt's qwebchannel.js over ``app://editor/``."""

    def __init__(
        self,
        parent: Optional[QObject] = None,
        assets_dir: Optional[str] = None,
    ) -> None:
        super().__init__(parent)
        self._assets_dir = os.path.realpath(assets_dir or _DEFAULT_ASSETS_DIR)

    def requestStarted(self, job: QWebEngineUrlRequestJob) -> None:
        url = job.requestUrl()
        if url.scheme().lower() != "app":
            job.fail(QWebEngineUrlRequestJob.Error.UrlInvalid)
            return

        raw_path = url.path() or ""
        if "\\" in raw_path or "\x00" in raw_path:
            job.fail(QWebEngineUrlRequestJob.Error.RequestDenied)
            return

        rel_path = raw_path.lstrip("/")
        if rel_path in ("", "."):
            rel_path = "index.html"

        if rel_path == "qwebchannel.js":
            qfile = QFile(":/qtwebchannel/qwebchannel.js", job)
            if qfile.open(QIODevice.OpenModeFlag.ReadOnly):
                job.reply(b"application/javascript", qfile)
            else:
                job.fail(QWebEngineUrlRequestJob.Error.UrlNotFound)
            return

        norm_rel = posixpath.normpath(rel_path)
        parts = [p for p in norm_rel.split("/") if p]
        if (
            not parts
            or norm_rel.startswith("/")
            or norm_rel.startswith("..")
            or ".." in parts
        ):
            job.fail(QWebEngineUrlRequestJob.Error.RequestDenied)
            return

        target_path = os.path.realpath(os.path.join(self._assets_dir, *parts))
        if not (
            target_path == self._assets_dir
            or target_path.startswith(self._assets_dir + os.sep)
        ):
            job.fail(QWebEngineUrlRequestJob.Error.RequestDenied)
            return

        if not os.path.isfile(target_path):
            job.fail(QWebEngineUrlRequestJob.Error.UrlNotFound)
            return

        ext = os.path.splitext(target_path)[1].lower()
        mime_type = _MIME_TYPES.get(ext, b"application/octet-stream")

        qfile = QFile(target_path, job)
        if qfile.open(QIODevice.OpenModeFlag.ReadOnly):
            job.reply(mime_type, qfile)
        else:
            job.fail(QWebEngineUrlRequestJob.Error.RequestFailed)


class EditorBridge(QObject):
    """QWebChannel bridge receiving events from ``frontend/src/bridge.ts``."""

    ready = Signal()
    contentChanged = Signal()
    selectionStateChanged = Signal(dict)
    outlineUpdated = Signal(list)
    statsUpdated = Signal(dict)
    trackChangesUpdated = Signal(list)
    commentClicked = Signal(str)
    spellcheckRequested = Signal(str)
    spellSuggestionsRequested = Signal(str)
    addDictionaryWordRequested = Signal(str)
    rulerMarginsChanged = Signal(float, float)
    headerFooterChanged = Signal(str, str)
    openLinkRequested = Signal(str)
    editLinkRequested = Signal(str, str)

    @staticmethod
    def _parse_json(payload_json: str, expected_type: type) -> Any:
        if not payload_json:
            return None
        try:
            data = json.loads(payload_json)
        except (TypeError, ValueError):
            return None
        if isinstance(data, expected_type):
            return data
        return None

    @Slot()
    def notifyReady(self) -> None:
        self.ready.emit()

    @Slot()
    def notifyContentChanged(self) -> None:
        self.contentChanged.emit()

    @Slot(str)
    def notifySelectionState(self, payload_json: str) -> None:
        data = self._parse_json(payload_json, dict)
        if data is not None:
            self.selectionStateChanged.emit(data)

    @Slot(str)
    def notifyOutline(self, payload_json: str) -> None:
        data = self._parse_json(payload_json, list)
        if data is not None:
            self.outlineUpdated.emit(data)

    @Slot(str)
    def notifyStats(self, payload_json: str) -> None:
        data = self._parse_json(payload_json, dict)
        if data is not None:
            self.statsUpdated.emit(data)

    @Slot(str)
    def notifyTrackChanges(self, payload_json: str) -> None:
        data = self._parse_json(payload_json, list)
        if data is not None:
            self.trackChangesUpdated.emit(data)

    @Slot(str)
    def notifyCommentClicked(self, comment_id: str) -> None:
        cid = str(comment_id or "").strip()
        if cid:
            self.commentClicked.emit(cid)

    @Slot(str)
    def notifySpellcheckRequest(self, words_json: str) -> None:
        self.spellcheckRequested.emit(str(words_json or "[]"))

    @Slot(str)
    def notifySpellSuggestionsRequest(self, word: str) -> None:
        cleaned = str(word or "").strip()
        if cleaned:
            self.spellSuggestionsRequested.emit(cleaned)

    @Slot(str)
    def notifyAddDictionaryWord(self, word: str) -> None:
        cleaned = str(word or "").strip()
        if cleaned:
            self.addDictionaryWordRequested.emit(cleaned)

    @Slot(float, float)
    def notifyRulerMarginsChanged(self, left_in: float, right_in: float) -> None:
        try:
            left_val = float(left_in)
            right_val = float(right_in)
        except (TypeError, ValueError):
            return
        self.rulerMarginsChanged.emit(left_val, right_val)

    @Slot(str, str)
    def notifyHeaderFooterChanged(self, header_text: str, footer_text: str) -> None:
        self.headerFooterChanged.emit(str(header_text or ""), str(footer_text or ""))

    @Slot(str)
    def notifyOpenLink(self, href: str) -> None:
        cleaned = str(href or "").strip()
        if cleaned:
            self.openLinkRequested.emit(cleaned)

    @Slot(str)
    def notifyEditLinkRequested(self, payload_json: str) -> None:
        data = self._parse_json(payload_json, dict)
        if isinstance(data, dict):
            self.editLinkRequested.emit(
                str(data.get("href") or "").strip(),
                str(data.get("text") or ""),
            )
        else:
            self.editLinkRequested.emit("", "")


class _WordWebEnginePage(QWebEnginePage):
    """QWebEnginePage blocking in-frame external navigation and opening safe links externally."""

    externalLinkRequested = Signal(str)

    def acceptNavigationRequest(
        self,
        url: QUrl,
        nav_type: QWebEnginePage.NavigationType,
        is_main_frame: bool,
    ) -> bool:
        scheme = (url.scheme() or "").lower()
        if scheme in ("app", "about"):
            return True
        if scheme in ("http", "https", "mailto", "tel"):
            self.externalLinkRequested.emit(url.toString())
            return False
        if not is_main_frame:
            return False
        return False

    def createWindow(self, _win_type: QWebEnginePage.WebWindowType) -> Optional[QWebEnginePage]:
        return None


class _WordWebEngineView(QWebEngineView):
    """QWebEngineView subclass forwarding context menu and local file drop events to Qt."""

    contextMenuRequested = Signal(QPoint)
    fileUrlsDropped = Signal(list)

    def contextMenuEvent(self, event: QContextMenuEvent) -> None:
        pos = QPoint(event.globalPos())
        event.accept()
        QTimer.singleShot(0, lambda p=pos: self.contextMenuRequested.emit(p))

    @staticmethod
    def _extract_local_file_urls(mime_data) -> List[str]:
        if mime_data is None or not mime_data.hasUrls():
            return []
        return [
            u.toLocalFile()
            for u in mime_data.urls()
            if u.isLocalFile() and u.toLocalFile()
        ]

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        if self._extract_local_file_urls(event.mimeData()):
            event.acceptProposedAction()
            return
        super().dragEnterEvent(event)

    def dragMoveEvent(self, event: QDragMoveEvent) -> None:
        if self._extract_local_file_urls(event.mimeData()):
            event.acceptProposedAction()
            return
        super().dragMoveEvent(event)

    def dropEvent(self, event: QDropEvent) -> None:
        paths = self._extract_local_file_urls(event.mimeData())
        if paths:
            event.acceptProposedAction()
            self.fileUrlsDropped.emit(paths)
            return
        super().dropEvent(event)


def _normalize_caption_label(raw: Any) -> str:
    s = str(raw or "").strip()
    low = s.lower()
    if low == "figure":
        return "Figure"
    if low == "table":
        return "Table"
    if low == "equation":
        return "Equation"
    return s.title() if s else "Figure"


def _bake_captions_and_crossrefs(doc_dict: dict) -> dict:
    """Assign sequential caption numbers and resolve cross-references across the entire document."""
    baked = copy.deepcopy(doc_dict)
    counts: Dict[str, int] = {}
    caption_map: Dict[str, tuple[str, int]] = {}
    auto_seq = 0

    def _walk_captions(node: Any) -> None:
        nonlocal auto_seq
        if not isinstance(node, dict):
            return
        if node.get("type") == "caption":
            attrs = node.setdefault("attrs", {})
            label = _normalize_caption_label(attrs.get("label"))
            num = counts.get(label, 0) + 1
            counts[label] = num
            cid = str(attrs.get("captionId") or "").strip()
            if not cid or cid in caption_map:
                auto_seq += 1
                cid = f"cap-baked-{auto_seq}"
            attrs["label"] = label
            attrs["number"] = num
            attrs["captionId"] = cid
            caption_map[cid] = (label, num)
        for child in node.get("content") or ():
            _walk_captions(child)

    def _walk_crossrefs(node: Any) -> None:
        if not isinstance(node, dict):
            return
        if node.get("type") == "crossRef":
            attrs = node.setdefault("attrs", {})
            tid = str(attrs.get("targetId") or "").strip()
            target = caption_map.get(tid) if tid else None
            if target is not None:
                lbl, num = target
                attrs["label"] = lbl
                attrs["display"] = f"{lbl} {num}"
            else:
                attrs["display"] = "[Broken Ref]"
        for child in node.get("content") or ():
            _walk_crossrefs(child)

    _walk_captions(baked)
    _walk_crossrefs(baked)
    return baked


class WordDocumentTab(QWidget):
    """Word-processor document tab hosting the TipTap WebEngine canvas and Source Split pane."""

    ready = Signal()
    modifiedChanged = Signal(bool)
    selectionStateChanged = Signal(dict)
    outlineUpdated = Signal(list)
    statsUpdated = Signal(dict)
    trackChangesUpdated = Signal(list)
    commentClicked = Signal(str)
    dictionaryUpdated = Signal()
    dictionaryWordAdded = Signal(str)
    openLinkRequested = Signal(str)
    editLinkRequested = Signal(str, str)
    contextMenuRequested = Signal(QPoint)
    fileUrlsDropped = Signal(list)
    _spellcheckBatchReady = Signal(int, object)
    _spellSuggestionsReady = Signal(str, list)

    _SPELLCHECK_EXECUTOR = ThreadPoolExecutor(
        max_workers=1,
        thread_name_prefix="np_spellcheck",
    )

    def __init__(
        self,
        profile: QWebEngineProfile,
        parent: Optional[QWidget] = None,
        file_path: Optional[str] = None,
        tab_title: str = "Document 1",
        default_save_ext: str = ".docx",
    ) -> None:
        super().__init__(parent)
        self.profile = profile
        self.file_path: Optional[str] = file_path
        self.source_file_path: Optional[str] = file_path
        self.protected_paths = set()
        self.docx_baseline = None
        self._capture_import = bool(file_path and file_path.lower().endswith(".docx"))
        self.tab_title: str = tab_title
        self.default_save_ext: str = default_save_ext
        self.is_modified: bool = False
        self.is_ready: bool = False
        self._edit_revision: int = 0

        self._is_closed: bool = False
        self._active_loops: List[QEventLoop] = []
        self._pending_payload: Optional[dict] = None
        self._pending_theme: Optional[dict] = None
        self._cached_char_count: int = 0
        self._theme_dirty_for_web: bool = False
        self._in_sync_js: bool = False
        self._comments: List[dict] = []
        self._track_changes: List[dict] = []
        self._page_setup: dict = copy.deepcopy(DEFAULT_PAGE_SETUP)
        self._zoom_pct: int = 100
        self._author: str = "User"
        self._track_changes_enabled: bool = False
        self._view_mode: str = "print"
        self._ruler_visible: bool = False
        self._spellcheck_enabled: bool = True
        self._spellcheck_gen: int = 0
        self._last_selection_state: Optional[Dict[str, Any]] = None
        self._export_helper_tabs: List["WordDocumentTab"] = []
        self._last_context_snapshot: Dict[str, Any] = {
            "selectedText": "",
            "hasSelection": False,
            "inLink": False,
            "linkHref": None,
            "linkText": "",
            "inTable": False,
            "tableStyle": "modern",
            "activeChangeId": None,
            "activeChangeKind": None,
            "activeChangeAuthor": "",
            "activeCommentId": None,
            "highlight": None,
            "viewMode": "print",
            "currentPage": 1,
            "pageCount": 1,
        }

        self._ensure_scheme_handler(profile)
        self._build_ui()
        self._init_web_engine()

    @staticmethod
    def _ensure_scheme_handler(profile: QWebEngineProfile) -> None:
        if profile is not None and profile.urlSchemeHandler(b"app") is None:
            profile.installUrlSchemeHandler(b"app", EditorSchemeHandler(profile))

    def _build_ui(self) -> None:
        root_layout = QVBoxLayout(self)
        root_layout.setContentsMargins(0, 0, 0, 0)
        root_layout.setSpacing(0)

        # Top docked Find & Replace Bar (hidden initially)
        self.find_bar = QFrame(self)
        self.find_bar.setObjectName("findReplaceBar")
        self.find_bar.setFrameShape(QFrame.Shape.StyledPanel)
        find_layout = QHBoxLayout(self.find_bar)
        find_layout.setContentsMargins(8, 4, 8, 4)
        find_layout.setSpacing(6)

        self.find_input = QLineEdit(self.find_bar)
        self.find_input.setPlaceholderText("Find...")
        self.find_input.setClearButtonEnabled(True)
        self.find_input.setMinimumWidth(160)

        self.replace_input = QLineEdit(self.find_bar)
        self.replace_input.setPlaceholderText("Replace with...")
        self.replace_input.setClearButtonEnabled(True)
        self.replace_input.setMinimumWidth(160)

        self.case_checkbox = QCheckBox("Match case", self.find_bar)
        self._whole_word_cb = QCheckBox("Whole word", self.find_bar)
        self._regex_cb = QCheckBox("Regex", self.find_bar)
        self.find_status_label = QLabel("", self.find_bar)
        self.find_status_label.setMinimumWidth(68)

        self._find_prev_btn = QPushButton("Prev", self.find_bar)
        self._find_next_btn = QPushButton("Next", self.find_bar)
        self._replace_btn = QPushButton("Replace", self.find_bar)
        self._replace_all_btn = QPushButton("Replace All", self.find_bar)
        self._find_close_btn = QPushButton("×", self.find_bar)
        self._find_close_btn.setFixedWidth(26)
        self._find_close_btn.setStyleSheet("QPushButton { padding: 0px; }")
        self._find_close_btn.setToolTip("Close Find & Replace")

        for w in (
            self.find_input,
            self._find_prev_btn,
            self._find_next_btn,
            self.replace_input,
            self._replace_btn,
            self._replace_all_btn,
            self.case_checkbox,
            self._whole_word_cb,
            self._regex_cb,
            self.find_status_label,
        ):
            find_layout.addWidget(w)
        find_layout.addStretch(1)
        find_layout.addWidget(self._find_close_btn)

        self.find_bar.hide()
        root_layout.addWidget(self.find_bar)

        # Main horizontal splitter: WebEngine canvas + optional Source Markdown pane
        self.splitter = QSplitter(Qt.Orientation.Horizontal, self)
        self.web_view = _WordWebEngineView(self.splitter)
        self.web_view.contextMenuRequested.connect(self.contextMenuRequested)
        self.web_view.fileUrlsDropped.connect(self.fileUrlsDropped)
        self.splitter.addWidget(self.web_view)

        self.source_pane = QWidget(self.splitter)
        source_layout = QVBoxLayout(self.source_pane)
        source_layout.setContentsMargins(6, 6, 6, 6)
        source_layout.setSpacing(6)

        source_hdr = QHBoxLayout()
        source_hdr.setContentsMargins(0, 0, 0, 0)
        source_title = QLabel("Markdown Source", self.source_pane)
        self.refresh_markdown_btn = QPushButton("Refresh", self.source_pane)
        self.apply_markdown_btn = QPushButton("Apply Markdown -> Word Canvas", self.source_pane)
        source_hdr.addWidget(source_title)
        source_hdr.addStretch(1)
        source_hdr.addWidget(self.refresh_markdown_btn)
        source_hdr.addWidget(self.apply_markdown_btn)
        source_layout.addLayout(source_hdr)

        self._source_snapshot = None
        self.source_editor = QPlainTextEdit(self.source_pane)
        self.source_editor.setPlaceholderText("Markdown source preview / sync...")
        font = self.source_editor.font()
        font.setFamily("Consolas")
        font.setPointSize(10)
        self.source_editor.setFont(font)
        source_layout.addWidget(self.source_editor, 1)

        self.source_pane.hide()
        self.splitter.addWidget(self.source_pane)
        self.splitter.setStretchFactor(0, 3)
        self.splitter.setStretchFactor(1, 2)
        root_layout.addWidget(self.splitter, 1)

        # Wire Find & Replace actions
        self.find_input.returnPressed.connect(lambda: self._find_next(forward=True))
        self.replace_input.returnPressed.connect(self._replace_current)
        self._find_next_btn.clicked.connect(lambda: self._find_next(forward=True))
        self._find_prev_btn.clicked.connect(lambda: self._find_next(forward=False))
        self._replace_btn.clicked.connect(self._replace_current)
        self._replace_all_btn.clicked.connect(self._replace_all)
        self._find_close_btn.clicked.connect(self._hide_find_bar)

        esc_shortcut = QShortcut(QKeySequence(Qt.Key.Key_Escape), self.find_bar)
        esc_shortcut.setContext(Qt.ShortcutContext.WidgetWithChildrenShortcut)
        esc_shortcut.activated.connect(self._hide_find_bar)

        # Wire Source Split actions
        self.source_editor.document().modificationChanged.connect(
            lambda pending: self.modifiedChanged.emit(self.is_modified or pending)
        )
        self.refresh_markdown_btn.clicked.connect(self._refresh_source_markdown)
        self.apply_markdown_btn.clicked.connect(self._apply_source_markdown)

    def _init_web_engine(self) -> None:
        self._page = _WordWebEnginePage(self.profile, self.web_view)
        settings = self._page.settings()
        settings.setAttribute(QWebEngineSettings.WebAttribute.JavascriptEnabled, True)
        settings.setAttribute(QWebEngineSettings.WebAttribute.LocalStorageEnabled, True)
        settings.setAttribute(
            QWebEngineSettings.WebAttribute.LocalContentCanAccessFileUrls, True
        )
        self.web_view.setPage(self._page)

        self.channel = QWebChannel(self._page)
        self.bridge = EditorBridge(self)
        self.channel.registerObject("editorBridge", self.bridge)
        self._page.setWebChannel(self.channel)

        self._page.externalLinkRequested.connect(self._on_open_link_requested)
        self.bridge.ready.connect(self._on_bridge_ready)
        self.bridge.contentChanged.connect(self._on_bridge_content_changed)
        self.bridge.selectionStateChanged.connect(self._on_bridge_selection_state)
        self.bridge.outlineUpdated.connect(self.outlineUpdated)
        self.bridge.statsUpdated.connect(self._on_bridge_stats)
        self.bridge.trackChangesUpdated.connect(self._on_bridge_track_changes)
        self.bridge.commentClicked.connect(self.commentClicked)
        self.bridge.spellcheckRequested.connect(self._on_bridge_spellcheck_requested)
        self.bridge.spellSuggestionsRequested.connect(self._on_bridge_spell_suggestions_requested)
        self.bridge.addDictionaryWordRequested.connect(self._on_bridge_add_dictionary_word)
        self.bridge.rulerMarginsChanged.connect(self._on_bridge_ruler_margins_changed)
        self.bridge.headerFooterChanged.connect(self._on_bridge_header_footer_changed)
        self.bridge.openLinkRequested.connect(self._on_open_link_requested)
        self.bridge.editLinkRequested.connect(self.editLinkRequested)
        self._spellcheckBatchReady.connect(self._on_spellcheck_batch_ready)
        self._spellSuggestionsReady.connect(self._on_spell_suggestions_ready)
        self.web_view.loadFinished.connect(self._apply_native_zoom)

        self.web_view.setUrl(QUrl("app://editor/index.html"))

    def showEvent(self, event: QShowEvent) -> None:
        super().showEvent(event)
        self.flush_pending_theme()

    def closeEvent(self, event) -> None:
        self._mark_closed()
        super().closeEvent(event)

    def _mark_closed(self) -> None:
        self._is_closed = True
        for loop in list(self._active_loops):
            if loop.isRunning():
                loop.quit()
        for helper in list(self._export_helper_tabs):
            try:
                helper._mark_closed()
                helper.deleteLater()
            except Exception:
                pass
        self._export_helper_tabs.clear()
        page = getattr(self, "_page", None)
        self._page = None
        if page is not None:
            try:
                page.setWebChannel(None)
            except Exception:
                pass
            try:
                if getattr(self, "web_view", None) is not None:
                    self.web_view.setParent(None)
            except Exception:
                pass
            try:
                page.setParent(None)
            except Exception:
                pass
            try:
                del page
            except Exception:
                pass
            try:
                if getattr(self, "web_view", None) is not None:
                    self.web_view.deleteLater()
            except Exception:
                pass

    # ------------------------------------------------------------------
    # Bridge Signal Handlers
    # ------------------------------------------------------------------

    def _on_bridge_ready(self) -> None:
        if self._is_closed:
            return
        self.is_ready = True

        if self._pending_theme is not None:
            self.set_theme(self._pending_theme)
        self._apply_native_zoom()
        if self._zoom_pct != 100:
            self.set_zoom(self._zoom_pct)
        if self._author != "User":
            self.set_author(self._author)
        if self._track_changes_enabled:
            self.set_track_changes(self._track_changes_enabled)
        if self._view_mode != "print":
            self.set_view_mode(self._view_mode)
        self.set_ruler_visible(self._ruler_visible)
        self.set_spellcheck_enabled(self._spellcheck_enabled)

        if self._pending_payload is not None:
            was_dirty = self.is_modified
            pending = self._pending_payload
            self._pending_payload = None
            self.load_payload(pending)
            if was_dirty:
                self.is_modified = True
                self.modifiedChanged.emit(True)
        elif self._page_setup != DEFAULT_PAGE_SETUP:
            self._run_js(
                f"window.editorAPI && window.editorAPI.setPageSetup({json.dumps(self._page_setup)}, false);"
            )

        self.ready.emit()

    def _on_bridge_content_changed(self) -> None:
        self._edit_revision += 1
        if not self.is_modified:
            self.is_modified = True
            self.modifiedChanged.emit(True)

    def _on_bridge_selection_state(self, state: dict) -> None:
        if isinstance(state, dict):
            self._last_selection_state = dict(state)
            for key in (
                "selectedText",
                "hasSelection",
                "inLink",
                "linkHref",
                "inTable",
                "tableStyle",
                "inImage",
                "imageAlign",
                "imageWrap",
                "inShape",
                "shapeAlign",
                "shapeWrap",
                "activeChangeId",
                "activeCommentId",
                "highlight",
                "viewMode",
                "currentPage",
                "pageCount",
            ):
                if key in state:
                    self._last_context_snapshot[key] = state[key]
        self.selectionStateChanged.emit(state)

    def _on_bridge_stats(self, stats: dict) -> None:
        if isinstance(stats, dict) and "chars" in stats:
            try:
                self._cached_char_count = max(0, int(stats.get("chars") or 0))
            except (TypeError, ValueError):
                self._cached_char_count = 0
        self.statsUpdated.emit(stats if isinstance(stats, dict) else {})

    def _on_bridge_track_changes(self, changes: list) -> None:
        self._track_changes = [
            dict(c) for c in (changes or []) if isinstance(c, dict)
        ]
        self.trackChangesUpdated.emit(list(self._track_changes))

    def _on_bridge_spellcheck_requested(self, words_json: str) -> None:
        if self._is_closed or not self._spellcheck_enabled:
            return
        try:
            words = json.loads(words_json) if words_json else []
        except (TypeError, ValueError):
            words = []
        if not isinstance(words, list):
            return
        cleaned_words = [str(w) for w in words if isinstance(w, str) and w]
        self._spellcheck_gen += 1
        req_gen = self._spellcheck_gen
        if not cleaned_words:
            self._on_spellcheck_batch_ready(req_gen, [])
            return

        def _bg_check() -> None:
            try:
                results = get_spell_checker().check_words_fast(cleaned_words)
            except Exception:
                results = []
            try:
                if not self._is_closed:
                    self._spellcheckBatchReady.emit(req_gen, results)
            except RuntimeError:
                pass

        self._SPELLCHECK_EXECUTOR.submit(_bg_check)

    @Slot(int, object)
    def _on_spellcheck_batch_ready(self, req_gen: int, results: object) -> None:
        if self._is_closed or not self._spellcheck_enabled or req_gen != self._spellcheck_gen:
            return
        payload = results if isinstance(results, (list, dict)) else []
        self._run_js(
            "window.editorAPI && window.editorAPI.applySpellcheckResults("
            f"{json.dumps(payload)});"
        )

    def _on_bridge_spell_suggestions_requested(self, word: str) -> None:
        if self._is_closed or not self._spellcheck_enabled:
            return
        cleaned = str(word or "").strip()
        if not cleaned:
            return

        def _bg_suggest() -> None:
            try:
                sugs = get_spell_checker().suggest(cleaned, limit=6)
            except Exception:
                sugs = []
            try:
                if not self._is_closed:
                    self._spellSuggestionsReady.emit(cleaned, list(sugs or []))
            except RuntimeError:
                pass

        self._SPELLCHECK_EXECUTOR.submit(_bg_suggest)

    @Slot(str, list)
    def _on_spell_suggestions_ready(self, word: str, suggestions: list) -> None:
        if self._is_closed or not self._spellcheck_enabled:
            return
        self._run_js(
            "window.editorAPI && window.editorAPI.applySpellSuggestions("
            f"{json.dumps(str(word or ''))}, {json.dumps(list(suggestions or []))});"
        )

    def _on_bridge_add_dictionary_word(self, word: str) -> None:
        if self._is_closed:
            return
        cleaned = str(word or "").strip()
        if not cleaned:
            return
        get_spell_checker().add_to_dictionary(cleaned, async_save=True)
        self.accept_dictionary_word(cleaned)
        self.dictionaryWordAdded.emit(cleaned)
        self.dictionaryUpdated.emit()

    def _on_open_link_requested(self, href: str) -> None:
        if self._is_closed:
            return
        cleaned = str(href or "").strip()
        if not cleaned:
            return
        url = QUrl(cleaned)
        if not url.scheme():
            url = QUrl(f"https://{cleaned}")
        if (url.scheme() or "").lower() not in ("http", "https", "mailto", "tel"):
            return
        self.openLinkRequested.emit(url.toString())
        QDesktopServices.openUrl(url)

    def _on_bridge_ruler_margins_changed(self, left_in: float, right_in: float) -> None:
        if self._is_closed:
            return
        try:
            left_val = round(float(left_in), 2)
            right_val = round(float(right_in), 2)
        except (TypeError, ValueError):
            return
        self._page_setup["margin_left_in"] = left_val
        self._page_setup["margin_right_in"] = right_val
        if not self.is_modified:
            self.is_modified = True
            self.modifiedChanged.emit(True)

    def _on_bridge_header_footer_changed(self, header_text: str, footer_text: str) -> None:
        if self._is_closed:
            return
        self._page_setup["header_text"] = str(header_text or "")
        self._page_setup["footer_text"] = str(footer_text or "")

    # ------------------------------------------------------------------
    # JavaScript Evaluation Helpers
    # ------------------------------------------------------------------

    def _run_js(
        self,
        script: str,
        callback: Optional[Callable[[Any], None]] = None,
    ) -> None:
        if self._is_closed or getattr(self, "_page", None) is None:
            return
        if callback is not None:
            self._page.runJavaScript(script, callback)
        else:
            self._page.runJavaScript(script)

    def _run_js_sync(self, script: str, timeout_ms: int = 3000) -> Any:
        if (
            self._is_closed
            or getattr(self, "_page", None) is None
            or self._in_sync_js
        ):
            return None

        result_box: Dict[str, Any] = {"done": False, "value": None}
        loop = QEventLoop(self)
        timer = QTimer(self)
        timer.setSingleShot(True)

        def _on_result(val: Any) -> None:
            result_box["value"] = val
            result_box["done"] = True
            if loop.isRunning():
                loop.quit()

        def _on_timeout() -> None:
            if loop.isRunning():
                loop.quit()

        timer.timeout.connect(_on_timeout)
        self._active_loops.append(loop)
        self._in_sync_js = True
        try:
            timer.start(max(50, int(timeout_ms)))
            self._page.runJavaScript(script, _on_result)
            if not result_box["done"] and not self._is_closed:
                loop.exec()
        finally:
            self._in_sync_js = False
            timer.stop()
            if loop in self._active_loops:
                self._active_loops.remove(loop)
            timer.deleteLater()
            loop.deleteLater()

        return result_box["value"]

    @staticmethod
    def _decode_js_json(val: Any) -> Any:
        if isinstance(val, (dict, list)):
            return val
        if isinstance(val, str) and val:
            try:
                return json.loads(val)
            except (TypeError, ValueError):
                return None
        return None

    def _run_js_json(
        self,
        expr: str,
        callback: Callable[[Any], None],
    ) -> None:
        wrapped = (
            "(() => { const _v = ("
            + expr
            + "); return _v === undefined ? null : JSON.stringify(_v); })()"
        )
        self._run_js(wrapped, lambda raw: callback(self._decode_js_json(raw)))

    def _run_js_json_sync(self, expr: str, timeout_ms: int = 3000) -> Any:
        wrapped = (
            "(() => { const _v = ("
            + expr
            + "); return _v === undefined ? null : JSON.stringify(_v); })()"
        )
        return self._decode_js_json(self._run_js_sync(wrapped, timeout_ms=timeout_ms))

    # ------------------------------------------------------------------
    # Find & Replace Bar Slots
    # ------------------------------------------------------------------

    def show_find_bar(self, replace_focus: bool = False) -> None:
        self.find_bar.show()
        target = self.replace_input if replace_focus else self.find_input
        target.setFocus()
        target.selectAll()

    def _hide_find_bar(self) -> None:
        self.find_bar.hide()
        self.web_view.setFocus()

    def _find_next(self, forward: bool = True) -> None:
        query = self.find_input.text()
        if not query:
            self.find_status_label.setText("")
            return
        case_sensitive = self.case_checkbox.isChecked()
        whole_word = self._whole_word_cb.isChecked()
        use_regex = self._regex_cb.isChecked()
        expr = (
            "window.editorAPI ? window.editorAPI.findNext("
            f"{json.dumps(query)}, {json.dumps(case_sensitive)}, {json.dumps(forward)}, "
            f"{json.dumps(whole_word)}, {json.dumps(use_regex)}"
            ") : null"
        )

        def _on_done(res: Any) -> None:
            if isinstance(res, dict) and res.get("found"):
                idx = int(res.get("index", 0)) + 1
                total = int(res.get("total", 0))
                self.find_status_label.setText(f"{idx} / {total}")
            else:
                self.find_status_label.setText("No matches")

        self._run_js_json(expr, _on_done)

    def _replace_current(self) -> None:
        query = self.find_input.text()
        if not query:
            return
        replacement = self.replace_input.text()
        case_sensitive = self.case_checkbox.isChecked()
        whole_word = self._whole_word_cb.isChecked()
        use_regex = self._regex_cb.isChecked()
        expr = (
            "window.editorAPI ? window.editorAPI.replaceCurrent("
            f"{json.dumps(query)}, {json.dumps(replacement)}, {json.dumps(case_sensitive)}, "
            f"{json.dumps(whole_word)}, {json.dumps(use_regex)}"
            ") : null"
        )

        def _on_done(res: Any) -> None:
            if isinstance(res, dict):
                total = int(res.get("total", 0))
                if total > 0:
                    self.find_status_label.setText(f"{total} left")
                else:
                    self.find_status_label.setText("No matches")

        self._run_js_json(expr, _on_done)

    def _replace_all(self) -> None:
        query = self.find_input.text()
        if not query:
            return
        replacement = self.replace_input.text()
        case_sensitive = self.case_checkbox.isChecked()
        whole_word = self._whole_word_cb.isChecked()
        use_regex = self._regex_cb.isChecked()
        expr = (
            "window.editorAPI ? window.editorAPI.replaceAll("
            f"{json.dumps(query)}, {json.dumps(replacement)}, {json.dumps(case_sensitive)}, "
            f"{json.dumps(whole_word)}, {json.dumps(use_regex)}"
            ") : null"
        )

        def _on_done(res: Any) -> None:
            if isinstance(res, dict):
                count = int(res.get("count", 0))
                self.find_status_label.setText(f"Replaced {count}")

        self._run_js_json(expr, _on_done)

    # ------------------------------------------------------------------
    # Source Markdown Split Pane
    # ------------------------------------------------------------------

    def toggle_source_split(self) -> None:
        if self.source_pane.isVisible():
            self.source_pane.hide()
            return
        if not self.source_editor.document().isModified():
            self._refresh_source_markdown()
        self.source_pane.show()
        total_w = max(400, self.splitter.width() or self.width() or 800)
        self.splitter.setSizes([int(total_w * 0.6), int(total_w * 0.4)])

    def _refresh_source_markdown(self) -> None:
        if self.source_editor.document().isModified() and QMessageBox.question(
            self, "Refresh Markdown", "Discard unapplied source edits?",
            QMessageBox.Yes | QMessageBox.Cancel, QMessageBox.Cancel
        ) != QMessageBox.Yes:
            return
        try:
            snapshot = self.get_payload_sync(strict=True)
        except RuntimeError as exc:
            QMessageBox.warning(self, "Refresh Markdown", str(exc))
            return
        md_text = prosemirror_to_markdown(snapshot, include_deleted=False, include_comments=True)
        self._source_snapshot = snapshot
        self.source_editor.setPlainText(md_text)

    def _apply_source_markdown(self) -> None:
        if not self.source_editor.document().isModified():
            return
        try:
            current = self.get_payload_sync(strict=True)
        except RuntimeError as exc:
            QMessageBox.warning(self, "Apply Markdown", str(exc))
            return
        if current != self._source_snapshot and QMessageBox.question(
            self, "Canvas changed", "Replace newer canvas edits with this Markdown?",
            QMessageBox.Yes | QMessageBox.Cancel, QMessageBox.Cancel
        ) != QMessageBox.Yes:
            return
        md_text = self.source_editor.toPlainText()
        base_path = os.path.dirname(self.file_path) if self.file_path else None
        payload = markdown_to_prosemirror(md_text, base_path=base_path)
        self.load_payload(payload)
        try:
            self._source_snapshot = self.get_payload_sync(strict=True)
        except RuntimeError as exc:
            QMessageBox.warning(self, "Apply Markdown", str(exc))
            return
        self.source_editor.document().setModified(False)
        self.is_modified = True
        self.modifiedChanged.emit(True)

    # ------------------------------------------------------------------
    # Public Document & Editor API (matching window.editorAPI)
    # ------------------------------------------------------------------

    @staticmethod
    def _count_ast_chars(node: Any) -> int:
        if not isinstance(node, dict):
            return 0
        total = 0
        stack: List[Any] = [node]
        while stack:
            cur = stack.pop()
            if not isinstance(cur, dict):
                continue
            if cur.get("type") == "text":
                total += len(str(cur.get("text") or ""))
            children = cur.get("content")
            if isinstance(children, list):
                stack.extend(children)
        return total

    def get_cached_char_count(self) -> int:
        return self._cached_char_count

    def load_payload(self, payload: dict) -> None:
        self._edit_revision += 1
        data = copy.deepcopy(dict(payload or {}))
        self._comments = copy.deepcopy(list(data.get("comments") or []))
        self._page_setup = {
            **copy.deepcopy(DEFAULT_PAGE_SETUP),
            **dict(data.get("page_setup") or {}),
        }
        self._cached_char_count = self._count_ast_chars(data.get("doc"))

        if not self.is_ready:
            self._pending_payload = data
            return

        payload_json = json.dumps(data)
        script = f"window.editorAPI && window.editorAPI.loadPayload({payload_json});"
        if self._capture_import:
            self._capture_import = False
            def remember(data):
                if isinstance(data, str) and not self._is_closed:
                    self.docx_baseline = json.loads(data)
            self._run_js(script + "JSON.stringify(window.editorAPI.getPayload());", remember)
        else:
            self._run_js(script)
        self.is_modified = False
        self.modifiedChanged.emit(False)

    def get_payload_sync(self, strict: bool = False) -> dict:
        if not self.is_ready:
            if strict:
                raise RuntimeError("Wait for the editor to finish loading before saving.")
            if self._pending_payload is not None:
                return copy.deepcopy(self._pending_payload)
            return {
                "doc": {"type": "doc", "content": [{"type": "paragraph"}]},
                "comments": copy.deepcopy(self._comments),
                "page_setup": copy.deepcopy(self._page_setup),
            }

        res = self._run_js_json_sync("window.editorAPI ? window.editorAPI.getPayload() : null")
        if isinstance(res, dict):
            self._comments = copy.deepcopy(list(res.get("comments") or []))
            self._page_setup = {
                **copy.deepcopy(DEFAULT_PAGE_SETUP),
                **dict(res.get("page_setup") or {}),
            }
            return res

        if strict:
            raise RuntimeError("Timed out reading current document state from editor.")

        return {
            "doc": {"type": "doc", "content": [{"type": "paragraph"}]},
            "comments": copy.deepcopy(self._comments),
            "page_setup": copy.deepcopy(self._page_setup),
        }

    def set_dirty(self, dirty: bool) -> None:
        dirty_flag = bool(dirty)
        if dirty_flag:
            self._edit_revision += 1
        if not dirty_flag and self.is_ready:
            self._run_js("window.editorAPI && window.editorAPI.clearDirty();")
        self.is_modified = dirty_flag
        self.modifiedChanged.emit(dirty_flag)

    def exec_cmd(self, cmd: str, args: Any = None) -> None:
        cmd_js = json.dumps(str(cmd))
        if args is None:
            self._run_js(f"window.editorAPI && window.editorAPI.execCommand({cmd_js});")
        else:
            args_js = json.dumps(args)
            self._run_js(
                f"window.editorAPI && window.editorAPI.execCommand({cmd_js}, {args_js});"
            )

    def insert_table(self, rows: int = 3, cols: int = 3) -> None:
        self._run_js(
            f"window.editorAPI && window.editorAPI.insertTable({int(rows)}, {int(cols)});"
        )

    def insert_image(self, attrs: dict) -> None:
        self._run_js(
            f"window.editorAPI && window.editorAPI.insertImage({json.dumps(dict(attrs or {}))});"
        )

    def insert_shape(self, attrs: Optional[dict] = None) -> None:
        self._run_js(
            f"window.editorAPI && window.editorAPI.insertShape({json.dumps(dict(attrs or {}))});"
        )

    def insert_page_break(self, orientation: Optional[str] = None) -> None:
        self._run_js(
            f"window.editorAPI && window.editorAPI.insertPageBreak({json.dumps(orientation)});"
        )

    def insert_section_break(
        self, orientation: str = "landscape", columns: int = 1
    ) -> None:
        try:
            cols = int(columns)
        except (TypeError, ValueError):
            cols = 1
        cols = cols if cols in (1, 2, 3) else 1
        self._run_js(
            "window.editorAPI && window.editorAPI.insertSectionBreak("
            f"{json.dumps(orientation)}, {cols});"
        )

    def set_table_style(self, style_name: str) -> None:
        self._run_js(
            "window.editorAPI && window.editorAPI.setTableStyle("
            f"{json.dumps(str(style_name or 'modern'))});"
        )

    def set_view_mode(self, mode: str) -> None:
        norm = "continuous" if str(mode or "").strip().lower() == "continuous" else "print"
        self._view_mode = norm
        if self.is_ready:
            self._run_js(
                f"window.editorAPI && window.editorAPI.setViewMode({json.dumps(norm)});"
            )

    def get_context_snapshot_sync(self) -> Dict[str, Any]:
        if not self.is_ready or self._is_closed:
            return dict(self._last_context_snapshot)
        res = self._run_js_json_sync(
            "window.editorAPI ? window.editorAPI.getContextSnapshot() : null",
            timeout_ms=1500,
        )
        if isinstance(res, dict):
            self._last_context_snapshot.update(res)
        return dict(self._last_context_snapshot)

    def get_context_snapshot_async(
        self,
        callback: Callable[[Dict[str, Any]], None],
        timeout_ms: int = 250,
    ) -> None:
        if self._is_closed or not self.is_ready:
            callback(dict(self._last_context_snapshot))
            return

        fired = [False]
        timer = QTimer(self)
        timer.setSingleShot(True)

        def _on_result(res: Any) -> None:
            if fired[0]:
                return
            fired[0] = True
            timer.stop()
            timer.deleteLater()
            if isinstance(res, dict):
                self._last_context_snapshot.update(res)
            if not self._is_closed:
                callback(dict(self._last_context_snapshot))

        def _on_timeout() -> None:
            if fired[0]:
                return
            fired[0] = True
            timer.deleteLater()
            if not self._is_closed:
                callback(dict(self._last_context_snapshot))

        timer.timeout.connect(_on_timeout)
        timer.start(max(1, int(timeout_ms)))
        self._run_js_json(
            "window.editorAPI ? window.editorAPI.getContextSnapshot() : null",
            _on_result,
        )

    def trigger_web_action(self, web_action: QWebEnginePage.WebAction) -> None:
        if self._is_closed or getattr(self, "web_view", None) is None:
            return
        self.web_view.triggerPageAction(web_action)

    def insert_math(self, latex: str = "", block: bool = False) -> None:
        self._run_js(
            "window.editorAPI && window.editorAPI.insertMath("
            f"{json.dumps(str(latex or ''))}, {json.dumps(bool(block))});"
        )

    def insert_text_at_cursor(self, text: str) -> None:
        self._run_js(
            "window.editorAPI && window.editorAPI.insertTextAtCursor("
            f"{json.dumps(str(text or ''))});"
        )

    def insert_dictated_text(self, text: str, auto_space: bool = True) -> None:
        self._run_js(
            "window.editorAPI && window.editorAPI.insertDictatedText("
            f"{json.dumps(str(text or ''))}, {json.dumps(bool(auto_space))});"
        )

    def get_selected_text_sync(self, strict: bool = False) -> str:
        if strict and not self.is_ready:
            raise RuntimeError("Wait for the editor to finish loading.")
        if not self.is_ready:
            return ""
        res = self._run_js_sync(
            "window.editorAPI ? window.editorAPI.getSelectedText() : null;"
        )
        if strict and not isinstance(res, str):
            raise RuntimeError("Could not read the current selection. Please retry.")
        return str(res) if res is not None else ""

    def get_markdown_sync(
        self,
        include_deleted: bool = False,
        include_comments: bool = True,
        strict: bool = False,
    ) -> str:
        payload = self.get_payload_sync(strict=strict)
        return prosemirror_to_markdown(
            payload,
            include_deleted=include_deleted,
            include_comments=include_comments,
        )

    def _apply_native_zoom(self, _ok: bool = True) -> None:
        if self._is_closed or getattr(self, "web_view", None) is None:
            return
        factor = max(0.25, min(3.0, self._zoom_pct / 100.0))
        self.web_view.setZoomFactor(factor)

    def set_zoom(self, pct: int) -> None:
        self._zoom_pct = max(25, min(300, int(pct)))
        self._apply_native_zoom()
        if self.is_ready:
            self._run_js(f"window.editorAPI && window.editorAPI.setZoom({self._zoom_pct});")

    def set_theme(self, theme_dict: dict) -> None:
        self._pending_theme = dict(theme_dict or {})
        desk_bg = str(self._pending_theme.get("desk_bg") or self._pending_theme.get("deskBg") or "").strip()
        if desk_bg and QColor(desk_bg).isValid() and hasattr(self, "_page") and self._page is not None:
            self._page.setBackgroundColor(QColor(desk_bg))
        src_font = str(self._pending_theme.get("source_font") or "").strip()
        src_size = self._pending_theme.get("source_font_size")
        if hasattr(self, "source_editor") and (src_font or src_size):
            f = self.source_editor.font()
            if src_font:
                f.setFamily(src_font)
            if src_size:
                try:
                    f.setPointSize(max(7, min(36, int(src_size))))
                except (TypeError, ValueError):
                    pass
            self.source_editor.setFont(f)
        if not self.is_ready or not self.isVisible():
            self._theme_dirty_for_web = True
            return
        self._theme_dirty_for_web = False
        self._run_js(
            f"window.editorAPI && window.editorAPI.setTheme({json.dumps(self._pending_theme)});"
        )

    def flush_pending_theme(self) -> None:
        if (
            not self._is_closed
            and self._theme_dirty_for_web
            and self.is_ready
            and self._pending_theme is not None
        ):
            self._theme_dirty_for_web = False

            def _push() -> None:
                if self._is_closed or not self.is_ready or self._pending_theme is None:
                    return
                self._run_js(
                    f"window.editorAPI && window.editorAPI.setTheme({json.dumps(self._pending_theme)});"
                )

            QTimer.singleShot(20, _push)

    def set_page_setup(self, setup: dict) -> None:
        patch = dict(setup or {})
        merged = {**self._page_setup, **patch}
        if "margin" in patch:
            for side in ("top", "bottom", "left", "right"):
                key = f"margin_{side}_in"
                merged[key] = patch.get(key)
        self._page_setup = merged
        if not self.is_ready:
            if self._pending_payload is not None:
                self._pending_payload["page_setup"] = copy.deepcopy(merged)
            return
        self._run_js(
            f"window.editorAPI && window.editorAPI.setPageSetup({json.dumps(merged)});"
        )

    def set_track_changes(self, enabled: bool) -> None:
        self._track_changes_enabled = bool(enabled)
        if self.is_ready:
            self._run_js(
                "window.editorAPI && window.editorAPI.setTrackChanges("
                f"{json.dumps(self._track_changes_enabled)});"
            )

    def set_author(self, author: str) -> None:
        self._author = str(author or "User").strip() or "User"
        if self.is_ready:
            self._run_js(
                f"window.editorAPI && window.editorAPI.setAuthor({json.dumps(self._author)});"
            )

    def apply_ai_suggestion(
        self, hunks: list, replace_selection: bool = True
    ) -> bool:
        if not self.is_ready:
            return False
        res = self._run_js_sync(
            "window.editorAPI ? window.editorAPI.applyAISuggestion("
            f"{json.dumps(list(hunks or []))}, {json.dumps(bool(replace_selection))}"
            ") : false;"
        )
        return bool(res)

    def apply_structured_track_changes(self, merged_doc: dict) -> bool:
        if not self.is_ready:
            return False
        payload_str = json.dumps(dict(merged_doc or {}))
        res = self._run_js_sync(
            "window.editorAPI ? window.editorAPI.applyStructuredTrackChanges("
            f"{json.dumps(payload_str)}) : false;"
        )
        return bool(res)

    def set_ruler_visible(self, visible: bool) -> None:
        self._ruler_visible = bool(visible)
        if self.is_ready:
            self._run_js(
                "window.editorAPI && window.editorAPI.setRulerVisible("
                f"{json.dumps(self._ruler_visible)});"
            )

    def set_columns(self, cols: int) -> None:
        try:
            norm = int(cols)
        except (TypeError, ValueError):
            norm = 1
        norm = norm if norm in (1, 2, 3) else 1
        self._page_setup["columns"] = norm
        if not self.is_ready:
            if self._pending_payload is not None:
                self._pending_payload.setdefault("page_setup", {})["columns"] = norm
        else:
            self._run_js(
                f"window.editorAPI && window.editorAPI.setColumns({norm});"
            )
        if not self.is_modified:
            self.is_modified = True
            self.modifiedChanged.emit(True)

    def set_spellcheck_enabled(self, enabled: bool) -> None:
        self._spellcheck_enabled = bool(enabled)
        if self.is_ready:
            self._run_js(
                "window.editorAPI && window.editorAPI.setSpellcheckEnabled("
                f"{json.dumps(self._spellcheck_enabled)});"
            )

    def recheck_spelling(self) -> None:
        if self.is_ready and self._spellcheck_enabled:
            self._run_js(
                "window.editorAPI && window.editorAPI.setSpellcheckEnabled(true);"
            )

    def accept_dictionary_word(self, word: str) -> None:
        cleaned = str(word or "").strip()
        if cleaned and self.is_ready and self._spellcheck_enabled:
            self._run_js(
                "window.editorAPI && window.editorAPI.acceptDictionaryWord("
                f"{json.dumps(cleaned)});"
            )

    def ignore_spellcheck_word(self, word: str) -> None:
        cleaned = str(word or "").strip()
        if cleaned and self.is_ready and self._spellcheck_enabled:
            self._run_js(
                "window.editorAPI && window.editorAPI.ignoreSpellcheckWord("
                f"{json.dumps(cleaned)});"
            )

    def replace_range_text(self, from_pos: int, to_pos: int, replacement: str) -> bool:
        if not self.is_ready:
            return False
        res = self._run_js_sync(
            "window.editorAPI ? window.editorAPI.replaceRangeText("
            f"{int(from_pos)}, {int(to_pos)}, {json.dumps(str(replacement))}"
            ") : false;"
        )
        return bool(res)

    def insert_caption(self, label: str = "Figure", text: str = "") -> bool:
        if not self.is_ready:
            return False
        lbl = str(label or "Figure")
        res = self._run_js_sync(
            "window.editorAPI ? window.editorAPI.insertCaption("
            f"{json.dumps(lbl)}, {json.dumps(str(text or ''))}"
            ") : false;"
        )
        return bool(res)

    def insert_cross_ref(self, target_id: str) -> bool:
        if not self.is_ready:
            return False
        tid = str(target_id or "").strip()
        if not tid:
            return False
        res = self._run_js_sync(
            "window.editorAPI ? window.editorAPI.insertCrossRef("
            f"{json.dumps(tid)}) : false;"
        )
        return bool(res)

    def list_captions_sync(self) -> list:
        if not self.is_ready:
            return []
        res = self._run_js_json_sync(
            "window.editorAPI ? window.editorAPI.listCaptions() : []"
        )
        return list(res) if isinstance(res, list) else []

    def accept_change(self, change_id: str) -> None:
        self._run_js(
            f"window.editorAPI && window.editorAPI.acceptChange({json.dumps(str(change_id))});"
        )

    def reject_change(self, change_id: str) -> None:
        self._run_js(
            f"window.editorAPI && window.editorAPI.rejectChange({json.dumps(str(change_id))});"
        )

    def accept_all_changes(self) -> None:
        self._run_js("window.editorAPI && window.editorAPI.acceptAllChanges();")

    def reject_all_changes(self) -> None:
        self._run_js("window.editorAPI && window.editorAPI.rejectAllChanges();")

    def add_comment_on_selection(self, comment_id: str) -> dict:
        cid = str(comment_id or "")
        if not self.is_ready:
            return {"ok": False, "commentId": cid, "quote": ""}
        res = self._run_js_json_sync(
            "window.editorAPI ? window.editorAPI.addCommentOnSelection("
            f"{json.dumps(cid)}) : null"
        )
        if isinstance(res, dict):
            return res
        return {"ok": False, "commentId": cid, "quote": ""}

    def add_comment_on_quote(self, comment_id: str, quote: str) -> dict:
        cid = str(comment_id or "").strip()
        q = str(quote or "").strip()
        if not self.is_ready or not cid or not q:
            return {"ok": False, "commentId": cid, "quote": q}
        js_expr = (
            "(() => {"
            " if (!window.editorAPI) return null;"
            " if (typeof window.editorAPI.addCommentOnQuote === 'function') {"
            f"   return window.editorAPI.addCommentOnQuote({json.dumps(cid)}, {json.dumps(q)});"
            " }"
            " if (typeof window.editorAPI.findNext === 'function' && typeof window.editorAPI.addCommentOnSelection === 'function') {"
            f"   let m = window.editorAPI.findNext({json.dumps(q)}, true, true, false, false);"
            "   if (!m || !m.found) {"
            f"     m = window.editorAPI.findNext({json.dumps(q)}, false, true, false, false);"
            "   }"
            "   if (m && m.found) {"
            f"     return window.editorAPI.addCommentOnSelection({json.dumps(cid)});"
            "   }"
            " }"
            " return null;"
            "})()"
        )
        res = self._run_js_json_sync(js_expr)
        if isinstance(res, dict):
            return res
        return {"ok": False, "commentId": cid, "quote": q}

    def remove_comment_mark(self, comment_id: str) -> None:
        self._run_js(
            "window.editorAPI && window.editorAPI.removeCommentMark("
            f"{json.dumps(str(comment_id or ''))});"
        )

    def set_comments_meta(self, comments: list) -> None:
        self._comments = copy.deepcopy(list(comments or []))
        if not self.is_ready:
            if self._pending_payload is not None:
                self._pending_payload["comments"] = copy.deepcopy(self._comments)
            return
        self._run_js(
            "window.editorAPI && window.editorAPI.setCommentsMeta("
            f"{json.dumps(self._comments)});"
        )

    def scroll_to_comment(self, comment_id: str) -> None:
        self._run_js(
            "window.editorAPI && window.editorAPI.scrollToComment("
            f"{json.dumps(str(comment_id or ''))});"
        )

    def scroll_to_heading(self, index: int) -> None:
        self._run_js(
            f"window.editorAPI && window.editorAPI.scrollToHeading({int(index)});"
        )

    def scroll_to_change(self, change_id: str) -> None:
        self._run_js(
            "window.editorAPI && window.editorAPI.scrollToChange("
            f"{json.dumps(str(change_id or ''))});"
        )

    def _build_page_layout(
        self, orientation_override: Optional[str] = None
    ) -> QPageLayout:
        setup = self._page_setup or DEFAULT_PAGE_SETUP
        size_key = str(setup.get("page_size") or "Letter").strip().lower()
        if size_key in _PAGE_SIZE_IDS:
            page_size = QPageSize(_PAGE_SIZE_IDS[size_key])
        else:
            canon = _PAGE_DIM_CANON.get(size_key, "Letter")
            w_in, h_in = PAGE_DIMENSIONS[canon]
            page_size = QPageSize(QSizeF(w_in, h_in), QPageSize.Unit.Inch, canon)

        ori_raw = (
            str(orientation_override or setup.get("orientation") or "portrait")
            .strip()
            .lower()
        )
        orientation = (
            QPageLayout.Orientation.Landscape
            if ori_raw == "landscape"
            else QPageLayout.Orientation.Portrait
        )

        margin_key = str(setup.get("margin") or "Normal").strip().lower()
        margin_canon = _MARGIN_CANON.get(margin_key, "Normal")
        m_in = float(MARGIN_INCHES.get(margin_canon, 1.0))

        def _opt_margin(key: str, fallback: float) -> float:
            raw = setup.get(key)
            if raw is None or raw == "":
                return fallback
            try:
                val = float(raw)
                return val if val > 0.0 else fallback
            except (TypeError, ValueError):
                return fallback

        left_m = _opt_margin("margin_left_in", m_in)
        right_m = _opt_margin("margin_right_in", m_in)
        margins = QMarginsF(left_m, _opt_margin("margin_top_in", m_in),
                            right_m, _opt_margin("margin_bottom_in", m_in))

        return QPageLayout(page_size, orientation, margins, QPageLayout.Unit.Inch)

    def _render_pdf_sections(self, groups, setup, output_path, callback):
        tmp_dir = tempfile.mkdtemp(prefix="np_pdf_sections_")
        tmp_pdfs: List[str] = [
            os.path.join(tmp_dir, f"section_{idx:03d}.pdf")
            for idx in range(len(groups))
        ]

        temp_tab = WordDocumentTab(self.profile)
        temp_tab._spellcheck_enabled = False
        if isinstance(self._pending_theme, dict):
            pdf_theme = {
                "mode": "light",
                "visual_font": self._pending_theme.get("visual_font", "Calibri"),
                "visual_font_size": self._pending_theme.get("visual_font_size", 11),
            }
            temp_tab._pending_theme = pdf_theme
            temp_tab._theme_dirty_for_web = True
        temp_tab.resize(1024, 900)
        temp_tab.hide()
        self._export_helper_tabs.append(temp_tab)

        state: Dict[str, Any] = {"idx": 0, "finished": False}
        timeout_timer = QTimer(self)
        timeout_timer.setSingleShot(True)

        def _finish(ok: bool) -> None:
            if state["finished"]:
                return
            state["finished"] = True
            try:
                timeout_timer.stop()
                timeout_timer.deleteLater()
            except Exception:
                pass
            try:
                temp_tab._page.pdfPrintingFinished.disconnect(_on_section_pdf_finished)
            except (RuntimeError, TypeError):
                pass
            try:
                temp_tab.ready.disconnect(_print_current_group)
            except (RuntimeError, TypeError):
                pass

            final_ok = False
            try:
                if ok and not self._is_closed:
                    final_ok = bool(
                        merge_section_pdfs(tmp_pdfs, output_path, setup)
                    )
            finally:
                if temp_tab in self._export_helper_tabs:
                    self._export_helper_tabs.remove(temp_tab)
                try:
                    temp_tab._mark_closed()
                    temp_tab.deleteLater()
                except Exception:
                    pass
                shutil.rmtree(tmp_dir, ignore_errors=True)

            if callback is not None and not self._is_closed:
                callback(output_path, final_ok)

        def _print_current_group() -> None:
            if state["finished"] or self._is_closed:
                _finish(False)
                return
            idx = int(state["idx"])
            if idx >= len(groups):
                _finish(True)
                return
            grp = groups[idx]
            sec_setup = copy.deepcopy(setup)
            sec_setup["orientation"] = grp["orientation"]
            sec_setup["columns"] = grp["columns"]
            sec_payload = {
                "doc": {"type": "doc", "content": grp["blocks"]},
                "comments": [],
                "page_setup": sec_setup,
                "lockCaptionNumbering": True,
            }
            if idx == 0 and temp_tab._pending_theme:
                temp_tab._run_js(f"window.editorAPI.setTheme({json.dumps(temp_tab._pending_theme)})")
            temp_tab.load_payload(sec_payload)
            # Only the private print copy accepts revisions. Wait for fonts and pictures to settle.
            temp_tab._run_js("""
                window.__printReady = false;
                window.editorAPI.acceptAllChanges();
                document.body.offsetHeight;
                Promise.all([document.fonts.ready, ...Array.from(document.images,
                    image => image.decode().catch(() => null))]).then(() => {
                    document.body.offsetHeight;
                    window.__printReady = true;
                });
            """)

            def check_ready(ready):
                if state["finished"] or self._is_closed or temp_tab._is_closed:
                    _finish(False)
                elif ready:
                    temp_tab._page.printToPdf(tmp_pdfs[idx], temp_tab._build_page_layout())
                else:
                    QTimer.singleShot(30, temp_tab, poll_ready)

            def poll_ready():
                if not state["finished"]:
                    temp_tab._run_js("window.__printReady === true", check_ready)

            poll_ready()

        def _on_section_pdf_finished(finished_path: str, success: bool) -> None:
            if state["finished"]:
                return
            idx = int(state["idx"])
            if idx >= len(tmp_pdfs):
                return
            expected_norm = os.path.normcase(os.path.abspath(tmp_pdfs[idx]))
            if os.path.normcase(os.path.abspath(finished_path)) != expected_norm:
                return
            if not success:
                _finish(False)
                return
            state["idx"] = idx + 1
            _print_current_group()

        timeout_timer.timeout.connect(lambda: _finish(False))
        timeout_timer.start(45000 + 5000 * len(groups))

        temp_tab._page.pdfPrintingFinished.connect(_on_section_pdf_finished)
        if temp_tab.is_ready:
            _print_current_group()
        else:
            temp_tab.ready.connect(_print_current_group)

    def export_pdf(self, output_path: str, callback=None) -> None:
        """Render one immutable snapshot, independent of zoom, editor overlays and theme."""
        try:
            if self._is_closed or not self.is_ready:
                raise RuntimeError("Editor unavailable")
            payload = self.get_payload_sync(strict=True)
            os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
        except (RuntimeError, OSError):
            if callback:
                callback(output_path, False)
            return
        setup = payload["page_setup"]
        baked_doc = _bake_captions_and_crossrefs(payload["doc"])
        orientation = setup.get("orientation", "portrait")
        columns = setup.get("columns", 1)
        groups = []
        blocks = []

        def finish_page():
            groups.append(dict(orientation=orientation, columns=columns,
                               blocks=blocks or [{"type": "paragraph"}]))

        for block in baked_doc.get("content", []):
            btype = block.get("type")
            if btype in ("sectionBreak", "pageBreak"):
                attrs = block.get("attrs") or {}
                next_orient = attrs.get("orientation") or orientation
                next_cols = (attrs.get("columns") or columns) if btype == "sectionBreak" else columns
                if next_orient != orientation or next_cols != columns:
                    finish_page()
                    blocks = []
                    orientation = next_orient
                    columns = next_cols
                else:
                    blocks.append(block)
            else:
                blocks.append(block)
        finish_page()
        self._render_pdf_sections(groups, setup, output_path, callback)
