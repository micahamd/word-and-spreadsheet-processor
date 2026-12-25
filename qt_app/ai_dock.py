"""PySide6 AI Assistant Dock, Streaming Worker, and Settings Dialog.

Reuses the headless AI backend from ``ai_chat.py`` (``AISettings``,
``ChatHistoryManager``, ``ChatMessage``, ``ImageProcessor``, and
``get_llm_client`` / provider client classes).
"""

from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
import inspect
import math
import os
from pathlib import Path
import re
import sys
import threading
from typing import Any, Callable, Dict, List, Optional, Tuple
import uuid

from PySide6.QtCore import QEvent, QObject, QPoint, QRect, Qt, QSize, QThread, Signal, QTimer
from PySide6.QtGui import QAction, QColor, QFont, QIcon, QKeySequence, QPixmap, QTextCursor, QTextOption
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QDockWidget,
    QDoubleSpinBox,
    QFileDialog,
    QFormLayout,
    QFrame,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QLayout,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMenu,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QSpinBox,
    QStackedWidget,
    QTabWidget,
    QTextBrowser,
    QTextEdit,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

# Ensure project root is importable when running from qt_app/ or root.
_ROOT_DIR = str(Path(__file__).resolve().parent.parent)
if _ROOT_DIR not in sys.path:
    sys.path.insert(0, _ROOT_DIR)

import ai_chat  # noqa: E402
from ai_chat import (  # noqa: E402
    AISettings,
    AgyClient,
    AnthropicClient,
    CLI_PROVIDER_PRESETS,
    ChatHistoryManager,
    ChatMessage,
    CliClient,
    DeepSeekClient,
    CodexClient,
    ResponsesClient,
    GeminiClient,
    ImageProcessor,
    LLMClient,
    OllamaClient,
    PIL_AVAILABLE,
    _normalize_ollama_url,
    discover_ai_providers,
    find_antigravity_cli_command,
    find_codex_cli_command,
    get_ai_settings,
    get_chat_history_manager,
    get_llm_client,
    launch_cli_auth_window,
    list_antigravity_models,
    probe_ollama_server,
)

try:
    from core.ai_suggestions import extract_ai_comment_actions
except Exception:
    def extract_ai_comment_actions(_ai_response: str) -> List[Dict[str, Any]]:
        return []


_PROVIDER_LABELS: List[Tuple[str, str]] = [
    ("agy", "Google Antigravity CLI (agy)"),
    ("anthropic", "Anthropic Claude"),
    ("gemini", "Google Gemini"),
    ("openai", "OpenAI Responses API"),
    ("codex", "Codex CLI"),
    ("deepseek", "DeepSeek"),
    ("ollama", "Ollama (Local)"),
    ("cli", "Custom Interactive CLI"),
]

_IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp"}
_DOC_EXTS = {".pdf", ".docx", ".pptx", ".xlsx", ".xls", ".epub"}


def _provider_models(settings: AISettings, provider: str) -> List[str]:
    """Return cached or default model list for the specified provider."""
    key_map = {
        "agy": ("cached_agy_models", AISettings.AGY_MODELS),
        "antigravity": ("cached_agy_models", AISettings.AGY_MODELS),
        "anthropic": ("cached_anthropic_models", AISettings.ANTHROPIC_MODELS),
        "gemini": ("cached_gemini_models", AISettings.GEMINI_MODELS),
        "deepseek": ("cached_deepseek_models", AISettings.DEEPSEEK_MODELS),
        "openai": ("cached_openai_models", AISettings.OPENAI_MODELS),
        "codex": ("cached_codex_models", AISettings.CODEX_MODELS),
        "ollama": ("cached_ollama_models", AISettings.OLLAMA_MODELS),
    }
    entry = key_map.get(provider)
    if not entry:
        return []
    cache_key, fallback = entry
    cached = settings.get(cache_key, [])
    return list(cached) if cached else list(fallback)


def _format_bytes(num_bytes: int) -> str:
    if num_bytes < 1024:
        return f"{max(0, int(num_bytes))} B"
    if num_bytes < 1024 * 1024:
        return f"{max(1, round(num_bytes / 1024))} KB"
    return f"{num_bytes / (1024 * 1024):.1f} MB"


def _format_timestamp(ts: str) -> str:
    try:
        return datetime.fromisoformat(ts).strftime("%H:%M")
    except Exception:
        return ""


def _blend_hex(base_hex: str, overlay_hex: str, weight: float) -> str:
    base = QColor(base_hex)
    over = QColor(overlay_hex)
    if not base.isValid() or not over.isValid():
        return base_hex
    w = max(0.0, min(1.0, float(weight)))
    r = round(base.red() * (1.0 - w) + over.red() * w)
    g = round(base.green() * (1.0 - w) + over.green() * w)
    b = round(base.blue() * (1.0 - w) + over.blue() * w)
    return QColor(r, g, b).name()


def _contrast_fg(bg_hex: str) -> str:
    c = QColor(bg_hex)
    if not c.isValid():
        return "#ffffff"
    lum = (0.299 * c.red() + 0.587 * c.green() + 0.114 * c.blue()) / 255.0
    return "#0f172a" if lum > 0.62 else "#ffffff"


# =============================================================================
# Background Streaming Worker
# =============================================================================


class AIStreamWorker(QThread):
    """Run ``client.send_message_stream(...)`` off the GUI thread."""

    chunkReceived = Signal(str)
    reasoningReceived = Signal(str)
    finishedText = Signal(str)
    finishedMeta = Signal(str, dict)
    errorOccurred = Signal(str)

    def __init__(
        self,
        client: LLMClient,
        messages: List[Dict[str, Any]],
        stream_kwargs: Optional[Dict[str, Any]] = None,
        cancel_event: Optional[threading.Event] = None,
        parent: Optional[QWidget] = None,
    ):
        super().__init__(parent)
        self._client = client
        self._messages = list(messages)
        self._stream_kwargs = dict(stream_kwargs or {})
        self._cancel_event = cancel_event or threading.Event()
        self._accumulated: str = ""

    @property
    def cancel_event(self) -> threading.Event:
        return self._cancel_event

    def cancel(self) -> None:
        """Signal the streaming loop to stop cleanly."""
        self._cancel_event.set()

    def is_cancelled(self) -> bool:
        return self._cancel_event.is_set()

    def run(self) -> None:
        kwargs = dict(self._stream_kwargs)
        if isinstance(self._client, (AgyClient, CliClient)):
            kwargs["cancel_event"] = self._cancel_event

        stream_meta: Dict[str, Any] = {}
        try:
            sig = inspect.signature(self._client.send_message_stream)
            param_names = set(sig.parameters.keys())
        except Exception:
            param_names = set()

        if "cancel_event" in param_names:
            kwargs["cancel_event"] = self._cancel_event

        if "on_reasoning_chunk" in param_names:
            kwargs["on_reasoning_chunk"] = (
                lambda r: None if self._cancel_event.is_set() else self.reasoningReceived.emit(str(r))
            )
        if "stream_meta" in param_names:
            kwargs["stream_meta"] = stream_meta

        gen = None
        full_text = ""
        try:
            gen = self._client.send_message_stream(self._messages, **kwargs)
            for chunk in gen:
                if self._cancel_event.is_set():
                    break
                if not chunk:
                    continue
                full_text += chunk
                self._accumulated = full_text
                self.chunkReceived.emit(chunk)
            if not self._cancel_event.is_set():
                self.finishedText.emit(full_text)
                self.finishedMeta.emit(full_text, dict(stream_meta))
        except Exception as exc:
            if not self._cancel_event.is_set():
                self.errorOccurred.emit(str(exc))
        finally:
            if gen is not None:
                close_fn = getattr(gen, "close", None)
                if callable(close_fn):
                    try:
                        close_fn()
                    except Exception:
                        pass


@dataclass
class _BranchJob:
    """In-flight streaming generation job bound to a specific document and branch."""

    key: Tuple[Optional[str], str]
    doc_key: Optional[str]
    branch_id: str
    worker: AIStreamWorker
    cancel_event: threading.Event
    stream_msg: ChatMessage
    stream_text: str = ""
    reasoning_text: str = ""
    first_chunk_reported: bool = False
    client: Optional[LLMClient] = None


# =============================================================================
# AI Settings Dialog
# =============================================================================


class AISettingsQtDialog(QDialog):
    """Tabbed PySide6 dialog for configuring AI providers, models, and parameters."""

    settingsSaved = Signal()

    def __init__(
        self,
        parent: Optional[QWidget] = None,
        settings: Optional[AISettings] = None,
        initial_tab: int = 0,
    ):
        super().__init__(parent)
        self.settings = settings if settings is not None else get_ai_settings()
        self._harnesses: List[Dict[str, str]] = []
        self._active_harness: str = ""
        self._context_actions: List[Dict[str, Any]] = []
        self._ctx_syncing: bool = False
        self.setWindowTitle("AI Assistant Settings")
        self.setMinimumSize(620, 540)
        self.resize(660, 580)

        self._setup_ui()
        self._load_from_settings()
        if 0 <= int(initial_tab) < self.tabs.count():
            self.tabs.setCurrentIndex(int(initial_tab))

    def _setup_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(12, 12, 12, 12)
        root.setSpacing(10)

        self.tabs = QTabWidget(self)
        root.addWidget(self.tabs, 1)

        # ---- Tab 1: Provider & Model ------------------------------------
        prov_tab = QWidget(self.tabs)
        prov_layout = QVBoxLayout(prov_tab)
        prov_layout.setSpacing(10)

        form = QFormLayout()
        form.setFieldGrowthPolicy(QFormLayout.FieldGrowthPolicy.ExpandingFieldsGrow)
        prov_layout.addLayout(form)

        self.provider_combo = QComboBox(prov_tab)
        for key, label in _PROVIDER_LABELS:
            self.provider_combo.addItem(label, userData=key)
        self.provider_combo.currentIndexChanged.connect(self._on_provider_changed)
        form.addRow("Provider:", self.provider_combo)

        model_row = QHBoxLayout()
        self.model_combo = QComboBox(prov_tab)
        self.model_combo.setEditable(True)
        self.model_combo.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
        self.refresh_models_btn = QPushButton("Refresh", prov_tab)
        self.refresh_models_btn.clicked.connect(self._refresh_models)
        model_row.addWidget(self.model_combo, 1)
        model_row.addWidget(self.refresh_models_btn)
        form.addRow("Model:", model_row)

        # Stacked credential widgets by provider
        self.cred_stack = QStackedWidget(prov_tab)
        prov_layout.addWidget(self.cred_stack)

        # 0: agy
        agy_w = QWidget()
        agy_form = QFormLayout(agy_w)
        agy_form.setContentsMargins(0, 0, 0, 0)
        agy_path_row = QHBoxLayout()
        self.agy_path_edit = QLineEdit()
        self.agy_path_edit.setPlaceholderText("Auto-detect agy CLI or specify path")
        agy_browse_btn = QPushButton("Browse…")
        agy_browse_btn.clicked.connect(self._browse_agy_path)
        agy_detect_btn = QPushButton("Auto-Detect")
        agy_detect_btn.clicked.connect(self._auto_detect_agy)
        agy_path_row.addWidget(self.agy_path_edit, 1)
        agy_path_row.addWidget(agy_browse_btn)
        agy_path_row.addWidget(agy_detect_btn)
        agy_form.addRow("AGY CLI Path:", agy_path_row)
        agy_effort_row = QHBoxLayout()
        self.agy_effort_combo = QComboBox()
        self.agy_effort_combo.addItems(AISettings.AGY_EFFORTS)
        agy_signin_btn = QPushButton("Sign In…")
        agy_signin_btn.setToolTip("Launch AGY CLI sign-in in a terminal window")
        agy_signin_btn.clicked.connect(self._sign_in_agy)
        agy_effort_row.addWidget(self.agy_effort_combo, 1)
        agy_effort_row.addWidget(agy_signin_btn)
        agy_form.addRow("Reasoning Effort:", agy_effort_row)
        self.cred_stack.addWidget(agy_w)

        # 1: anthropic
        anth_w = QWidget()
        anth_form = QFormLayout(anth_w)
        anth_form.setContentsMargins(0, 0, 0, 0)
        self.anthropic_key_edit, anth_row = self._make_secret_row("sk-ant-...")
        anth_form.addRow("Anthropic API Key:", anth_row)
        self.anthropic_env_hint = QLabel("")
        self.anthropic_env_hint.setObjectName("MutedHint")
        self.anthropic_env_hint.setWordWrap(True)
        anth_form.addRow("", self.anthropic_env_hint)
        self.cred_stack.addWidget(anth_w)

        # 2: gemini
        gem_w = QWidget()
        gem_form = QFormLayout(gem_w)
        gem_form.setContentsMargins(0, 0, 0, 0)
        self.gemini_key_edit, gem_row = self._make_secret_row("AIza...")
        gem_form.addRow("Gemini API Key:", gem_row)
        self.gemini_env_hint = QLabel("")
        self.gemini_env_hint.setObjectName("MutedHint")
        self.gemini_env_hint.setWordWrap(True)
        gem_form.addRow("", self.gemini_env_hint)
        self.cred_stack.addWidget(gem_w)

        # 3: deepseek
        ds_w = QWidget()
        ds_form = QFormLayout(ds_w)
        ds_form.setContentsMargins(0, 0, 0, 0)
        self.deepseek_key_edit, ds_row = self._make_secret_row("sk-...")
        ds_form.addRow("DeepSeek API Key:", ds_row)
        self.deepseek_env_hint = QLabel("")
        self.deepseek_env_hint.setObjectName("MutedHint")
        self.deepseek_env_hint.setWordWrap(True)
        ds_form.addRow("", self.deepseek_env_hint)
        self.cred_stack.addWidget(ds_w)

        # 4: ollama
        ol_w = QWidget()
        ol_form = QFormLayout(ol_w)
        ol_form.setContentsMargins(0, 0, 0, 0)
        ol_row = QHBoxLayout()
        self.ollama_url_edit = QLineEdit()
        self.ollama_url_edit.setPlaceholderText("http://localhost:11434")
        ol_detect_btn = QPushButton("Detect Local Server")
        ol_detect_btn.clicked.connect(self._detect_ollama_server)
        ol_row.addWidget(self.ollama_url_edit, 1)
        ol_row.addWidget(ol_detect_btn)
        ol_form.addRow("Ollama URL:", ol_row)
        self.ollama_env_hint = QLabel("")
        self.ollama_env_hint.setObjectName("MutedHint")
        self.ollama_env_hint.setWordWrap(True)
        ol_form.addRow("", self.ollama_env_hint)
        self.cred_stack.addWidget(ol_w)

        # 5: cli
        cli_w = QWidget()
        cli_form = QFormLayout(cli_w)
        cli_form.setContentsMargins(0, 0, 0, 0)
        self.cli_preset_combo = QComboBox()
        self.cli_preset_combo.addItem("Custom...", userData=None)
        for preset in CLI_PROVIDER_PRESETS:
            self.cli_preset_combo.addItem(str(preset["name"]), userData=preset)
        self.cli_preset_combo.currentIndexChanged.connect(self._on_cli_preset_selected)
        cli_form.addRow("Preset:", self.cli_preset_combo)

        cli_cmd_row = QHBoxLayout()
        self.cli_cmd_edit = QLineEdit()
        self.cli_cmd_edit.setPlaceholderText("e.g. claude -p {prompt_stdin}, or gh copilot chat")
        cli_browse_btn = QPushButton("Browse…")
        cli_browse_btn.clicked.connect(self._browse_cli_path)
        self.cli_scan_btn = QPushButton("Scan Installed CLIs")
        self.cli_scan_btn.clicked.connect(self._scan_installed_clis)
        cli_cmd_row.addWidget(self.cli_cmd_edit, 1)
        cli_cmd_row.addWidget(cli_browse_btn)
        cli_cmd_row.addWidget(self.cli_scan_btn)
        cli_form.addRow("CLI Command:", cli_cmd_row)

        self.cli_mode_combo = QComboBox()
        self.cli_mode_combo.addItem("Auto (detect placeholders)", userData="auto")
        self.cli_mode_combo.addItem("One-shot (Recommended)", userData="oneshot")
        self.cli_mode_combo.addItem("Interactive Terminal", userData="interactive")
        cli_form.addRow("Execution Mode:", self.cli_mode_combo)

        cli_help = QLabel(
            "Tips: Use plain command names (resolved automatically from PATH, npm, Homebrew, or ~/.local/bin). "
            "Use {prompt_stdin}, {prompt}, or {model} placeholders for non-interactive one-shot mode, "
            "or choose Interactive Terminal for persistent TUI sessions. "
            "Shell operators (& | ; < > ` $) are blocked for security. "
            "Click Test Connection to verify the executable and mode."
        )
        cli_help.setObjectName("MutedHint")
        cli_help.setWordWrap(True)
        cli_help.setStyleSheet("padding: 6px 8px; border: 1px solid palette(mid); border-radius: 4px;")
        cli_form.addRow("", cli_help)
        self.cred_stack.addWidget(cli_w)

        # 6: openai
        oa_w = QWidget()
        oa_form = QFormLayout(oa_w)
        oa_form.setContentsMargins(0, 0, 0, 0)
        self.openai_key_edit, row = self._make_secret_row("Or set OPENAI_API_KEY")
        oa_form.addRow("OpenAI API key:", row)
        self.openai_env_hint = QLabel("")
        self.openai_env_hint.setObjectName("MutedHint")
        self.openai_env_hint.setWordWrap(True)
        oa_form.addRow("", self.openai_env_hint)
        oa_form.addRow(QLabel("API billing applies. Output is capped at 16,384 tokens."))
        self.cred_stack.addWidget(oa_w)

        # 7: codex
        codex_w = QWidget()
        codex_form = QFormLayout(codex_w)
        codex_form.setContentsMargins(0, 0, 0, 0)
        codex_path_row = QHBoxLayout()
        self.codex_path_edit = QLineEdit()
        self.codex_path_edit.setPlaceholderText("Auto-detect from PATH / npm / Homebrew")
        codex_browse_btn = QPushButton("Browse…")
        codex_browse_btn.clicked.connect(self._browse_codex_path)
        codex_detect_btn = QPushButton("Auto-Detect")
        codex_detect_btn.clicked.connect(self._auto_detect_codex)
        codex_path_row.addWidget(self.codex_path_edit, 1)
        codex_path_row.addWidget(codex_browse_btn)
        codex_path_row.addWidget(codex_detect_btn)
        codex_form.addRow("Codex CLI Path:", codex_path_row)
        codex_help = QLabel(
            "Uses the signed-in Codex CLI. Run codex login first. "
            "Each request runs in a temporary folder in read-only mode. "
            "Included content goes to Codex. The final answer appears when ready."
        )
        codex_help.setWordWrap(True)
        codex_help.setObjectName("MutedHint")
        codex_form.addRow("", codex_help)
        self.cred_stack.addWidget(codex_w)

        self._provider_stack_index = {
            "openai": 6,
            "codex": 7,
            "agy": 0,
            "antigravity": 0,
            "anthropic": 1,
            "gemini": 2,
            "deepseek": 3,
            "ollama": 4,
            "cli": 5,
        }

        test_row = QHBoxLayout()
        self.test_conn_btn = QPushButton("Test Connection", prov_tab)
        self.test_conn_btn.clicked.connect(self._test_connection)
        self.conn_status_lbl = QLabel("", prov_tab)
        self.conn_status_lbl.setWordWrap(True)
        test_row.addWidget(self.test_conn_btn)
        test_row.addWidget(self.conn_status_lbl, 1)
        prov_layout.addLayout(test_row)
        prov_layout.addStretch(1)

        self.tabs.addTab(prov_tab, "Provider && Model")

        # ---- Tab 2: Generation & System Prompt --------------------------
        gen_tab = QWidget(self.tabs)
        gen_layout = QVBoxLayout(gen_tab)
        gen_layout.setSpacing(10)

        gen_form = QFormLayout()
        gen_layout.addLayout(gen_form)

        self.temp_spin = QDoubleSpinBox(gen_tab)
        self.temp_spin.setRange(0.0, 2.0)
        self.temp_spin.setSingleStep(0.1)
        self.temp_spin.setDecimals(2)
        gen_form.addRow("Temperature:", self.temp_spin)

        self.max_tokens_spin = QSpinBox(gen_tab)
        self.max_tokens_spin.setRange(256, 2000000)
        self.max_tokens_spin.setSingleStep(1024)
        gen_form.addRow("Max Tokens:", self.max_tokens_spin)

        self.top_p_spin = QDoubleSpinBox(gen_tab)
        self.top_p_spin.setRange(0.0, 1.0)
        self.top_p_spin.setSingleStep(0.05)
        self.top_p_spin.setDecimals(2)
        gen_form.addRow("Top P:", self.top_p_spin)

        self.top_k_spin = QSpinBox(gen_tab)
        self.top_k_spin.setRange(0, 500)
        gen_form.addRow("Top K (0 = default):", self.top_k_spin)

        self.history_limit_spin = QSpinBox(gen_tab)
        self.history_limit_spin.setRange(0, 200)
        self.history_limit_spin.setToolTip("Number of trailing messages included as context (0 = All)")
        gen_form.addRow("History Limit (0 = All):", self.history_limit_spin)

        harness_row = QHBoxLayout()
        harness_row.setSpacing(4)
        self.harness_combo = QComboBox(gen_tab)
        self.harness_combo.currentTextChanged.connect(self._on_harness_changed)
        harness_row.addWidget(self.harness_combo, 1)

        self.new_harness_btn = QPushButton("+ New", gen_tab)
        self.new_harness_btn.setToolTip("Create a new assistant preset")
        self.new_harness_btn.clicked.connect(self._new_harness)
        harness_row.addWidget(self.new_harness_btn)

        self.rename_harness_btn = QPushButton("Rename", gen_tab)
        self.rename_harness_btn.setToolTip("Rename the selected assistant preset")
        self.rename_harness_btn.clicked.connect(self._rename_harness)
        harness_row.addWidget(self.rename_harness_btn)

        self.delete_harness_btn = QPushButton("Delete", gen_tab)
        self.delete_harness_btn.setToolTip("Delete the selected assistant preset")
        self.delete_harness_btn.clicked.connect(self._delete_harness)
        harness_row.addWidget(self.delete_harness_btn)

        gen_form.addRow("Instruction Preset:", harness_row)

        gen_layout.addWidget(QLabel("System Prompt:", gen_tab))
        self.system_prompt_edit = QPlainTextEdit(gen_tab)
        self.system_prompt_edit.setMinimumHeight(140)
        gen_layout.addWidget(self.system_prompt_edit, 1)

        self.tabs.addTab(gen_tab, "Generation && Prompt")

        # ---- Tab 3: Context Actions -------------------------------------
        ctx_tab = QWidget(self.tabs)
        ctx_layout = QHBoxLayout(ctx_tab)
        ctx_layout.setSpacing(10)

        ctx_left = QVBoxLayout()
        ctx_left.setSpacing(6)
        ctx_left.addWidget(QLabel("Actions:", ctx_tab))
        self.ctx_list = QListWidget(ctx_tab)
        self.ctx_list.currentRowChanged.connect(self._on_ctx_selection_changed)
        ctx_left.addWidget(self.ctx_list, 1)

        ctx_list_btns1 = QHBoxLayout()
        ctx_list_btns1.setSpacing(4)
        self.ctx_add_btn = QPushButton("+ Add Action", ctx_tab)
        self.ctx_add_btn.clicked.connect(self._add_ctx_action)
        ctx_list_btns1.addWidget(self.ctx_add_btn)
        self.ctx_remove_btn = QPushButton("Remove Action", ctx_tab)
        self.ctx_remove_btn.clicked.connect(self._remove_ctx_action)
        ctx_list_btns1.addWidget(self.ctx_remove_btn)
        ctx_left.addLayout(ctx_list_btns1)

        ctx_list_btns2 = QHBoxLayout()
        ctx_list_btns2.setSpacing(4)
        self.ctx_up_btn = QPushButton("Move Up", ctx_tab)
        self.ctx_up_btn.clicked.connect(lambda: self._move_ctx_action(-1))
        ctx_list_btns2.addWidget(self.ctx_up_btn)
        self.ctx_down_btn = QPushButton("Move Down", ctx_tab)
        self.ctx_down_btn.clicked.connect(lambda: self._move_ctx_action(1))
        ctx_list_btns2.addWidget(self.ctx_down_btn)
        ctx_left.addLayout(ctx_list_btns2)

        self.ctx_reset_btn = QPushButton("Reset Defaults", ctx_tab)
        self.ctx_reset_btn.clicked.connect(self._reset_ctx_actions)
        ctx_left.addWidget(self.ctx_reset_btn)

        ctx_layout.addLayout(ctx_left, 2)

        ctx_right = QVBoxLayout()
        ctx_right.setSpacing(8)
        ctx_form = QFormLayout()
        ctx_form.setFieldGrowthPolicy(QFormLayout.FieldGrowthPolicy.ExpandingFieldsGrow)

        self.ctx_enabled_cb = QCheckBox("Enabled", ctx_tab)
        self.ctx_enabled_cb.toggled.connect(self._on_ctx_editor_changed)
        ctx_form.addRow("", self.ctx_enabled_cb)

        self.ctx_name_edit = QLineEdit(ctx_tab)
        self.ctx_name_edit.textChanged.connect(self._on_ctx_editor_changed)
        ctx_form.addRow("Name:", self.ctx_name_edit)

        ctx_right.addLayout(ctx_form)

        ctx_right.addWidget(QLabel("Prompt Template:", ctx_tab))
        self.ctx_prompt_edit = QPlainTextEdit(ctx_tab)
        self.ctx_prompt_edit.textChanged.connect(self._on_ctx_editor_changed)
        ctx_right.addWidget(self.ctx_prompt_edit, 1)

        ctx_hint = QLabel("Use {selection} (or {text}) where selected text should be inserted.", ctx_tab)
        ctx_hint.setWordWrap(True)
        ctx_hint.setObjectName("MutedHint")
        ctx_right.addWidget(ctx_hint)

        ctx_layout.addLayout(ctx_right, 3)

        self.tabs.addTab(ctx_tab, "Context Actions")

        # ---- Footer Buttons ---------------------------------------------
        btn_box = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Save | QDialogButtonBox.StandardButton.Cancel,
            parent=self,
        )
        btn_box.accepted.connect(self._save_and_accept)
        btn_box.rejected.connect(self.reject)
        root.addWidget(btn_box)

    @staticmethod
    def _make_secret_row(placeholder: str) -> Tuple[QLineEdit, QWidget]:
        container = QWidget()
        layout = QHBoxLayout(container)
        layout.setContentsMargins(0, 0, 0, 0)
        edit = QLineEdit(container)
        edit.setEchoMode(QLineEdit.EchoMode.Password)
        edit.setPlaceholderText(placeholder)
        toggle = QToolButton(container)
        toggle.setText("Show")
        toggle.setCheckable(True)

        def _toggle(checked: bool) -> None:
            edit.setEchoMode(QLineEdit.EchoMode.Normal if checked else QLineEdit.EchoMode.Password)
            toggle.setText("Hide" if checked else "Show")

        toggle.toggled.connect(_toggle)
        layout.addWidget(edit, 1)
        layout.addWidget(toggle)
        return edit, container

    def _current_provider(self) -> str:
        data = self.provider_combo.currentData()
        return str(data or "agy")

    def _load_from_settings(self) -> None:
        s = self.settings
        prov = s.provider
        if prov == "antigravity":
            prov = "agy"
        idx = self.provider_combo.findData(prov)
        self.provider_combo.setCurrentIndex(idx if idx >= 0 else 0)

        self.anthropic_key_edit.setText(s.api_key or "")
        self.gemini_key_edit.setText(s.gemini_api_key or "")
        self.deepseek_key_edit.setText(s.deepseek_api_key or "")
        self.openai_key_edit.setText(s.get("openai_api_key", ""))
        self.ollama_url_edit.setText(s.ollama_url or "http://localhost:11434")
        self.agy_path_edit.setText(s.agy_path or "")
        self.codex_path_edit.setText(s.codex_cli_path or "")
        effort_idx = self.agy_effort_combo.findText(s.agy_effort or "low")
        self.agy_effort_combo.setCurrentIndex(effort_idx if effort_idx >= 0 else 0)
        self.cli_cmd_edit.setText(s.cli_command or "")
        mode_idx = self.cli_mode_combo.findData(s.cli_mode or "auto")
        self.cli_mode_combo.setCurrentIndex(mode_idx if mode_idx >= 0 else 0)

        self.cli_preset_combo.blockSignals(True)
        matched_preset = 0
        cur_cmd = (s.cli_command or "").strip()
        for i in range(1, self.cli_preset_combo.count()):
            pdata = self.cli_preset_combo.itemData(i)
            if isinstance(pdata, dict) and pdata.get("command") == cur_cmd:
                matched_preset = i
                break
        self.cli_preset_combo.setCurrentIndex(matched_preset)
        self.cli_preset_combo.blockSignals(False)

        self._update_env_hints()
        self._on_provider_changed()

        active_model = s.agy_model if prov == "agy" else s.model
        if active_model and prov != "cli":
            self.model_combo.setCurrentText(active_model)

        self.temp_spin.setValue(float(s.temperature))
        self.max_tokens_spin.setValue(int(s.max_tokens))
        self.top_p_spin.setValue(float(s.top_p))
        self.top_k_spin.setValue(int(s.top_k))
        self.history_limit_spin.setValue(int(s.history_limit))

        self._harnesses = [dict(h) for h in s.prompt_harnesses]
        self._active_harness = s.active_harness
        self._refresh_harness_combo()

        self.system_prompt_edit.setPlainText(s.system_prompt or "")
        self._load_context_actions(s.context_menu_actions)

    def _on_provider_changed(self) -> None:
        prov = self._current_provider()
        stack_idx = self._provider_stack_index.get(prov, 0)
        self.cred_stack.setCurrentIndex(stack_idx)

        self.model_combo.clear()
        if prov == "cli":
            self.model_combo.setEnabled(False)
            self.model_combo.setCurrentText("(managed by CLI)")
            self.refresh_models_btn.setEnabled(False)
        else:
            self.model_combo.setEnabled(True)
            self.refresh_models_btn.setEnabled(True)
            models = _provider_models(self.settings, prov)
            self.model_combo.addItems(models)
            preferred = self.settings.agy_model if prov == "agy" else self.settings.model
            if preferred and preferred in models:
                self.model_combo.setCurrentText(preferred)
            elif models:
                self.model_combo.setCurrentIndex(0)

    def _refresh_harness_combo(self) -> None:
        self.harness_combo.blockSignals(True)
        self.harness_combo.clear()
        names = [h["name"] for h in self._harnesses]
        self.harness_combo.addItems(names)
        h_idx = self.harness_combo.findText(self._active_harness)
        if h_idx >= 0:
            self.harness_combo.setCurrentIndex(h_idx)
        elif names:
            self.harness_combo.setCurrentIndex(0)
            self._active_harness = names[0]
        self.harness_combo.blockSignals(False)

    def _sync_current_harness_prompt(self) -> None:
        if not self._active_harness:
            return
        prompt_text = self.system_prompt_edit.toPlainText()
        for h in self._harnesses:
            if h["name"] == self._active_harness:
                h["prompt"] = prompt_text
                break

    def _on_harness_changed(self, name: str) -> None:
        clean = (name or "").strip()
        if not clean:
            return
        if clean != self._active_harness:
            self._sync_current_harness_prompt()
        self._active_harness = clean
        for h in self._harnesses:
            if h["name"] == clean:
                self.system_prompt_edit.setPlainText(h.get("prompt", ""))
                return
        prompt = self.settings.get_harness_prompt(clean)
        if prompt is not None:
            self.system_prompt_edit.setPlainText(prompt)

    def _new_harness(self) -> None:
        self._sync_current_harness_prompt()
        new_name, ok = QInputDialog.getText(
            self,
            "New Assistant Preset",
            "Enter a name for the new assistant preset:",
        )
        if not ok:
            return
        new_name = new_name.strip()
        if not new_name:
            return
        if any(h["name"] == new_name for h in self._harnesses):
            QMessageBox.warning(
                self,
                "Duplicate Preset",
                f"An assistant preset named '{new_name}' already exists.",
            )
            return
        self._harnesses.append({
            "name": new_name,
            "prompt": self.system_prompt_edit.toPlainText().strip(),
        })
        self._active_harness = new_name
        self._refresh_harness_combo()

    def _rename_harness(self) -> None:
        old_name = self.harness_combo.currentText().strip()
        if not old_name:
            return
        new_name, ok = QInputDialog.getText(
            self,
            "Rename Assistant Preset",
            f"Rename '{old_name}' to:",
            QLineEdit.EchoMode.Normal,
            old_name,
        )
        if not ok:
            return
        new_name = new_name.strip()
        if not new_name or new_name == old_name:
            return
        if any(h["name"] == new_name for h in self._harnesses):
            QMessageBox.warning(
                self,
                "Duplicate Preset",
                f"An assistant preset named '{new_name}' already exists.",
            )
            return
        for h in self._harnesses:
            if h["name"] == old_name:
                h["name"] = new_name
                break
        self._active_harness = new_name
        self._refresh_harness_combo()

    def _delete_harness(self) -> None:
        target = self.harness_combo.currentText().strip()
        if not target:
            return
        if target == "Default Assistant":
            QMessageBox.warning(
                self,
                "Delete Preset",
                "'Default Assistant' cannot be deleted.",
            )
            return
        if len(self._harnesses) <= 1:
            QMessageBox.warning(
                self,
                "Delete Preset",
                "At least one instruction preset must remain.",
            )
            return
        self._harnesses = [h for h in self._harnesses if h["name"] != target]
        self._active_harness = self._harnesses[0]["name"]
        self._refresh_harness_combo()
        self.system_prompt_edit.setPlainText(self._harnesses[0].get("prompt", ""))

    # ---- Context Actions Tab Helpers -----------------------------------

    @staticmethod
    def _format_ctx_label(action: Dict[str, Any]) -> str:
        name = str(action.get("name", "")).strip() or "(Unnamed)"
        if not action.get("enabled", True):
            return f"{name} (disabled)"
        return name

    def _load_context_actions(self, actions: List[Dict[str, Any]]) -> None:
        self._context_actions = [
            {
                "name": str(a.get("name", "")),
                "prompt": str(a.get("prompt", "")),
                "enabled": bool(a.get("enabled", True)),
            }
            for a in (actions or [])
            if isinstance(a, dict)
        ]
        self._refresh_ctx_list(select_row=0 if self._context_actions else -1)

    def _refresh_ctx_list(self, select_row: int = -1) -> None:
        self._ctx_syncing = True
        self.ctx_list.clear()
        for act in self._context_actions:
            self.ctx_list.addItem(QListWidgetItem(self._format_ctx_label(act)))
        if 0 <= select_row < len(self._context_actions):
            self.ctx_list.setCurrentRow(select_row)
        self._ctx_syncing = False
        self._on_ctx_selection_changed(self.ctx_list.currentRow())

    def _on_ctx_selection_changed(self, row: int) -> None:
        self._ctx_syncing = True
        valid = 0 <= row < len(self._context_actions)
        self.ctx_enabled_cb.setEnabled(valid)
        self.ctx_name_edit.setEnabled(valid)
        self.ctx_prompt_edit.setEnabled(valid)
        if valid:
            act = self._context_actions[row]
            self.ctx_enabled_cb.setChecked(bool(act.get("enabled", True)))
            self.ctx_name_edit.setText(str(act.get("name", "")))
            self.ctx_prompt_edit.setPlainText(str(act.get("prompt", "")))
        else:
            self.ctx_enabled_cb.setChecked(False)
            self.ctx_name_edit.clear()
            self.ctx_prompt_edit.clear()
        self._ctx_syncing = False

    def _on_ctx_editor_changed(self) -> None:
        if self._ctx_syncing:
            return
        row = self.ctx_list.currentRow()
        if not (0 <= row < len(self._context_actions)):
            return
        act = self._context_actions[row]
        act["enabled"] = self.ctx_enabled_cb.isChecked()
        act["name"] = self.ctx_name_edit.text()
        act["prompt"] = self.ctx_prompt_edit.toPlainText()
        item = self.ctx_list.item(row)
        if item is not None:
            item.setText(self._format_ctx_label(act))

    def _add_ctx_action(self) -> None:
        self._context_actions.append({
            "name": "New Action",
            "prompt": "Instruction for AI:\n\n{selection}",
            "enabled": True,
        })
        self._refresh_ctx_list(select_row=len(self._context_actions) - 1)
        self.ctx_name_edit.setFocus()
        self.ctx_name_edit.selectAll()

    def _remove_ctx_action(self) -> None:
        row = self.ctx_list.currentRow()
        if not (0 <= row < len(self._context_actions)):
            return
        self._context_actions.pop(row)
        next_row = min(row, len(self._context_actions) - 1) if self._context_actions else -1
        self._refresh_ctx_list(select_row=next_row)

    def _move_ctx_action(self, delta: int) -> None:
        row = self.ctx_list.currentRow()
        target = row + delta
        if not (0 <= row < len(self._context_actions)) or not (0 <= target < len(self._context_actions)):
            return
        self._context_actions[row], self._context_actions[target] = (
            self._context_actions[target],
            self._context_actions[row],
        )
        self._refresh_ctx_list(select_row=target)

    def _reset_ctx_actions(self) -> None:
        defaults = AISettings.DEFAULT_SETTINGS.get("context_menu_actions", [])
        self._load_context_actions([dict(a) for a in defaults])

    def _update_env_hints(self) -> None:
        hints = [
            (
                self.anthropic_env_hint,
                ["ANTHROPIC_API_KEY"],
                "Environment variable ANTHROPIC_API_KEY detected (used if field is blank).",
            ),
            (
                self.gemini_env_hint,
                ["GEMINI_API_KEY", "GOOGLE_API_KEY"],
                "Environment variable {var} detected (used if field is blank).",
            ),
            (
                self.deepseek_env_hint,
                ["DEEPSEEK_API_KEY"],
                "Environment variable DEEPSEEK_API_KEY detected (used if field is blank).",
            ),
            (
                self.openai_env_hint,
                ["OPENAI_API_KEY"],
                "Environment variable OPENAI_API_KEY detected (used if field is blank).",
            ),
            (
                self.ollama_env_hint,
                ["OLLAMA_HOST"],
                "Environment variable OLLAMA_HOST detected: {val}",
            ),
        ]
        for lbl, env_names, tmpl in hints:
            found_var = ""
            found_val = ""
            for ev in env_names:
                v = os.getenv(ev, "").strip()
                if v:
                    found_var = ev
                    found_val = v
                    break
            if found_var:
                lbl.setText(tmpl.format(var=found_var, val=found_val))
                lbl.setVisible(True)
            else:
                lbl.setText("")
                lbl.setVisible(False)

    def _browse_agy_path(self) -> None:
        path, _ = QFileDialog.getOpenFileName(self, "Select AGY CLI Executable")
        if path:
            self.agy_path_edit.setText(path)

    def _auto_detect_agy(self) -> None:
        found = find_antigravity_cli_command(refresh=True)
        if found:
            self.agy_path_edit.setText(found)
            self.conn_status_lbl.setText(f"Detected AGY CLI: {found}")
        else:
            self.conn_status_lbl.setText("AGY CLI was not found on PATH or standard directories.")

    def _sign_in_agy(self) -> None:
        ok, msg = launch_cli_auth_window()
        self.conn_status_lbl.setText(("OK: " if ok else "Failed: ") + str(msg))

    def _browse_codex_path(self) -> None:
        path, _ = QFileDialog.getOpenFileName(self, "Select Codex CLI Executable")
        if path:
            self.codex_path_edit.setText(path)

    def _auto_detect_codex(self) -> None:
        found = find_codex_cli_command(self.codex_path_edit.text().strip())
        if found:
            self.codex_path_edit.setText(found)
            self.conn_status_lbl.setText(f"Detected Codex CLI: {found}")
        else:
            self.conn_status_lbl.setText("Codex CLI was not found on PATH or standard directories.")

    def _detect_ollama_server(self) -> None:
        raw_url = self.ollama_url_edit.text().strip()
        ok, models, msg = probe_ollama_server(raw_url)
        normalized = _normalize_ollama_url(raw_url)
        if not raw_url or ok:
            self.ollama_url_edit.setText(normalized)
        if ok and models:
            self.settings.set("cached_ollama_models", models)
            if self._current_provider() == "ollama":
                cur = self.model_combo.currentText().strip()
                self.model_combo.clear()
                self.model_combo.addItems(models)
                if cur in models:
                    self.model_combo.setCurrentText(cur)
        self.conn_status_lbl.setText(("OK: " if ok else "Failed: ") + msg)

    def _on_cli_preset_selected(self, index: int) -> None:
        pdata = self.cli_preset_combo.itemData(index)
        if not isinstance(pdata, dict):
            return
        self.cli_cmd_edit.setText(str(pdata.get("command", "")))
        mode = str(pdata.get("mode", "auto"))
        mode_idx = self.cli_mode_combo.findData(mode)
        if mode_idx >= 0:
            self.cli_mode_combo.setCurrentIndex(mode_idx)

    def _browse_cli_path(self) -> None:
        path, _ = QFileDialog.getOpenFileName(self, "Select CLI Executable")
        if path:
            quoted = f'"{path}"' if " " in path else path
            self.cli_cmd_edit.setText(quoted)

    def _scan_installed_clis(self) -> None:
        info = discover_ai_providers(self.settings, probe_network=False)
        cli_tools = info.get("cli_tools", {}) or {}
        found_tools = [(name, meta) for name, meta in cli_tools.items() if meta.get("available")]
        if found_tools:
            names_str = ", ".join(name for name, _ in found_tools)
            self.conn_status_lbl.setText(f"Found {len(found_tools)} CLI tool(s): {names_str}")
        else:
            self.conn_status_lbl.setText("No common AI CLI tools detected on PATH or standard dirs.")

        preset_by_bin: Dict[str, Dict[str, Any]] = {}
        for preset in CLI_PROVIDER_PRESETS:
            for b in preset.get("bins", []):
                preset_by_bin.setdefault(b, preset)

        menu = QMenu(self)
        for name, meta in cli_tools.items():
            avail = bool(meta.get("available"))
            path = str(meta.get("path", "") or "")
            label = f"✓ {name}  ({path})" if avail else f"✗ {name}  (not found)"
            act = menu.addAction(label)
            act.setEnabled(avail)
            if avail:
                def _apply(_checked: bool = False, tool_name: str = name) -> None:
                    preset = preset_by_bin.get(tool_name)
                    if preset:
                        self.cli_cmd_edit.setText(str(preset["command"]))
                        m_idx = self.cli_mode_combo.findData(preset.get("mode", "auto"))
                        if m_idx >= 0:
                            self.cli_mode_combo.setCurrentIndex(m_idx)
                    else:
                        self.cli_cmd_edit.setText(tool_name)
                act.triggered.connect(_apply)
        menu.exec(self.cli_scan_btn.mapToGlobal(self.cli_scan_btn.rect().bottomLeft()))

    def _build_temp_client(self) -> Optional[LLMClient]:
        prov = self._current_provider()
        if prov == "agy":
            cmd = self.agy_path_edit.text().strip() or find_antigravity_cli_command()
            model = self.model_combo.currentText().strip() or AISettings.AGY_MODELS[0]
            effort = self.agy_effort_combo.currentText() or "low"
            return AgyClient(model=model, effort=effort, cli_command=cmd)
        if prov == "anthropic":
            return AnthropicClient(self.anthropic_key_edit.text().strip())
        if prov == "gemini":
            return GeminiClient(self.gemini_key_edit.text().strip())
        if prov == "openai":
            return ResponsesClient(self.openai_key_edit.text().strip())
        if prov == "codex":
            return CodexClient(cli_path=self.codex_path_edit.text().strip())
        if prov == "deepseek":
            return DeepSeekClient(self.deepseek_key_edit.text().strip())
        if prov == "ollama":
            return OllamaClient(self.ollama_url_edit.text().strip() or "http://localhost:11434")
        if prov == "cli":
            cmd = self.cli_cmd_edit.text().strip()
            mode = str(self.cli_mode_combo.currentData() or "auto")
            return CliClient(cmd, cli_mode=mode, timeout=self.settings.cli_timeout) if cmd else None
        return None

    def _refresh_models(self) -> None:
        prov = self._current_provider()
        if prov == "cli":
            return
        try:
            if prov == "agy":
                models = list_antigravity_models(self.agy_path_edit.text().strip(), raise_on_error=True)
            else:
                client = self._build_temp_client()
                if client is None:
                    return
                models = client.get_available_models()
            if models:
                cur = self.model_combo.currentText().strip()
                self.model_combo.clear()
                self.model_combo.addItems(models)
                if cur in models:
                    self.model_combo.setCurrentText(cur)
                cache_key = f"cached_{prov}_models"
                self.settings.set(cache_key, models)
                self.conn_status_lbl.setText(f"Loaded {len(models)} model(s).")
            else:
                self.conn_status_lbl.setText("No models returned.")
        except Exception as exc:
            self.conn_status_lbl.setText(f"Refresh failed: {exc}")

    def _test_connection(self) -> None:
        client = self._build_temp_client()
        if client is None:
            self.conn_status_lbl.setText("Provider is not configured.")
            return
        try:
            ok, msg = client.test_connection()
            self.conn_status_lbl.setText(("OK: " if ok else "Failed: ") + str(msg))
        except Exception as exc:
            self.conn_status_lbl.setText(f"Error: {exc}")

    def _save_and_accept(self) -> None:
        s = self.settings
        prov = self._current_provider()
        s.provider = prov
        s.api_key = self.anthropic_key_edit.text().strip()
        s.gemini_api_key = self.gemini_key_edit.text().strip()
        s.deepseek_api_key = self.deepseek_key_edit.text().strip()
        s.set("openai_api_key", self.openai_key_edit.text().strip())
        s.ollama_url = self.ollama_url_edit.text().strip() or "http://localhost:11434"
        s.agy_path = self.agy_path_edit.text().strip()
        s.codex_cli_path = self.codex_path_edit.text().strip()
        s.agy_effort = self.agy_effort_combo.currentText() or "low"
        s.cli_command = self.cli_cmd_edit.text().strip()
        s.cli_mode = str(self.cli_mode_combo.currentData() or "auto")

        chosen_model = self.model_combo.currentText().strip()
        if prov == "agy":
            if chosen_model:
                s.agy_model = chosen_model
                s.model = chosen_model
        elif prov != "cli" and chosen_model:
            s.model = chosen_model

        s.temperature = float(self.temp_spin.value())
        s.max_tokens = int(self.max_tokens_spin.value())
        s.top_p = float(self.top_p_spin.value())
        s.top_k = int(self.top_k_spin.value())
        s.history_limit = int(self.history_limit_spin.value())

        prompt_text = self.system_prompt_edit.toPlainText().strip()
        active_h = self.harness_combo.currentText().strip()
        if active_h:
            for h in self._harnesses:
                if h["name"] == active_h:
                    h["prompt"] = prompt_text
                    break
            s.active_harness = active_h
        s.prompt_harnesses = [dict(h) for h in self._harnesses]
        s.system_prompt = prompt_text

        cleaned_actions: List[Dict[str, Any]] = []
        for act in self._context_actions:
            name = str(act.get("name", "")).strip()
            if not name:
                continue
            cleaned_actions.append({
                "name": name,
                "prompt": str(act.get("prompt", "")),
                "enabled": bool(act.get("enabled", True)),
            })
        s.context_menu_actions = cleaned_actions

        if not s.save():
            QMessageBox.critical(self, "Error", "Failed to save AI settings.")
            return
        self.settingsSaved.emit()
        self.accept()


# =============================================================================
# Fork Prompt Dialog
# =============================================================================


class _ForkPromptDialog(QDialog):
    """Modal dialog to optionally edit the prompt before non-destructively forking."""

    def __init__(
        self,
        initial_prompt: str,
        parent: Optional[QWidget] = None,
    ):
        super().__init__(parent)
        self.setWindowTitle("Fork & Regenerate Branch")
        self.setMinimumSize(460, 280)
        layout = QVBoxLayout(self)

        layout.addWidget(QLabel("Branch name (optional):"))
        self.name_edit = QLineEdit(self)
        self.name_edit.setPlaceholderText("e.g., Alternative phrasing")
        layout.addWidget(self.name_edit)

        layout.addWidget(QLabel("Prompt for the new branch:"))
        self.prompt_edit = QPlainTextEdit(self)
        self.prompt_edit.setPlainText(initial_prompt)
        layout.addWidget(self.prompt_edit, 1)

        btns = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            parent=self,
        )
        ok_btn = btns.button(QDialogButtonBox.StandardButton.Ok)
        if ok_btn is not None:
            ok_btn.setText("Fork && Regenerate")
        btns.accepted.connect(self.accept)
        btns.rejected.connect(self.reject)
        layout.addWidget(btns)

    def result_values(self) -> Tuple[str, Optional[str]]:
        return self.prompt_edit.toPlainText().strip(), (self.name_edit.text().strip() or None)


# =============================================================================
# Flow Layout & Viewport Width Helper
# =============================================================================


class _FlowLayout(QLayout):
    """Standard Qt flow layout wrapping child widgets onto new rows cleanly."""

    def __init__(
        self,
        parent: Optional[QWidget] = None,
        margin: int = 0,
        h_spacing: int = 4,
        v_spacing: int = 4,
    ):
        super().__init__(parent)
        self.setContentsMargins(margin, margin, margin, margin)
        self._h_spacing = int(h_spacing)
        self._v_spacing = int(v_spacing)
        self._item_list: List[Any] = []

    def __del__(self) -> None:
        while self._item_list:
            self.takeAt(0)

    def addItem(self, item) -> None:
        self._item_list.append(item)

    def count(self) -> int:
        return len(self._item_list)

    def itemAt(self, index: int):
        if 0 <= index < len(self._item_list):
            return self._item_list[index]
        return None

    def takeAt(self, index: int):
        if 0 <= index < len(self._item_list):
            return self._item_list.pop(index)
        return None

    def expandingDirections(self) -> Qt.Orientation:
        return Qt.Orientation(0)

    def hasHeightForWidth(self) -> bool:
        return True

    def heightForWidth(self, width: int) -> int:
        return self._do_layout(QRect(0, 0, width, 0), test_only=True)

    def setGeometry(self, rect: QRect) -> None:
        super().setGeometry(rect)
        self._do_layout(rect, test_only=False)

    def sizeHint(self) -> QSize:
        return self.minimumSize()

    def minimumSize(self) -> QSize:
        size = QSize()
        for item in self._item_list:
            w = item.widget()
            if w is not None and w.isHidden():
                continue
            size = size.expandedTo(item.minimumSize())
        m = self.contentsMargins()
        size += QSize(m.left() + m.right(), m.top() + m.bottom())
        return size

    def _do_layout(self, rect: QRect, test_only: bool) -> int:
        left, top, right, bottom = self.getContentsMargins()
        effective = rect.adjusted(+left, +top, -right, -bottom)
        x = effective.x()
        y = effective.y()
        line_height = 0

        for item in self._item_list:
            w = item.widget()
            if w is not None and w.isHidden():
                continue
            hint = item.sizeHint()
            next_x = x + hint.width() + self._h_spacing
            if next_x - self._h_spacing > effective.right() and line_height > 0:
                x = effective.x()
                y = y + line_height + self._v_spacing
                next_x = x + hint.width() + self._h_spacing
                line_height = 0
            if not test_only:
                item.setGeometry(QRect(QPoint(x, y), hint))
            x = next_x
            line_height = max(line_height, hint.height())

        return y + line_height - rect.y() + bottom


class _ViewportWidthFilter(QObject):
    """Keep the scroll-area feed width constrained to the viewport width."""

    def __init__(
        self,
        feed_widget: QWidget,
        viewport: QWidget,
        parent: Optional[QObject] = None,
    ):
        super().__init__(parent)
        self._feed = feed_widget
        self._vp = viewport

    def eventFilter(self, obj: QObject, event: QEvent) -> bool:
        if obj is self._vp and event.type() == QEvent.Type.Resize:
            self._feed.setMaximumWidth(max(120, self._vp.width() - 4))
        return super().eventFilter(obj, event)


# =============================================================================
# Message Card & Auto-Grow Input
# =============================================================================


_FENCE_OPEN_RE = re.compile(r"^[ ]{0,3}(`{3,}|~{3,})(.*)$")
_AUTOLINK_RE = re.compile(
    r"<(?:https?://[^\s<>]+|mailto:[^\s<>]+|[^\s<>@]+@[^\s<>@]+\.[^\s<>@]+)>"
)


def _escape_inline_markdown_html(segment: str) -> str:
    """Escape '<' outside inline backtick spans and valid autolinks."""
    if "<" not in segment:
        return segment
    runs_by_len: Dict[int, List[Tuple[int, int]]] = {}
    all_runs: Dict[int, Tuple[int, int]] = {}
    for m in re.finditer(r"`+", segment):
        span = (m.start(), m.end())
        ln = span[1] - span[0]
        runs_by_len.setdefault(ln, []).append(span)
        all_runs[span[0]] = span
    run_cursor: Dict[int, int] = {}

    out: List[str] = []
    i = 0
    n = len(segment)
    while i < n:
        ch = segment[i]
        if ch == "`":
            span = all_runs[i]
            ln = span[1] - span[0]
            group = runs_by_len[ln]
            idx = run_cursor.get(ln, 0)
            while idx < len(group) and group[idx][0] <= i:
                idx += 1
            run_cursor[ln] = idx
            if idx < len(group):
                close_end = group[idx][1]
                out.append(segment[i:close_end])
                i = close_end
                continue
            out.append(segment[i:span[1]])
            i = span[1]
            continue
        if ch == "<":
            auto = _AUTOLINK_RE.match(segment, i)
            if auto is not None:
                out.append(auto.group(0))
                i = auto.end()
                continue
            out.append("&lt;")
            i += 1
            continue
        next_bt = segment.find("`", i)
        next_lt = segment.find("<", i)
        if next_bt == -1 and next_lt == -1:
            out.append(segment[i:])
            break
        if next_bt == -1:
            nxt = next_lt
        elif next_lt == -1:
            nxt = next_bt
        else:
            nxt = next_bt if next_bt < next_lt else next_lt
        out.append(segment[i:nxt])
        i = nxt
    return "".join(out)


def _escape_unsafe_markdown_html(text: str) -> str:
    """Prevent Qt's md4c parser from swallowing text after raw HTML-like tags."""
    if not text or "<" not in text:
        return text
    lines = text.splitlines(keepends=True)
    parts: List[str] = []
    plain_buf: List[str] = []
    fence_char = ""
    fence_len = 0

    for line in lines:
        stripped = line.rstrip("\r\n")
        if fence_char:
            parts.append(line)
            if re.match(rf"^[ ]{{0,3}}{re.escape(fence_char)}{{{fence_len},}}[ \t]*$", stripped):
                fence_char = ""
                fence_len = 0
            continue
        m = _FENCE_OPEN_RE.match(stripped)
        if m:
            delim, info = m.group(1), m.group(2)
            if not (delim[0] == "`" and "`" in info):
                if plain_buf:
                    parts.append(_escape_inline_markdown_html("".join(plain_buf)))
                    plain_buf.clear()
                fence_char = delim[0]
                fence_len = len(delim)
                parts.append(line)
                continue
        plain_buf.append(line)

    if plain_buf:
        parts.append(_escape_inline_markdown_html("".join(plain_buf)))
    return "".join(parts)


class _MessageBodyView(QTextBrowser):
    """Auto-height Markdown/PlainText message body with zero excess blank space and zero clipping."""

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setReadOnly(True)
        self.setOpenExternalLinks(True)
        self.setTextInteractionFlags(Qt.TextInteractionFlag.TextBrowserInteraction)
        self.setFrameShape(QFrame.Shape.NoFrame)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setLineWrapMode(QTextEdit.LineWrapMode.WidgetWidth)
        self.setWordWrapMode(QTextOption.WrapMode.WrapAtWordBoundaryOrAnywhere)
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self.setMinimumWidth(0)
        self.setFocusPolicy(Qt.FocusPolicy.ClickFocus)
        self.setAttribute(Qt.WidgetAttribute.WA_NoSystemBackground, True)
        self.viewport().setAutoFillBackground(False)
        self.document().setDocumentMargin(0)
        self._text_format = Qt.TextFormat.PlainText
        self._raw_text = ""
        self._last_doc_width = -1
        self.setFixedHeight(self.fontMetrics().lineSpacing() + 4)

    def textFormat(self) -> Qt.TextFormat:
        return self._text_format

    def setTextFormat(self, fmt: Qt.TextFormat) -> None:
        self._text_format = fmt

    def text(self) -> str:
        return self._raw_text

    def setText(self, text: str) -> None:
        self._raw_text = text or ""
        display_text = self._raw_text.rstrip()
        if self._text_format == Qt.TextFormat.MarkdownText:
            self.document().setMarkdown(_escape_unsafe_markdown_html(display_text))
        else:
            self.document().setPlainText(display_text)
        self._last_doc_width = -1
        self.sync_height()

    def sync_height(self, width: int = -1) -> None:
        w = width if width > 20 else self.viewport().width()
        if w <= 20:
            w = self.width()
        if w <= 20:
            return
        doc = self.document()
        doc.setTextWidth(float(w))
        h = max(self.fontMetrics().lineSpacing() + 2, int(math.ceil(doc.size().height())) + 2)
        if h != self.minimumHeight() or h != self.maximumHeight():
            self.setFixedHeight(h)
            self.updateGeometry()

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        w = self.viewport().width()
        if w > 20 and w != self._last_doc_width:
            self._last_doc_width = w
            self.sync_height(w)

    def showEvent(self, event) -> None:
        super().showEvent(event)
        if self._last_doc_width <= 0:
            self.sync_height()

    def wheelEvent(self, event) -> None:
        event.ignore()

    def minimumSizeHint(self) -> QSize:
        return QSize(0, max(1, self.minimumHeight()))

    def sizeHint(self) -> QSize:
        return QSize(max(120, self.width()), max(1, self.minimumHeight()))


class _MessageCard(QFrame):
    """Styled message card inside the AIChatDock scroll feed."""

    copyRequested = Signal(str)
    suggestRequested = Signal(str)
    insertRequested = Signal(str)
    applySheetRequested = Signal(str)
    applyCommentsRequested = Signal(str)
    switchBranchRequested = Signal(str)
    forkRequested = Signal(int)
    deleteRequested = Signal(int)

    def __init__(
        self,
        msg_index: int,
        message: ChatMessage,
        siblings: Optional[List[str]] = None,
        active_branch_id: str = "b_main",
        is_spreadsheet: bool = False,
        streaming: bool = False,
        reasoning_text: str = "",
        dark: bool = False,
        accent: str = "#5b21b6",
        parent: Optional[QWidget] = None,
    ):
        super().__init__(parent)
        self._msg_index = msg_index
        self._message = message
        self._raw_content = message.content or ""
        self._reasoning_text = reasoning_text or ""
        self._role = message.role
        self._is_spreadsheet = bool(is_spreadsheet)
        self._streaming = streaming
        self._dark = bool(dark)
        self._accent = str(accent or "#5b21b6").strip() or "#5b21b6"

        self.setFrameShape(QFrame.Shape.StyledPanel)
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Preferred)

        if self._dark:
            if self._role == "user":
                bg = _blend_hex("#1e293b", self._accent, 0.22)
                border = _blend_hex("#334155", self._accent, 0.50)
                role_label = "You"
                role_color = _blend_hex(self._accent, "#ffffff", 0.55)
            elif self._role == "assistant":
                bg = "#0f172a"
                border = "#334155"
                role_label = "AI Assistant"
                role_color = "#34d399"
            else:
                bg = "#451a03"
                border = "#b45309"
                role_label = "System"
                role_color = "#fcd34d"
            meta_color = "#94a3b8"
            branch_color = "#cbd5e1"
            body_color = "#e2e8f0"
            link_color = "#60a5fa"
        else:
            if self._role == "user":
                bg = _blend_hex("#ffffff", self._accent, 0.08)
                border = _blend_hex("#cbd5e1", self._accent, 0.35)
                role_label = "You"
                role_color = _blend_hex(self._accent, "#0f172a", 0.25)
            elif self._role == "assistant":
                bg = "#f8fafc"
                border = "#cbd5e1"
                role_label = "AI Assistant"
                role_color = "#0f766e"
            else:
                bg = "#fef3c7"
                border = "#f59e0b"
                role_label = "System"
                role_color = "#92400e"
            meta_color = "#64748b"
            branch_color = "#334155"
            body_color = "#0f172a"
            link_color = "#2563eb"

        self.setStyleSheet(
            f"_MessageCard {{ background-color: {bg}; border: 1px solid {border}; border-radius: 6px; }}"
        )

        root = QVBoxLayout(self)
        root.setContentsMargins(10, 8, 10, 8)
        root.setSpacing(6)

        # Header row
        hdr = QHBoxLayout()
        hdr.setSpacing(6)
        role_lbl = QLabel(f"<b>{role_label}</b>", self)
        role_lbl.setStyleSheet(f"color: {role_color}; border: none; background: transparent;")
        hdr.addWidget(role_lbl)

        ts = _format_timestamp(message.timestamp)
        if ts:
            ts_lbl = QLabel(ts, self)
            ts_lbl.setStyleSheet(f"color: {meta_color}; font-size: 11px; border: none; background: transparent;")
            hdr.addWidget(ts_lbl)

        if message.images:
            img_lbl = QLabel(f"[{len(message.images)} img]", self)
            img_lbl.setStyleSheet(f"color: {meta_color}; font-size: 11px; border: none; background: transparent;")
            hdr.addWidget(img_lbl)

        hdr.addStretch(1)

        # Branching controls on assistant cards (when multiple sibling branches exist)
        if self._role == "assistant" and siblings and len(siblings) > 1 and active_branch_id in siblings:
            pos = siblings.index(active_branch_id) + 1
            total = len(siblings)
            prev_id = siblings[(pos - 2) % total]
            next_id = siblings[pos % total]

            prev_btn = self._mini_btn("<", "Previous branch at this turn")
            prev_btn.clicked.connect(lambda: self.switchBranchRequested.emit(prev_id))
            hdr.addWidget(prev_btn)

            branch_lbl = QLabel(f"Branch {pos} / {total}", self)
            branch_lbl.setStyleSheet(f"color: {branch_color}; font-size: 11px; border: none; background: transparent;")
            hdr.addWidget(branch_lbl)

            next_btn = self._mini_btn(">", "Next branch at this turn")
            next_btn.clicked.connect(lambda: self.switchBranchRequested.emit(next_id))
            hdr.addWidget(next_btn)

        if self._role in ("user", "assistant") and not streaming:
            del_btn = self._mini_btn("✕", "Delete message")
            del_btn.clicked.connect(lambda: self.deleteRequested.emit(self._msg_index))
            hdr.addWidget(del_btn)

        root.addLayout(hdr)

        # Body view
        self.body_label = _MessageBodyView(self)
        self.body_label.setStyleSheet(
            f"QTextBrowser {{ color: {body_color}; border: none; background: transparent; padding: 0px; margin: 0px; }}"
        )
        self.body_label.document().setDefaultStyleSheet(
            f"a {{ color: {link_color}; }} code, pre {{ font-family: Consolas, 'Cascadia Mono', monospace; }}"
        )
        self.set_content(self._raw_content, streaming=streaming)
        root.addWidget(self.body_label)

        # Action bar for assistant replies
        if self._role == "assistant":
            self.actions_widget = QWidget(self)
            self.actions_widget.setStyleSheet("border: none; background: transparent;")
            act_layout = _FlowLayout(self.actions_widget, margin=0, h_spacing=4, v_spacing=4)

            self.suggest_btn = self._action_btn(
                "Suggest Changes",
                "Review reply as track changes in the active document",
            )
            self.suggest_btn.clicked.connect(lambda: self.suggestRequested.emit(self._raw_content))
            self.suggest_btn.setVisible(not is_spreadsheet)
            act_layout.addWidget(self.suggest_btn)

            self.insert_btn = self._action_btn(
                "Insert at Cursor",
                "Insert reply text at current editor cursor",
            )
            self.insert_btn.clicked.connect(lambda: self.insertRequested.emit(self._raw_content))
            self.insert_btn.setVisible(not is_spreadsheet)
            act_layout.addWidget(self.insert_btn)

            self.apply_comments_btn = self._action_btn(
                "Apply Comment Updates",
                "Apply AI comment replies, resolutions, or new comments to the document",
                accent=not is_spreadsheet,
            )
            self.apply_comments_btn.clicked.connect(
                lambda: self.applyCommentsRequested.emit(self._raw_content)
            )
            self.apply_comments_btn.setVisible(
                not streaming
                and not is_spreadsheet
                and bool(extract_ai_comment_actions(self._raw_content))
            )
            act_layout.addWidget(self.apply_comments_btn)

            self.apply_sheet_btn = self._action_btn(
                "Apply to Sheet",
                "Parse spreadsheet edits and apply to the active spreadsheet",
                accent=is_spreadsheet,
            )
            self.apply_sheet_btn.clicked.connect(lambda: self.applySheetRequested.emit(self._raw_content))
            act_layout.addWidget(self.apply_sheet_btn)

            self.copy_btn = self._action_btn("Copy", "Copy reply to clipboard")
            self.copy_btn.clicked.connect(lambda: self.copyRequested.emit(self._raw_content))
            act_layout.addWidget(self.copy_btn)

            self.fork_btn = self._action_btn(
                "Fork && Regenerate",
                "Non-destructively fork a new branch from this turn and regenerate",
            )
            self.fork_btn.clicked.connect(lambda: self.forkRequested.emit(self._msg_index))
            act_layout.addWidget(self.fork_btn)

            self.actions_widget.setVisible(not streaming and bool(self._raw_content.strip()))
            root.addWidget(self.actions_widget)
        elif self._role == "user":
            user_actions = QWidget(self)
            user_actions.setStyleSheet("border: none; background: transparent;")
            act_layout = _FlowLayout(user_actions, margin=0, h_spacing=4, v_spacing=4)
            copy_btn = self._action_btn("Copy", "Copy prompt to clipboard")
            copy_btn.clicked.connect(lambda: self.copyRequested.emit(self._raw_content))
            act_layout.addWidget(copy_btn)
            fork_btn = self._action_btn("Fork && Regenerate", "Fork a new branch from this prompt")
            fork_btn.clicked.connect(lambda: self.forkRequested.emit(self._msg_index))
            act_layout.addWidget(fork_btn)
            root.addWidget(user_actions)

    def _mini_btn(self, text: str, tooltip: str) -> QPushButton:
        btn = QPushButton(text, self)
        btn.setToolTip(tooltip)
        btn.setCursor(Qt.CursorShape.PointingHandCursor)
        btn.setFixedHeight(20)
        if self._dark:
            btn.setStyleSheet(
                "QPushButton { background: transparent; border: 1px solid #475569; "
                "border-radius: 3px; padding: 0px 5px; font-size: 11px; color: #cbd5e1; }"
                "QPushButton:hover { background: #334155; }"
            )
        else:
            btn.setStyleSheet(
                "QPushButton { background: transparent; border: 1px solid #cbd5e1; "
                "border-radius: 3px; padding: 0px 5px; font-size: 11px; color: #334155; }"
                "QPushButton:hover { background: #e2e8f0; }"
            )
        return btn

    def _action_btn(self, text: str, tooltip: str, accent: bool = False) -> QPushButton:
        btn = QPushButton(text, self)
        btn.setToolTip(tooltip)
        btn.setCursor(Qt.CursorShape.PointingHandCursor)
        if accent:
            ac = QColor(self._accent)
            if not ac.isValid():
                ac = QColor("#5b21b6")
            bg = ac.name()
            fg = _contrast_fg(bg)
            border = ac.lighter(125).name() if self._dark else ac.darker(115).name()
            hover = ac.lighter(115).name() if self._dark else ac.darker(112).name()
        elif self._dark:
            bg = "#1e293b"
            fg = "#e2e8f0"
            border = "#475569"
            hover = "#334155"
        else:
            bg = "#ffffff"
            fg = "#1e293b"
            border = "#cbd5e1"
            hover = "#f1f5f9"
        btn.setStyleSheet(
            f"QPushButton {{ background: {bg}; color: {fg}; border: 1px solid {border}; "
            f"border-radius: 4px; padding: 2px 7px; font-size: 11px; }}"
            f"QPushButton:hover {{ background: {hover}; }}"
        )
        return btn

    def set_content(
        self,
        text: str,
        streaming: bool = False,
        reasoning_text: Optional[str] = None,
    ) -> None:
        self._raw_content = text or ""
        self._streaming = streaming
        if reasoning_text is not None:
            self._reasoning_text = reasoning_text
        if streaming:
            self.body_label.setTextFormat(Qt.TextFormat.PlainText)
            if self._raw_content:
                self.body_label.setText(self._raw_content)
            elif self._reasoning_text.strip():
                tail = self._reasoning_text.strip()[-900:]
                self.body_label.setText(f"Thinking (reasoning)…\n\n{tail}")
            else:
                self.body_label.setText("Thinking…")
        elif self._role == "assistant":
            self.body_label.setTextFormat(Qt.TextFormat.MarkdownText)
            self.body_label.setText(self._raw_content)
        else:
            self.body_label.setTextFormat(Qt.TextFormat.PlainText)
            self.body_label.setText(self._raw_content)

        if hasattr(self, "apply_comments_btn"):
            self.apply_comments_btn.setVisible(
                not streaming
                and not self._is_spreadsheet
                and bool(extract_ai_comment_actions(self._raw_content))
            )
        if hasattr(self, "actions_widget"):
            self.actions_widget.setVisible(not streaming and bool(self._raw_content.strip()))


class _AutoGrowPlainTextEdit(QPlainTextEdit):
    """Expandable input box supporting Ctrl+Enter or Enter-to-send toggle."""

    sendTriggered = Signal()

    def __init__(self, min_height: int = 58, max_height: int = 180, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self._min_height = min_height
        self._max_height = max_height
        self._enter_sends = False
        self.setPlaceholderText("Ask AI about this document…")
        self.setFixedHeight(self._min_height)
        self.textChanged.connect(self._adjust_height)

    def set_enter_sends(self, enabled: bool) -> None:
        self._enter_sends = bool(enabled)

    def _adjust_height(self) -> None:
        doc = self.document()
        line_count = max(1, int(doc.blockCount()))
        fm = self.fontMetrics()
        line_h = fm.lineSpacing()
        margins = self.contentsMargins()
        target = line_count * line_h + margins.top() + margins.bottom() + 16
        clamped = max(self._min_height, min(self._max_height, target))
        if self.height() != clamped:
            self.setFixedHeight(clamped)

    def keyPressEvent(self, event) -> None:
        key = event.key()
        mods = event.modifiers()
        if key in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            ctrl_pressed = bool(mods & Qt.KeyboardModifier.ControlModifier)
            shift_pressed = bool(mods & Qt.KeyboardModifier.ShiftModifier)
            if ctrl_pressed or (self._enter_sends and not shift_pressed):
                self.sendTriggered.emit()
                return
        super().keyPressEvent(event)


# =============================================================================
# AI Chat Dock Widget
# =============================================================================


class AIChatDock(QDockWidget):
    """Dockable AI assistant panel with branching, context meter, and streaming."""

    suggestTrackChangesRequested = Signal(str)
    insertAtCursorRequested = Signal(str)
    applySheetPatchRequested = Signal(str)
    applyCommentActionsRequested = Signal(str)
    contextHint = Signal(str)
    busyStateChanged = Signal(bool, str)
    assistantReplyCompleted = Signal(str)
    speakToTextToggled = Signal()

    def __init__(
        self,
        title: Any = "AI Assistant",
        parent: Optional[QWidget] = None,
    ):
        if isinstance(title, QWidget) and parent is None:
            parent = title
            title = "AI Assistant"
        super().__init__(str(title), parent)
        self.setObjectName("AIChatDock")
        self.setAllowedAreas(
            Qt.DockWidgetArea.LeftDockWidgetArea
            | Qt.DockWidgetArea.RightDockWidgetArea
            | Qt.DockWidgetArea.BottomDockWidgetArea
        )

        self.settings: AISettings = get_ai_settings()
        self.history_manager: ChatHistoryManager = get_chat_history_manager()
        self.llm_client: Optional[LLMClient] = None

        self._context_provider: Optional[Callable[[], Tuple[Optional[str], str, str, bool]]] = None
        self._size_provider: Optional[Callable[[], Tuple[Optional[str], int, bool]]] = None
        self._open_tabs_provider: Optional[Callable[..., List[Dict[str, Any]]]] = None
        self._tab_context_provider: Optional[Callable[..., Optional[Tuple[Optional[str], str, str, bool]]]] = None
        self._extra_tabs_by_chat: Dict[Optional[str], List[str]] = {}
        self._cached_open_tabs: List[Dict[str, Any]] = []
        self._current_doc_key: Optional[str] = None
        self._is_spreadsheet: bool = False
        self._sheet_sel_label: str = "A1"
        self._sheet_sel_coord_ref: str = "A1"
        self._is_dark: bool = False
        self._accent: str = "#5b21b6"
        self._active_branch_id: str = "b_main"
        self._messages: List[ChatMessage] = []
        self._attachments: List[Dict[str, Any]] = []

        # Generation / streaming state keyed by (doc_key, branch_id)
        self._active_jobs: Dict[Tuple[Optional[str], str], _BranchJob] = {}
        self._pending_notices: Dict[Tuple[Optional[str], str], List[ChatMessage]] = {}
        self._completed_workers: List[AIStreamWorker] = []
        self._stream_card: Optional[_MessageCard] = None
        self._last_busy_emitted: bool = False
        self._pending_scroll_bottom: bool = False
        self._scroll_settle_timer = QTimer(self)
        self._scroll_settle_timer.setSingleShot(True)
        self._scroll_settle_timer.setInterval(200)
        self._scroll_settle_timer.timeout.connect(self._clear_pending_scroll_bottom)

        self._ctx_timer = QTimer(self)
        self._ctx_timer.setSingleShot(True)
        self._ctx_timer.setInterval(120)
        self._ctx_timer.timeout.connect(self._refresh_context_meter)

        self._init_llm_client()
        self._setup_ui()
        self._sync_header_selectors()
        self._render_messages()
        self._refresh_branch_bar()
        self._refresh_context_meter()

    # ------------------------------------------------------------------ Setup

    def _init_llm_client(self) -> None:
        if getattr(self, "_context_provider_name", None) != self.settings.provider:
            self._context_provider_name = self.settings.provider
            if self.settings.provider in ("openai", "codex") and hasattr(self, "include_doc_cb"):
                self.include_doc_cb.setChecked(False)
                self.include_comments_cb.setChecked(False)
                self.revisions_cb.setChecked(False)
                self.include_history_cb.setChecked(False)
                self._extra_tabs_by_chat.clear()
                self.clear_included_other_tabs()
        new_client = get_llm_client(self.settings)
        if (
            isinstance(self.llm_client, CliClient)
            and isinstance(new_client, CliClient)
            and self.llm_client.command == new_client.command
            and self.llm_client.cli_mode == new_client.cli_mode
            and self.llm_client._is_alive()
        ):
            return
        if isinstance(self.llm_client, CliClient):
            try:
                self.llm_client.close_session()
            except Exception:
                pass
        self.llm_client = new_client

    def _setup_ui(self) -> None:
        self.setMinimumWidth(285)
        container = QWidget(self)
        self.setWidget(container)
        root = QVBoxLayout(container)
        root.setContentsMargins(8, 8, 8, 8)
        root.setSpacing(6)

        # ---- Header Row 1: Provider & Model ----------------------------
        hdr_row = QHBoxLayout()
        hdr_row.setSpacing(4)

        self.provider_combo = QComboBox(container)
        self.provider_combo.setFixedWidth(96)
        self.provider_combo.setToolTip("Select AI provider backend")
        for key, label in _PROVIDER_LABELS:
            short = {"agy": "AGY", "cli": "CLI", "openai": "OpenAI", "deepseek": "DeepSeek"}.get(key, key.capitalize())
            self.provider_combo.addItem(short, userData=key)
            self.provider_combo.setItemData(self.provider_combo.count() - 1, label, Qt.ItemDataRole.ToolTipRole)
        self.provider_combo.currentIndexChanged.connect(self._on_header_provider_changed)
        hdr_row.addWidget(self.provider_combo)

        self.model_combo = QComboBox(container)
        self.model_combo.setMinimumWidth(140)
        self.model_combo.setEditable(True)
        self.model_combo.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
        self.model_combo.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        self.model_combo.setMinimumContentsLength(10)
        self.model_combo.setToolTip("Select or type the model identifier for the active provider")
        self.model_combo.textActivated.connect(self._on_header_model_changed)
        if self.model_combo.lineEdit() is not None:
            self.model_combo.lineEdit().editingFinished.connect(
                lambda: self._on_header_model_changed(self.model_combo.currentText())
            )
        hdr_row.addWidget(self.model_combo, 1)

        root.addLayout(hdr_row)

        # ---- Header Row 1b: Assistant / Harness Selector ---------------
        hdr_harness_row = QHBoxLayout()
        hdr_harness_row.setSpacing(4)
        hdr_harness_row.addWidget(QLabel("Assistant:", container))
        self.harness_combo = QComboBox(container)
        self.harness_combo.setToolTip("Select assistant instruction harness / persona")
        self.harness_combo.addItems(self.settings.get_harness_names())
        self.harness_combo.currentTextChanged.connect(self._on_header_harness_changed)
        hdr_harness_row.addWidget(self.harness_combo, 1)
        root.addLayout(hdr_harness_row)

        # ---- Header Row 2: New Chat, Settings, Token Meter -------------
        hdr_row2 = QHBoxLayout()
        hdr_row2.setSpacing(4)

        self.new_chat_btn = QPushButton("+ New Chat", container)
        self.new_chat_btn.setToolTip("Start a new conversation branch without deleting previous history")
        self.new_chat_btn.clicked.connect(self._on_new_chat)
        hdr_row2.addWidget(self.new_chat_btn)

        self.clear_chat_btn = QPushButton("Clear Chat", container)
        self.clear_chat_btn.setToolTip("Clear all messages in the current chat branch")
        self.clear_chat_btn.clicked.connect(self._on_clear_chat)
        hdr_row2.addWidget(self.clear_chat_btn)

        self.settings_btn = QPushButton("Settings", container)
        self.settings_btn.setToolTip("Configure AI providers, models, harnesses, and right-click context actions")
        self.settings_btn.clicked.connect(self._open_settings)
        hdr_row2.addWidget(self.settings_btn)

        hdr_row2.addStretch(1)

        self.token_meter_label = QLabel("~0 tokens", container)
        self.token_meter_label.setStyleSheet("color: #64748b; font-size: 11px;")
        hdr_row2.addWidget(self.token_meter_label)

        root.addLayout(hdr_row2)

        # ---- Header Row 3: Context Inclusion Checkboxes ----------------
        ctx_widget = QWidget(container)
        ctx_row = _FlowLayout(ctx_widget, margin=0, h_spacing=8, v_spacing=2)
        self.include_doc_cb = QCheckBox("Include Document", ctx_widget)
        self.include_doc_cb.setChecked(self.settings.provider not in ("openai", "codex"))
        self.include_doc_cb.setToolTip("Include active document/spreadsheet content in AI prompts")
        self.include_doc_cb.toggled.connect(self._on_include_doc_toggled)
        ctx_row.addWidget(self.include_doc_cb)

        self.include_comments_cb = QCheckBox("Include Comments", ctx_widget)
        self.include_comments_cb.setChecked(self.settings.provider not in ("openai", "codex"))
        self.include_comments_cb.setToolTip("Include document comments, reply threads, and inline comment anchors in AI prompts")
        self.include_comments_cb.toggled.connect(lambda: self._schedule_context_refresh(10))
        ctx_row.addWidget(self.include_comments_cb)

        self.include_history_cb = QCheckBox("Include Chat History", ctx_widget)
        self.include_history_cb.setChecked(self.settings.provider not in ("openai", "codex"))
        self.include_history_cb.setToolTip("Include prior messages in this chat branch as conversation history")
        self.include_history_cb.toggled.connect(lambda: self._schedule_context_refresh(10))
        ctx_row.addWidget(self.include_history_cb)

        self.other_tabs_btn = QToolButton(ctx_widget)
        self.other_tabs_btn.setText("Other Tabs ▾")
        self.other_tabs_btn.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        self.other_tabs_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.other_tabs_btn.setToolTip(
            "Optionally include content from other open document or spreadsheet tabs in this chat"
        )
        self.other_tabs_menu = QMenu(self.other_tabs_btn)
        self.other_tabs_menu.aboutToShow.connect(self._populate_other_tabs_menu)
        self.other_tabs_btn.setMenu(self.other_tabs_menu)
        ctx_row.addWidget(self.other_tabs_btn)

        root.addWidget(ctx_widget)
        scope = QHBoxLayout()
        self.revisions_cb = QCheckBox("Tracked changes")
        self.revisions_cb.setToolTip("Include deleted text and change authors in selected documents.")
        self.last_request = QLabel()
        scope.addWidget(self.revisions_cb)
        scope.addWidget(self.last_request)
        scope.addStretch()
        root.addLayout(scope)

        # ---- Extra Included Tabs Pill Bar ------------------------------
        self.extra_tabs_bar = QWidget(container)
        self.extra_tabs_layout = _FlowLayout(self.extra_tabs_bar, margin=0, h_spacing=4, v_spacing=4)
        self.extra_tabs_bar.setVisible(False)
        root.addWidget(self.extra_tabs_bar)

        # ---- Branch bar (shown when >1 branches exist) -----------------
        self.branch_bar = QWidget(container)
        branch_layout = QHBoxLayout(self.branch_bar)
        branch_layout.setContentsMargins(0, 0, 0, 0)
        branch_layout.setSpacing(4)
        branch_layout.addWidget(QLabel("Branch:", self.branch_bar))
        self.branch_combo = QComboBox(self.branch_bar)
        self.branch_combo.setToolTip("Switch between forked conversation branches")
        self.branch_combo.currentIndexChanged.connect(self._on_branch_combo_changed)
        branch_layout.addWidget(self.branch_combo, 1)
        self.rename_branch_btn = QPushButton("Rename", self.branch_bar)
        self.rename_branch_btn.setToolTip("Rename the active conversation branch")
        self.rename_branch_btn.clicked.connect(self._on_rename_branch)
        branch_layout.addWidget(self.rename_branch_btn)
        self.delete_branch_btn = QPushButton("Delete", self.branch_bar)
        self.delete_branch_btn.setToolTip("Delete the active conversation branch")
        self.delete_branch_btn.clicked.connect(self._on_delete_branch)
        branch_layout.addWidget(self.delete_branch_btn)
        self.branch_bar.setVisible(False)
        root.addWidget(self.branch_bar)

        # ---- Message History Feed (QScrollArea) ------------------------
        self.scroll_area = QScrollArea(container)
        self.scroll_area.setWidgetResizable(True)
        self.scroll_area.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.scroll_area.setFrameShape(QFrame.Shape.StyledPanel)
        sb = self.scroll_area.verticalScrollBar()
        if sb is not None:
            sb.rangeChanged.connect(self._on_feed_range_changed)
            sb.actionTriggered.connect(lambda _action: self._clear_pending_scroll_bottom())
        self.feed_widget = QWidget(self.scroll_area)
        self.feed_widget.setMinimumWidth(0)
        self.feed_layout = QVBoxLayout(self.feed_widget)
        self.feed_layout.setContentsMargins(6, 6, 6, 6)
        self.feed_layout.setSpacing(8)
        self.feed_layout.addStretch(1)
        self.scroll_area.setWidget(self.feed_widget)
        self._vp_filter = _ViewportWidthFilter(self.feed_widget, self.scroll_area.viewport(), self)
        self.scroll_area.viewport().installEventFilter(self._vp_filter)
        root.addWidget(self.scroll_area, 1)

        # ---- Attachment Pill Bar ---------------------------------------
        self.attachments_bar = QWidget(container)
        self.attachments_layout = QHBoxLayout(self.attachments_bar)
        self.attachments_layout.setContentsMargins(0, 0, 0, 0)
        self.attachments_layout.setSpacing(4)
        self.attachments_bar.setVisible(False)
        root.addWidget(self.attachments_bar)

        # ---- Spreadsheet Selection Reference Bar -----------------------
        self.sheet_ref_bar = QWidget(container)
        self.sheet_ref_bar.setObjectName("sheetRefBar")
        sheet_ref_layout = QHBoxLayout(self.sheet_ref_bar)
        sheet_ref_layout.setContentsMargins(4, 2, 4, 2)
        sheet_ref_layout.setSpacing(4)

        self.sheet_sel_info_label = QLabel("Selection: A1", self.sheet_ref_bar)
        self.sheet_sel_info_label.setMinimumWidth(0)
        self.sheet_sel_info_label.setToolTip("Active spreadsheet selection")
        sheet_ref_layout.addWidget(self.sheet_sel_info_label)

        sheet_ref_layout.addStretch(1)

        self.sheet_insert_ref_btn = QPushButton("Cite Selection", self.sheet_ref_bar)
        self.sheet_insert_ref_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.sheet_insert_ref_btn.setToolTip(
            "Insert the selected cell, range, column, or row coordinates into your chat message (does not edit the sheet)"
        )
        self.sheet_insert_ref_btn.clicked.connect(self._on_insert_sheet_ref_clicked)
        sheet_ref_layout.addWidget(self.sheet_insert_ref_btn)

        self.sheet_populate_ref_btn = QPushButton("Ask to Fill...", self.sheet_ref_bar)
        self.sheet_populate_ref_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.sheet_populate_ref_btn.setToolTip(
            "Draft a chat prompt asking AI to fill or compute values for the selected cells (editable before sending; does not edit the sheet directly)"
        )
        self.sheet_populate_ref_btn.clicked.connect(self._on_populate_sheet_ref_clicked)
        sheet_ref_layout.addWidget(self.sheet_populate_ref_btn)

        self.sheet_ref_bar.setVisible(False)
        self._apply_sheet_ref_bar_theme()
        self._apply_other_tabs_theme()
        root.addWidget(self.sheet_ref_bar)

        # ---- Attachment & Send Toggle Controls -------------------------
        ctrl_row = QHBoxLayout()
        ctrl_row.setSpacing(6)

        self.attach_btn = QPushButton("Attach File / Image", container)
        self.attach_btn.setToolTip("Attach image or text/document files to include with your prompt")
        self.attach_btn.clicked.connect(self._attach_files_dialog)
        ctrl_row.addWidget(self.attach_btn)

        self.stt_btn = QPushButton("Speak", container)
        self.stt_btn.setCheckable(True)
        self.stt_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.stt_btn.setToolTip("Speak-to-Text into AI Chat prompt (Ctrl+Alt+S)")
        self.stt_btn.clicked.connect(lambda: self.speakToTextToggled.emit())
        ctrl_row.addWidget(self.stt_btn)

        self.enter_sends_cb = QCheckBox("Enter sends", container)
        self.enter_sends_cb.setToolTip("When checked, Enter sends (Shift+Enter for newline). Ctrl+Enter always sends.")
        self.enter_sends_cb.toggled.connect(self._on_enter_toggle)
        ctrl_row.addWidget(self.enter_sends_cb)

        ctrl_row.addStretch(1)
        self.status_label = QLabel("Ready", container)
        self.status_label.setStyleSheet("color: #64748b; font-size: 11px;")
        ctrl_row.addWidget(self.status_label)
        root.addLayout(ctrl_row)

        # ---- Auto-Grow Input Area & Send/Cancel Button -----------------
        input_row = QHBoxLayout()
        input_row.setSpacing(6)

        self.input_edit = _AutoGrowPlainTextEdit(parent=container)
        self.input_edit.textChanged.connect(lambda: self._schedule_context_refresh(120))
        self.input_edit.sendTriggered.connect(self._on_send_or_cancel)
        input_row.addWidget(self.input_edit, 1)

        self.send_btn = QPushButton("Send", container)
        self.send_btn.setMinimumHeight(34)
        self.send_btn.setToolTip("Send prompt to AI assistant (or Cancel during generation)")
        self.send_btn.clicked.connect(self._on_send_or_cancel)
        input_row.addWidget(self.send_btn, 0, Qt.AlignmentFlag.AlignBottom)

        root.addLayout(input_row)

    # --------------------------------------------------------- Public API

    def set_document_context_provider(
        self,
        fn: Optional[Callable[[], Tuple[Optional[str], str, str, bool]]],
    ) -> None:
        """Register callback returning ``(doc_key, title, context_text, is_spreadsheet)``."""
        self._context_provider = fn
        self._schedule_context_refresh(10)

    def set_document_size_provider(
        self,
        fn: Optional[Callable[[], Tuple[Optional[str], int, bool]]],
    ) -> None:
        """Register lightweight callback returning ``(doc_key, char_count, is_spreadsheet)``."""
        self._size_provider = fn
        self._schedule_context_refresh(10)

    def set_open_tabs_provider(
        self,
        fn: Optional[Callable[..., List[Dict[str, Any]]]],
    ) -> None:
        """Register callback returning metadata dicts for all currently open tabs."""
        self._open_tabs_provider = fn
        self.refresh_open_tabs()

    def set_tab_context_provider(
        self,
        fn: Optional[Callable[..., Optional[Tuple[Optional[str], str, str, bool]]]],
    ) -> None:
        """Register callback returning ``(doc_key, title, context_text, is_spreadsheet)`` for a tab key."""
        self._tab_context_provider = fn

    def _query_open_tabs(self) -> List[Dict[str, Any]]:
        if self._open_tabs_provider is None:
            self._cached_open_tabs = []
            return []
        try:
            raw = self._call_with_optional_comments(self._open_tabs_provider)
        except Exception:
            raw = []
        tabs: List[Dict[str, Any]] = []
        if isinstance(raw, (list, tuple)):
            for item in raw:
                if isinstance(item, dict) and item.get("key"):
                    entry = dict(item)
                    entry["key"] = str(item["key"])
                    entry["title"] = str(item.get("title") or "Untitled")
                    try:
                        entry["char_count"] = max(0, int(item.get("char_count") or 0))
                    except (TypeError, ValueError):
                        entry["char_count"] = 0
                    entry["is_spreadsheet"] = bool(item.get("is_spreadsheet"))
                    tabs.append(entry)
        self._cached_open_tabs = tabs
        return tabs

    def get_included_other_tab_keys(self) -> List[str]:
        """Return deduplicated open tab keys currently included in this chat."""
        raw = list(self._extra_tabs_by_chat.get(self._current_doc_key) or [])
        open_keys: Optional[set] = None
        if self._open_tabs_provider is not None:
            open_keys = {t["key"] for t in self._cached_open_tabs if t.get("key")}
        out: List[str] = []
        seen: set = set()
        for k in raw:
            if not k or k == self._current_doc_key or k in seen:
                continue
            if open_keys is not None and k not in open_keys:
                continue
            seen.add(k)
            out.append(k)
        return out

    def _sync_other_tabs_button(self) -> None:
        sel = self.get_included_other_tab_keys()
        other_cnt = sum(1 for t in self._cached_open_tabs if t.get("key") != self._current_doc_key)
        self.other_tabs_btn.setText(f"Other Tabs ({len(sel)}) ▾" if sel else "Other Tabs ▾")
        if other_cnt == 0:
            self.other_tabs_btn.setToolTip("No other tabs currently open")
        else:
            self.other_tabs_btn.setToolTip(
                f"Include/exclude other open tabs ({len(sel)} of {other_cnt} selected)"
            )
        self._apply_other_tabs_theme()

    def set_other_tab_included(self, tab_key: str, included: bool) -> None:
        """Include or exclude an open tab key from the active chat's context."""
        if not tab_key or tab_key == self._current_doc_key:
            return
        cur = list(self._extra_tabs_by_chat.get(self._current_doc_key) or [])
        if included:
            if tab_key not in cur:
                cur.append(tab_key)
            self._extra_tabs_by_chat[self._current_doc_key] = cur
        else:
            cur = [k for k in cur if k != tab_key]
            if cur:
                self._extra_tabs_by_chat[self._current_doc_key] = cur
            else:
                self._extra_tabs_by_chat.pop(self._current_doc_key, None)
        self._sync_other_tabs_button()
        self._rebuild_extra_tab_pills()
        self._schedule_context_refresh(10)

    def include_all_other_tabs(self) -> None:
        """Include all currently open tabs (except the active tab) in this chat."""
        self._query_open_tabs()
        keys = [
            t["key"]
            for t in self._cached_open_tabs
            if t.get("key") and t["key"] != self._current_doc_key
        ]
        if keys:
            self._extra_tabs_by_chat[self._current_doc_key] = keys
        else:
            self._extra_tabs_by_chat.pop(self._current_doc_key, None)
        self._sync_other_tabs_button()
        self._rebuild_extra_tab_pills()
        self._schedule_context_refresh(10)

    def clear_included_other_tabs(self) -> None:
        """Remove all extra included tabs from the active chat's context."""
        self._extra_tabs_by_chat.pop(self._current_doc_key, None)
        self._sync_other_tabs_button()
        self._rebuild_extra_tab_pills()
        self._schedule_context_refresh(10)

    def refresh_open_tabs(self) -> None:
        """Refresh open-tab metadata, prune closed tabs, and sync UI state."""
        tabs = self._query_open_tabs()
        if self._open_tabs_provider is not None:
            open_keys = {t["key"] for t in tabs if t.get("key")}
            for chat_key in list(self._extra_tabs_by_chat.keys()):
                pruned = [
                    k for k in self._extra_tabs_by_chat[chat_key]
                    if k in open_keys and k != chat_key
                ]
                if pruned:
                    self._extra_tabs_by_chat[chat_key] = pruned
                else:
                    self._extra_tabs_by_chat.pop(chat_key, None)
        self._sync_other_tabs_button()
        self._rebuild_extra_tab_pills()
        self._schedule_context_refresh(10)

    def _populate_other_tabs_menu(self) -> None:
        tabs = self._query_open_tabs()
        others = [t for t in tabs if t.get("key") and t["key"] != self._current_doc_key]
        selected_set = set(self.get_included_other_tab_keys())
        self.other_tabs_menu.clear()
        if not others:
            empty_act = QAction("No other open tabs", self.other_tabs_menu)
            empty_act.setEnabled(False)
            self.other_tabs_menu.addAction(empty_act)
            return
        for t in others:
            badge = "[Sheet]" if t.get("is_spreadsheet") else "[Doc]"
            tok = (int(t.get("char_count") or 0) + 3) // 4
            tok_str = f"~{tok:,} tok" if tok < 1000 else f"~{tok / 1000.0:.1f}k tok"
            act = QAction(f"{badge} {t.get('title') or 'Untitled'} ({tok_str})", self.other_tabs_menu)
            act.setCheckable(True)
            act.setChecked(t["key"] in selected_set)
            act.toggled.connect(lambda checked, k=t["key"]: self.set_other_tab_included(k, bool(checked)))
            self.other_tabs_menu.addAction(act)
        if len(others) >= 2 or selected_set:
            self.other_tabs_menu.addSeparator()
            if len(others) >= 2 and len(selected_set) < len(others):
                all_act = QAction("Include All Open Tabs", self.other_tabs_menu)
                all_act.triggered.connect(self.include_all_other_tabs)
                self.other_tabs_menu.addAction(all_act)
            if selected_set:
                clr_act = QAction("Clear Included Tabs", self.other_tabs_menu)
                clr_act.triggered.connect(self.clear_included_other_tabs)
                self.other_tabs_menu.addAction(clr_act)

    def _rebuild_extra_tab_pills(self) -> None:
        while self.extra_tabs_layout.count():
            item = self.extra_tabs_layout.takeAt(0)
            if item is not None:
                w = item.widget()
                if w is not None:
                    w.deleteLater()

        sel = self.get_included_other_tab_keys()
        if not sel:
            self.extra_tabs_bar.setVisible(False)
            return

        meta_by_key = {t["key"]: t for t in self._cached_open_tabs if t.get("key")}
        ac = QColor(self._accent)
        if not ac.isValid():
            ac = QColor("#5b21b6")
        accent_hex = ac.name()
        if self._is_dark:
            pill_bg = _blend_hex("#1e293b", accent_hex, 0.25)
            pill_border = _blend_hex("#334155", accent_hex, 0.55)
            pill_fg = "#e2e8f0"
            rm_fg = "#94a3b8"
            rm_hover = "#f87171"
        else:
            pill_bg = _blend_hex("#ffffff", accent_hex, 0.12)
            pill_border = _blend_hex("#cbd5e1", accent_hex, 0.45)
            pill_fg = "#1e293b"
            rm_fg = "#475569"
            rm_hover = "#dc2626"

        self.extra_tabs_bar.setVisible(True)
        for k in sel:
            meta = meta_by_key.get(k) or {}
            badge = "[Sheet]" if meta.get("is_spreadsheet") else "[Doc]"
            title = str(meta.get("title") or k)

            pill = QFrame(self.extra_tabs_bar)
            pill.setFrameShape(QFrame.Shape.StyledPanel)
            pill.setStyleSheet(
                f"QFrame {{ background: {pill_bg}; border: 1px solid {pill_border}; border-radius: 10px; }}"
            )
            pl = QHBoxLayout(pill)
            pl.setContentsMargins(6, 2, 4, 2)
            pl.setSpacing(4)

            lbl = QLabel(f"{badge} {title}", pill)
            lbl.setStyleSheet(f"border: none; background: transparent; font-size: 11px; color: {pill_fg};")
            pl.addWidget(lbl)

            rm_btn = QPushButton("✕", pill)
            rm_btn.setFixedSize(16, 16)
            rm_btn.setCursor(Qt.CursorShape.PointingHandCursor)
            rm_btn.setToolTip(f"Exclude {title} from this chat")
            rm_btn.setStyleSheet(
                f"QPushButton {{ border: none; padding: 0px; background: transparent; font-size: 10px; color: {rm_fg}; }}"
                f"QPushButton:hover {{ color: {rm_hover}; }}"
            )
            rm_btn.clicked.connect(lambda _checked=False, key=k: self.set_other_tab_included(key, False))
            pl.addWidget(rm_btn)

            self.extra_tabs_layout.addWidget(pill)

    def apply_theme(self, dark: bool, accent: Optional[str] = None) -> None:
        """Apply light or dark theme styling to the AI dock and message feed."""
        self._is_dark = bool(dark)
        if accent:
            self._accent = str(accent).strip() or "#5b21b6"
        muted = "#94a3b8" if self._is_dark else "#64748b"
        self.status_label.setStyleSheet(f"color: {muted}; font-size: 11px;")
        ac = QColor(self._accent)
        if not ac.isValid():
            ac = QColor("#5b21b6")
        btn_bg = ac.name()
        btn_fg = _contrast_fg(btn_bg)
        btn_border = ac.lighter(125).name() if self._is_dark else ac.darker(115).name()
        btn_hover = ac.lighter(115).name() if self._is_dark else ac.darker(112).name()
        self.send_btn.setStyleSheet(
            f"QPushButton {{ background: {btn_bg}; color: {btn_fg}; border: 1px solid {btn_border}; "
            f"border-radius: 4px; padding: 4px 10px; font-weight: bold; }}"
            f"QPushButton:hover {{ background: {btn_hover}; }}"
        )
        self._apply_sheet_ref_bar_theme()
        self._apply_other_tabs_theme()
        self._apply_stt_btn_style(
            active=bool(getattr(self, "_stt_active", False)),
            is_target=bool(getattr(self, "_stt_is_target", False)),
        )
        self._refresh_context_meter()
        self._rebuild_extra_tab_pills()
        self._rebuild_attachment_pills()
        self._render_messages()

    def set_stt_state(self, active: bool, is_target: bool = False, stage_text: str = "") -> None:
        """Update Speak-to-Text mic button appearance in the AI chat composer."""
        self._stt_active = bool(active)
        self._stt_is_target = bool(active and is_target)
        self.stt_btn.blockSignals(True)
        self.stt_btn.setChecked(self._stt_is_target)
        self.stt_btn.blockSignals(False)
        if self._stt_is_target:
            self.stt_btn.setText("Stop Mic")
            self.stt_btn.setToolTip(stage_text or "Listening — click to stop Speak-to-Text (Ctrl+Alt+S)")
        else:
            self.stt_btn.setText("Speak")
            self.stt_btn.setToolTip("Speak-to-Text into AI Chat prompt (Ctrl+Alt+S)")
        self._apply_stt_btn_style(self._stt_active, self._stt_is_target)

    def _apply_stt_btn_style(self, active: bool, is_target: bool) -> None:
        if not hasattr(self, "stt_btn"):
            return
        from qt_app.ribbon_icons import get_ribbon_icon

        if active and is_target:
            danger = "#f87171" if self._is_dark else "#dc2626"
            bg = "#450a0a" if self._is_dark else "#fef2f2"
            self.stt_btn.setIcon(get_ribbon_icon("mic", 14, fg=danger, accent=self._accent, is_dark=self._is_dark))
            self.stt_btn.setStyleSheet(
                f"QPushButton {{ background: {bg}; color: {danger}; border: 1px solid {danger}; "
                f"border-radius: 4px; padding: 2px 8px; font-weight: 600; }}"
            )
        else:
            fg = "#e2e8f0" if self._is_dark else "#1e293b"
            self.stt_btn.setIcon(get_ribbon_icon("mic", 14, fg=fg, accent=self._accent, is_dark=self._is_dark))
            self.stt_btn.setStyleSheet("")

    def insert_dictated_text(self, text: str, auto_space: bool = True) -> None:
        """Insert finalized verbatim Speak-to-Text output at the chat input cursor."""
        raw = str(text or "").strip()
        if not raw:
            return
        cursor = self.input_edit.textCursor()
        pos = cursor.position()
        to_insert = raw
        if auto_space and pos > 0:
            doc_text = self.input_edit.toPlainText()
            if pos <= len(doc_text):
                prev_char = doc_text[pos - 1]
                if not prev_char.isspace() and raw[0] not in ".,!?;:)]}":
                    to_insert = " " + raw
        cursor.beginEditBlock()
        cursor.insertText(to_insert)
        cursor.endEditBlock()
        self.input_edit.setTextCursor(cursor)
        self.input_edit.ensureCursorVisible()

    def _apply_other_tabs_theme(self) -> None:
        """Apply light/dark contrast styling to the Other Tabs dropdown button and menu."""
        ac = QColor(self._accent)
        if not ac.isValid():
            ac = QColor("#5b21b6")
        accent_hex = ac.name()
        has_selected = bool(self.get_included_other_tab_keys())

        if self._is_dark:
            menu_bg = "#1e293b"
            menu_fg = "#e2e8f0"
            menu_border = "#334155"
            menu_sel_bg = _blend_hex("#1e293b", accent_hex, 0.35)
            menu_dis_fg = "#64748b"
            if has_selected:
                btn_bg = _blend_hex("#1e293b", accent_hex, 0.28)
                btn_border = _blend_hex("#475569", accent_hex, 0.65)
                btn_fg = "#f8fafc"
                btn_hover = _blend_hex("#1e293b", accent_hex, 0.40)
            else:
                btn_bg = "#1e293b"
                btn_border = "#475569"
                btn_fg = "#e2e8f0"
                btn_hover = "#334155"
        else:
            menu_bg = "#ffffff"
            menu_fg = "#0f172a"
            menu_border = "#cbd5e1"
            menu_sel_bg = _blend_hex("#ffffff", accent_hex, 0.16)
            menu_dis_fg = "#94a3b8"
            if has_selected:
                btn_bg = _blend_hex("#ffffff", accent_hex, 0.14)
                btn_border = _blend_hex("#cbd5e1", accent_hex, 0.55)
                btn_fg = "#0f172a"
                btn_hover = _blend_hex("#ffffff", accent_hex, 0.22)
            else:
                btn_bg = "#ffffff"
                btn_border = "#cbd5e1"
                btn_fg = "#0f172a"
                btn_hover = "#f1f5f9"

        weight = "600" if has_selected else "normal"
        self.other_tabs_btn.setStyleSheet(
            f"QToolButton {{ background: {btn_bg}; color: {btn_fg}; "
            f"border: 1px solid {btn_border}; border-radius: 4px; "
            f"padding: 2px 8px; font-size: 11px; font-weight: {weight}; }}"
            f"QToolButton:hover {{ background: {btn_hover}; }}"
            f"QToolButton::menu-indicator {{ image: none; }}"
        )
        self.other_tabs_menu.setStyleSheet(
            f"QMenu {{ background: {menu_bg}; color: {menu_fg}; border: 1px solid {menu_border}; padding: 4px; }}"
            f"QMenu::item {{ padding: 4px 10px; border-radius: 3px; }}"
            f"QMenu::item:selected {{ background: {menu_sel_bg}; color: {menu_fg}; }}"
            f"QMenu::item:disabled {{ color: {menu_dis_fg}; }}"
            f"QMenu::separator {{ height: 1px; background: {menu_border}; margin: 4px 6px; }}"
        )

    def _apply_sheet_ref_bar_theme(self) -> None:
        """Apply light/dark styling to the spreadsheet selection reference bar."""
        if self._is_dark:
            bar_bg = "#1e293b"
            bar_border = "#334155"
            lbl_fg = "#e2e8f0"
            btn_bg = "#334155"
            btn_fg = "#f1f5f9"
            btn_border = "#475569"
            btn_hover = "#475569"
        else:
            bar_bg = "#f1f5f9"
            bar_border = "#cbd5e1"
            lbl_fg = "#1e293b"
            btn_bg = "#ffffff"
            btn_fg = "#0f172a"
            btn_border = "#cbd5e1"
            btn_hover = "#e2e8f0"

        self.sheet_ref_bar.setStyleSheet(
            f"QWidget#sheetRefBar {{ border: 1px solid {bar_border}; border-radius: 4px; background: {bar_bg}; }}"
        )
        self.sheet_sel_info_label.setStyleSheet(
            f"color: {lbl_fg}; font-size: 11px; font-weight: 600; border: none; background: transparent;"
        )
        btn_style = (
            f"QPushButton {{ background: {btn_bg}; color: {btn_fg}; "
            f"border: 1px solid {btn_border}; border-radius: 4px; "
            f"padding: 2px 6px; font-size: 11px; }}"
            f"QPushButton:hover {{ background: {btn_hover}; }}"
        )
        self.sheet_insert_ref_btn.setStyleSheet(btn_style)
        self.sheet_populate_ref_btn.setStyleSheet(btn_style)

    def set_spreadsheet_selection(self, label: str, coord_ref: str = "") -> None:
        """Update the displayed active spreadsheet selection label and coordinate reference."""
        self._sheet_sel_label = (label or "A1").strip() or "A1"
        self._sheet_sel_coord_ref = (coord_ref or self._sheet_sel_label).strip() or self._sheet_sel_label
        self.sheet_sel_info_label.setText(f"Selection: {self._sheet_sel_label}")
        self.sheet_sel_info_label.setToolTip(f"Active spreadsheet selection: {self._sheet_sel_label}")
        self.sheet_insert_ref_btn.setToolTip(
            f"Insert '{self._sheet_sel_label}' into your chat prompt (does not edit the sheet)"
        )
        self.sheet_populate_ref_btn.setToolTip(
            f"Draft a prompt asking AI to fill or compute {self._sheet_sel_label} (editable before sending)"
        )

    def stage_spreadsheet_prompt(self, text: str, append_at_cursor: bool = False) -> None:
        """Stage a spreadsheet reference or template prompt into the chat input box."""
        snippet = text or ""
        if not snippet.strip():
            return
        self.show()
        self.raise_()
        if append_at_cursor:
            cursor = self.input_edit.textCursor()
            full_text = self.input_edit.toPlainText()
            start = min(cursor.position(), cursor.anchor())
            end = max(cursor.position(), cursor.anchor())
            before = full_text[:start]
            after = full_text[end:]
            token = snippet.strip()
            prefix = " " if before and not before[-1].isspace() else ""
            suffix = " " if after and not after[0].isspace() else ""
            cursor.insertText(f"{prefix}{token}")
            if suffix:
                end_pos = cursor.position()
                cursor.insertText(suffix)
                cursor.setPosition(end_pos)
            self.input_edit.setTextCursor(cursor)
            self.input_edit.setFocus()
        else:
            existing = self.input_edit.toPlainText()
            if not existing.strip():
                self.input_edit.setPlainText(snippet)
            elif existing.strip() == snippet.strip() or existing.startswith(snippet):
                pass
            else:
                self.input_edit.setPlainText(f"{existing.rstrip()}\n{snippet}")
            self.input_edit.setFocus()
            cursor = self.input_edit.textCursor()
            cursor.movePosition(QTextCursor.MoveOperation.End)
            self.input_edit.setTextCursor(cursor)
        if not self.include_doc_cb.isChecked():
            self.contextHint.emit("Enable Include Sheet to send cell contents with the reference.")
        self._schedule_context_refresh(10)

    def _on_insert_sheet_ref_clicked(self) -> None:
        """Insert the current spreadsheet selection reference at the input cursor."""
        label = self._sheet_sel_label
        coord = self._sheet_sel_coord_ref
        if not coord or label == coord or coord in label:
            ref_token = label
        else:
            ref_token = f"{label} ({coord})"
        self.stage_spreadsheet_prompt(ref_token, append_at_cursor=True)

    def _on_populate_sheet_ref_clicked(self) -> None:
        """Stage a prompt template asking AI to populate the current spreadsheet selection."""
        prompt = f"Please populate {self._sheet_sel_label} "
        self.stage_spreadsheet_prompt(prompt, append_at_cursor=False)

    def stage_quoted_selection(self, selected_text: str) -> None:
        """Format selected text as a markdown blockquote in the chat input box."""
        text = (selected_text or "").strip()
        if not text:
            return
        quoted = "\n".join(f"> {ln}" for ln in text.splitlines())
        existing = self.input_edit.toPlainText().rstrip()
        combined = f"{existing}\n\n{quoted}\n\n" if existing else f"{quoted}\n\n"
        self.input_edit.setPlainText(combined)
        self.input_edit.setFocus()
        cursor = self.input_edit.textCursor()
        cursor.movePosition(QTextCursor.MoveOperation.End)
        self.input_edit.setTextCursor(cursor)
        self._schedule_context_refresh(10)

    def run_context_action(self, action_name: str, prompt_template: str, selected_text: str) -> None:
        """Format and immediately dispatch a context-menu AI action for selected text."""
        sel = (selected_text or "").strip("\r\n")
        if not sel.strip():
            return
        tpl = (prompt_template or "").strip()
        if not tpl:
            self.stage_quoted_selection(sel)
            return
        if "{selection}" in tpl or "{text}" in tpl:
            formatted_prompt = tpl.replace("{selection}", sel).replace("{text}", sel)
        else:
            formatted_prompt = f"{tpl}\n\n{sel}"
        if self._is_generating:
            self.status_label.setText("Wait for current generation to finish")
            return
        if not self._provider_ready():
            return
        self.status_label.setText(f"Running: {action_name}")
        self._dispatch_message(formatted_prompt)

    def open_settings(self, tab_index: int = 0) -> None:
        """Open the AI settings dialog positioned at *tab_index*."""
        dlg = AISettingsQtDialog(self, self.settings, initial_tab=tab_index)
        dlg.settingsSaved.connect(self._on_settings_saved)
        dlg.exec()

    @property
    def _is_generating(self) -> bool:
        """Whether the currently viewed document + branch has an active generation job."""
        return (self._current_doc_key, self._active_branch_id) in self._active_jobs

    def has_any_active_job(self) -> bool:
        """Return True if any document/branch has a background generation job in flight."""
        return bool(self._active_jobs)

    def _current_job(self) -> Optional[_BranchJob]:
        return self._active_jobs.get((self._current_doc_key, self._active_branch_id))

    def _sync_generation_ui(self, explicit_status: Optional[str] = None) -> None:
        cur_job = self._current_job()
        self.send_btn.setText("Cancel" if cur_job is not None else "Send")
        if explicit_status is not None:
            self.status_label.setText(explicit_status)
        elif cur_job is not None:
            self.status_label.setText("Streaming…" if cur_job.first_chunk_reported else "Generating…")
        elif self._active_jobs:
            n = len(self._active_jobs)
            self.status_label.setText(f"{n} branch generating in background…" if n == 1 else f"{n} branches generating…")
        else:
            self.status_label.setText("Ready")

        if self._active_jobs:
            any_streaming = any(j.first_chunk_reported for j in self._active_jobs.values())
            msg = "AI Assistant: Streaming response..." if any_streaming else "AI Assistant: Generating response..."
            self._last_busy_emitted = True
            self.busyStateChanged.emit(True, msg)
        elif self._last_busy_emitted or explicit_status:
            self._last_busy_emitted = False
            final_note = explicit_status or "Ready"
            self.busyStateChanged.emit(False, f"AI Assistant: {final_note}")

    def _on_include_doc_toggled(self, checked: bool) -> None:
        self._schedule_context_refresh(10)

    def on_active_document_changed(self, doc_key: Optional[str], is_spreadsheet: bool = False) -> None:
        """Switch active document history and refresh sheet/doc context."""
        self._is_spreadsheet = bool(is_spreadsheet)
        self.include_doc_cb.setText("Include Sheet" if self._is_spreadsheet else "Include Document")
        self.sheet_ref_bar.setVisible(self._is_spreadsheet)
        if doc_key != self._current_doc_key:
            self._current_doc_key = doc_key
            self.last_request.clear()
            if doc_key:
                self._active_branch_id = self.history_manager.get_active_branch_id(doc_key)
                self._messages = list(
                    self.history_manager.get_history(doc_key, branch_id=self._active_branch_id)
                )
                pending = self._pending_notices.pop((doc_key, self._active_branch_id), [])
                if pending:
                    self._messages.extend(pending)
            else:
                self._active_branch_id = "b_main"
                self._messages = []
            cur_job = self._current_job()
            if cur_job is not None and cur_job.stream_msg not in self._messages:
                self._messages.append(cur_job.stream_msg)
            self._render_messages()
            self._refresh_branch_bar()
            self._sync_generation_ui()
        else:
            self._render_messages()
        self.refresh_open_tabs()
        self._schedule_context_refresh(10)

    def migrate_document_key(self, old_key: str, new_key: str) -> None:
        """Migrate persisted history and active state when an untitled tab is saved."""
        if not old_key or not new_key or old_key == new_key:
            return
        self.history_manager.migrate_document_history(old_key, new_key)
        was_current = (self._current_doc_key == old_key)
        if was_current:
            self._current_doc_key = new_key
        for key in list(self._active_jobs.keys()):
            d_key, b_id = key
            if d_key == old_key:
                job = self._active_jobs.pop(key)
                new_job_key = (new_key, b_id)
                job.doc_key = new_key
                job.key = new_job_key
                self._active_jobs[new_job_key] = job
        for key in list(self._pending_notices.keys()):
            d_key, b_id = key
            if d_key == old_key:
                notices = self._pending_notices.pop(key)
                self._pending_notices.setdefault((new_key, b_id), []).extend(notices)
        old_extra = self._extra_tabs_by_chat.pop(old_key, None)
        if old_extra:
            merged = list(self._extra_tabs_by_chat.get(new_key) or [])
            for k in old_extra:
                if k and k != new_key and k not in merged:
                    merged.append(k)
            if merged:
                self._extra_tabs_by_chat[new_key] = merged
        for chat_key in list(self._extra_tabs_by_chat.keys()):
            updated: List[str] = []
            seen_k: set = set()
            for k in self._extra_tabs_by_chat[chat_key]:
                mapped = new_key if k == old_key else k
                if mapped and mapped != chat_key and mapped not in seen_k:
                    seen_k.add(mapped)
                    updated.append(mapped)
            if updated:
                self._extra_tabs_by_chat[chat_key] = updated
            else:
                self._extra_tabs_by_chat.pop(chat_key, None)
        self.refresh_open_tabs()
        if was_current:
            self._refresh_branch_bar()
            self._schedule_context_refresh(10)

    def get_last_assistant_reply(self) -> str:
        """Return the latest non-empty assistant message content, or ``''``."""
        for msg in reversed(self._messages):
            if msg.role == "assistant" and (msg.content or "").strip():
                return msg.content
        return ""

    def cleanup(self) -> None:
        """Stop all running branch worker threads and close persistent CLI sessions."""
        jobs = list(self._active_jobs.values())
        had_jobs = bool(jobs)
        for job in jobs:
            try:
                job.cancel_event.set()
                job.worker.cancel()
            except Exception:
                pass
        for job in jobs:
            try:
                if job.worker.isRunning():
                    job.worker.wait(1500)
            except Exception:
                pass
        for w in list(self._completed_workers):
            try:
                if w.isRunning():
                    w.wait(500)
            except Exception:
                pass
        self._active_jobs.clear()
        self._pending_notices.clear()
        self._completed_workers.clear()
        if had_jobs:
            try:
                self._sync_generation_ui(explicit_status="Cancelled")
            except RuntimeError:
                pass
            try:
                self.busyStateChanged.emit(False, "")
            except RuntimeError:
                pass
        if isinstance(self.llm_client, CliClient):
            try:
                self.llm_client.close_session()
            except Exception:
                pass

    # --------------------------------------------------------- Header / Settings

    def _sync_header_selectors(self) -> None:
        prov = self.settings.provider
        if prov == "antigravity":
            prov = "agy"

        self.provider_combo.blockSignals(True)
        idx = self.provider_combo.findData(prov)
        self.provider_combo.setCurrentIndex(idx if idx >= 0 else 0)
        self.provider_combo.blockSignals(False)

        self.model_combo.blockSignals(True)
        self.model_combo.clear()
        if prov == "cli":
            self.model_combo.setEnabled(False)
            self.model_combo.setCurrentText("(CLI)")
        else:
            self.model_combo.setEnabled(True)
            models = _provider_models(self.settings, prov)
            self.model_combo.addItems(models)
            cur = self.settings.agy_model if prov == "agy" else self.settings.model
            if cur:
                self.model_combo.setCurrentText(cur)
            if self.model_combo.lineEdit() is not None:
                self.model_combo.lineEdit().setCursorPosition(0)
                self.model_combo.lineEdit().deselect()
        self.model_combo.blockSignals(False)

        self.harness_combo.blockSignals(True)
        self.harness_combo.clear()
        self.harness_combo.addItems(self.settings.get_harness_names())
        h_idx = self.harness_combo.findText(self.settings.active_harness)
        if h_idx >= 0:
            self.harness_combo.setCurrentIndex(h_idx)
        self.harness_combo.blockSignals(False)

    def _on_header_harness_changed(self, name: str) -> None:
        clean = (name or "").strip()
        if not clean:
            return
        prompt = self.settings.get_harness_prompt(clean)
        if prompt is None:
            return
        self.settings.active_harness = clean
        self.settings.system_prompt = prompt
        self.settings.save()
        self._schedule_context_refresh(10)
        self.status_label.setText(f"Assistant: {clean}")

    def _on_header_provider_changed(self) -> None:
        prov = str(self.provider_combo.currentData() or "agy")
        self.settings.provider = prov
        models = _provider_models(self.settings, prov)
        if prov == "agy" and self.settings.agy_model:
            self.settings.model = self.settings.agy_model
        elif models and self.settings.model not in models:
            self.settings.model = models[0]
        self.settings.save()
        self._init_llm_client()
        self._sync_header_selectors()

    def _on_header_model_changed(self, text: str) -> None:
        clean = (text or "").strip()
        if not clean or clean == "(CLI)":
            return
        prov = self.settings.provider
        if prov in ("agy", "antigravity"):
            self.settings.agy_model = clean
            self.settings.model = clean
        elif prov != "cli":
            self.settings.model = clean
        self.settings.save()
        if isinstance(self.llm_client, AgyClient):
            self.llm_client.model = clean

    def _open_settings(self) -> None:
        self.open_settings(0)

    def _on_settings_saved(self) -> None:
        self._init_llm_client()
        self._sync_header_selectors()
        self._schedule_context_refresh(10)
        self.status_label.setText("Settings saved")

    def _on_enter_toggle(self, checked: bool) -> None:
        self.input_edit.set_enter_sends(checked)

    # --------------------------------------------------------- Context & Tokens

    def _call_with_optional_comments(self, fn: Callable[..., Any]) -> Any:
        inc_comments = (
            bool(self.include_comments_cb.isChecked())
            if hasattr(self, "include_comments_cb")
            else True
        )
        try:
            sig = inspect.signature(fn)
            if len(sig.parameters) >= 1:
                return fn(inc_comments)
        except (TypeError, ValueError):
            pass
        return fn()

    def _read_doc_context(self) -> Tuple[Optional[str], str, str, bool]:
        if self._context_provider is None:
            return (self._current_doc_key, "", "", self._is_spreadsheet)
        try:
            res = self._call_with_optional_comments(self._context_provider)
            if isinstance(res, tuple) and len(res) == 4:
                return res
        except Exception:
            pass
        return (self._current_doc_key, "", "", self._is_spreadsheet)

    def _schedule_context_refresh(self, delay_ms: int = 120) -> None:
        self._ctx_timer.start(max(1, delay_ms))

    def _history_for_api(self) -> List[Dict[str, str]]:
        hist = [m for m in self._messages if m.role in ("user", "assistant") and (m.content or "").strip()]
        limit = self.settings.history_limit
        if limit > 0:
            hist = hist[-limit:]
        while hist and hist[0].role != "user":
            hist.pop(0)
        return [{"role": m.role, "content": m.content} for m in hist]

    def estimate_context_tokens(self) -> Dict[str, int]:
        def _tok(s: Optional[str]) -> int:
            return (len(s) + 3) // 4 if s else 0

        def _tok_from_len(n: int) -> int:
            chars = int(n or 0)
            return (chars + 3) // 4 if chars > 0 else 0

        system_tokens = _tok(self.settings.system_prompt)
        doc_tokens = 0
        if self.include_doc_cb.isChecked():
            if self._size_provider is not None:
                try:
                    _, doc_chars, _ = self._call_with_optional_comments(self._size_provider)
                    doc_tokens = _tok_from_len(doc_chars)
                except Exception:
                    doc_tokens = 0
            else:
                _, _, ctx_text, _ = self._read_doc_context()
                doc_tokens = _tok(ctx_text)

        if self.include_history_cb.isChecked():
            hist_msgs = self._history_for_api()
            history_tokens = sum(_tok(m.get("content", "")) for m in hist_msgs)
        else:
            history_tokens = 0

        att_tokens = 0
        img_count = 0
        for att in self._attachments:
            if att.get("type") == "image":
                img_count += 1
            else:
                att_tokens += _tok(att.get("content", ""))
        image_tokens = img_count * 258

        tabs_meta = self._cached_open_tabs
        if not tabs_meta and self._open_tabs_provider is not None:
            tabs_meta = self._query_open_tabs()
        meta_by_key = {t["key"]: t for t in tabs_meta if t.get("key")}
        sel_keys = self.get_included_other_tab_keys()
        other_tabs_tokens = sum(
            _tok_from_len(meta_by_key[k].get("char_count", 0))
            for k in sel_keys
            if k in meta_by_key
        )

        draft_tokens = _tok(self.input_edit.toPlainText())

        total = (
            system_tokens
            + doc_tokens
            + other_tabs_tokens
            + history_tokens
            + att_tokens
            + image_tokens
            + draft_tokens
        )
        return {
            "system": system_tokens,
            "doc": doc_tokens,
            "other_tabs": other_tabs_tokens,
            "other_tabs_count": len(sel_keys),
            "history": history_tokens,
            "attachments": att_tokens,
            "images": image_tokens,
            "draft": draft_tokens,
            "total": total,
        }

    def _refresh_context_meter(self) -> None:
        est = self.estimate_context_tokens()
        tok = est["total"]
        text = f"~{tok:,} tokens"
        if tok >= 100000:
            color = "#f87171" if self._is_dark else "#dc2626"
        elif tok >= 32000:
            color = "#fbbf24" if self._is_dark else "#d97706"
        else:
            color = "#94a3b8" if self._is_dark else "#64748b"
        self.token_meter_label.setText(text)
        self.token_meter_label.setStyleSheet(f"color: {color}; font-size: 11px;")
        doc_suffix = "" if self.include_doc_cb.isChecked() else " (off)"
        hist_suffix = "" if self.include_history_cb.isChecked() else " (off)"
        self.token_meter_label.setToolTip(
            f"System: ~{est['system']:,}\n"
            f"Active Document{doc_suffix}: ~{est['doc']:,}\n"
            f"Other Tabs ({est.get('other_tabs_count', 0)}): ~{est.get('other_tabs', 0):,}\n"
            f"History{hist_suffix}: ~{est['history']:,}\n"
            f"Attachments: ~{est['attachments']:,}\n"
            f"Images: ~{est['images']:,}\n"
            f"Draft: ~{est['draft']:,}\n"
            f"Total: ~{tok:,} tokens"
        )

    # --------------------------------------------------------- Attachments

    def _attach_files_dialog(self) -> None:
        paths, _ = QFileDialog.getOpenFileNames(
            self,
            "Attach File(s) or Image(s)",
            "",
            "All Supported (*.png *.jpg *.jpeg *.gif *.bmp *.webp *.txt *.md *.py *.json *.xml *.csv *.tsv *.html *.css *.js *.pdf *.docx *.xlsx);;"
            "Images (*.png *.jpg *.jpeg *.gif *.bmp *.webp);;"
            "Text & Code (*.txt *.md *.py *.json *.xml *.csv *.tsv *.html *.css *.js);;"
            "All Files (*.*)",
        )
        for p in paths:
            self.attach_from_path(p)

    def attach_from_path(self, file_path: str) -> bool:
        """Attach an image (via ``ImageProcessor``) or UTF-8 text/code file."""
        if not file_path or not os.path.isfile(file_path):
            return False
        p = Path(file_path)
        ext = p.suffix.lower()
        name = p.name

        if ext in _IMAGE_EXTS:
            if not PIL_AVAILABLE:
                QMessageBox.warning(self, "Images Unavailable", "Pillow (PIL) is required to attach images.")
                return False
            encoded = ImageProcessor.encode_image_to_base64(str(p), self.settings.image_max_size)
            if not encoded:
                QMessageBox.warning(self, "Attach Image", f"Could not encode image '{name}'.")
                return False
            self._attachments.append({
                "id": uuid.uuid4().hex[:10],
                "path": str(p),
                "name": name,
                "type": "image",
                "content": encoded,
                "raw_bytes": p.stat().st_size,
            })
            self._rebuild_attachment_pills()
            self._schedule_context_refresh(10)
            return True

        if ext in _DOC_EXTS:
            try:
                from markitdown import MarkItDown
                res = MarkItDown().convert(str(p))
                content = getattr(res, "text_content", None) or str(res or "")
            except Exception as exc:
                QMessageBox.warning(self, "Attach Document", f"Could not extract '{name}': {exc}")
                return False
        else:
            try:
                raw = p.read_bytes()
                if b"\x00" in raw[:8192]:
                    QMessageBox.warning(self, "Attach File", f"'{name}' appears to be a binary file.")
                    return False
                try:
                    content = raw.decode("utf-8")
                except UnicodeDecodeError:
                    content = raw.decode("latin-1")
            except Exception as exc:
                QMessageBox.warning(self, "Attach File", f"Could not read '{name}': {exc}")
                return False

        self._attachments.append({
            "id": uuid.uuid4().hex[:10],
            "path": str(p),
            "name": name,
            "type": "text",
            "content": content,
            "raw_bytes": p.stat().st_size,
        })
        self._rebuild_attachment_pills()
        self._schedule_context_refresh(10)
        return True

    def _rebuild_attachment_pills(self) -> None:
        while self.attachments_layout.count():
            item = self.attachments_layout.takeAt(0)
            w = item.widget()
            if w is not None:
                w.deleteLater()

        if not self._attachments:
            self.attachments_bar.setVisible(False)
            return

        self.attachments_bar.setVisible(True)
        pill_bg = "#1e293b" if self._is_dark else "#e2e8f0"
        pill_border = "#334155" if self._is_dark else "#cbd5e1"
        pill_fg = "#e2e8f0" if self._is_dark else "#1e293b"
        rm_fg = "#94a3b8" if self._is_dark else "#475569"
        rm_hover = "#f87171" if self._is_dark else "#dc2626"
        for att in self._attachments:
            att_id = att["id"]
            pill = QFrame(self.attachments_bar)
            pill.setFrameShape(QFrame.Shape.StyledPanel)
            pill.setStyleSheet(
                f"QFrame {{ background: {pill_bg}; border: 1px solid {pill_border}; border-radius: 10px; }}"
            )
            pl = QHBoxLayout(pill)
            pl.setContentsMargins(6, 2, 4, 2)
            pl.setSpacing(4)

            badge = "[IMG]" if att["type"] == "image" else "[FILE]"
            lbl = QLabel(f"{badge} {att['name']} ({_format_bytes(att['raw_bytes'])})", pill)
            lbl.setStyleSheet(f"border: none; background: transparent; font-size: 11px; color: {pill_fg};")
            pl.addWidget(lbl)

            rm_btn = QPushButton("✕", pill)
            rm_btn.setFixedSize(16, 16)
            rm_btn.setToolTip(f"Remove {att['name']}")
            rm_btn.setStyleSheet(
                f"QPushButton {{ border: none; padding: 0px; background: transparent; font-size: 10px; color: {rm_fg}; }}"
                f"QPushButton:hover {{ color: {rm_hover}; }}"
            )
            rm_btn.clicked.connect(lambda _checked=False, aid=att_id: self._remove_attachment(aid))
            pl.addWidget(rm_btn)

            self.attachments_layout.addWidget(pill)

        self.attachments_layout.addStretch(1)

    def _remove_attachment(self, att_id: str) -> None:
        self._attachments = [a for a in self._attachments if a.get("id") != att_id]
        self._rebuild_attachment_pills()
        self._schedule_context_refresh(10)

    # --------------------------------------------------------- Branching & Feed

    def _clear_feed(self) -> None:
        while self.feed_layout.count() > 1:
            item = self.feed_layout.takeAt(0)
            w = item.widget()
            if w is not None:
                w.hide()
                w.setParent(None)
                w.deleteLater()

    @staticmethod
    def _clean_messages_and_index(
        messages: List[ChatMessage], idx: int
    ) -> Tuple[List[ChatMessage], int]:
        """Return non-system messages and the mapped index corresponding to *idx*."""
        clean: List[ChatMessage] = []
        mapped_idx = 0
        for i, m in enumerate(messages):
            if i == idx:
                mapped_idx = len(clean)
            if m.role != "system":
                clean.append(m)
        if idx >= len(messages):
            mapped_idx = len(clean)
        return clean, mapped_idx

    def _turn_siblings_for_index(self, idx: int) -> List[str]:
        if not self._current_doc_key or idx < 0 or idx >= len(self._messages):
            return []
        if self._messages[idx].role == "system":
            return []
        clean_msgs, clean_idx = self._clean_messages_and_index(self._messages, idx)
        siblings = self.history_manager.get_turn_siblings(
            clean_idx,
            active_messages=clean_msgs,
            branch_id=self._active_branch_id,
            document_path=self._current_doc_key,
        )
        if siblings:
            return siblings
        # If the user edited the preceding prompt, divergence starts at user_idx.
        if self._messages[idx].role == "assistant":
            for k in range(clean_idx - 1, -1, -1):
                if clean_msgs[k].role == "user":
                    return self.history_manager.get_turn_siblings(
                        k,
                        active_messages=clean_msgs,
                        branch_id=self._active_branch_id,
                        document_path=self._current_doc_key,
                    )
        return []

    def _render_messages(self) -> None:
        self._clear_feed()
        self._stream_card = None

        cur_job = self._current_job()
        if not self._messages and cur_job is None:
            empty_lbl = QLabel(
                "Ask a question about the active document or spreadsheet, or attach files below.",
                self.feed_widget,
            )
            empty_lbl.setWordWrap(True)
            empty_color = "#94a3b8" if self._is_dark else "#64748b"
            empty_lbl.setStyleSheet(f"color: {empty_color}; padding: 12px;")
            self.feed_layout.insertWidget(0, empty_lbl)
            return

        if cur_job is not None and cur_job.stream_msg not in self._messages:
            self._messages.append(cur_job.stream_msg)

        for idx, msg in enumerate(self._messages):
            siblings = self._turn_siblings_for_index(idx) if msg.role == "assistant" else []
            is_streaming_card = (cur_job is not None) and (msg is cur_job.stream_msg)
            r_text = cur_job.reasoning_text if is_streaming_card else ""
            card = self._create_card(
                idx,
                msg,
                siblings=siblings,
                streaming=is_streaming_card,
                reasoning_text=r_text,
            )
            if is_streaming_card:
                self._stream_card = card
            self.feed_layout.insertWidget(self.feed_layout.count() - 1, card)

        self._sync_feed_width()
        self._pending_scroll_bottom = True
        self._scroll_settle_timer.start()
        QTimer.singleShot(0, self, self._scroll_to_bottom)

    def _create_card(
        self,
        idx: int,
        msg: ChatMessage,
        siblings: Optional[List[str]] = None,
        streaming: bool = False,
        reasoning_text: str = "",
    ) -> _MessageCard:
        card = _MessageCard(
            msg_index=idx,
            message=msg,
            siblings=siblings,
            active_branch_id=self._active_branch_id,
            is_spreadsheet=self._is_spreadsheet,
            streaming=streaming,
            reasoning_text=reasoning_text,
            dark=self._is_dark,
            accent=self._accent,
            parent=self.feed_widget,
        )
        card.copyRequested.connect(self._copy_text)
        owner = (self._current_doc_key, self._active_branch_id)

        def guarded(signal):
            def apply(*args):
                live = self.live_target() if hasattr(self, "live_target") else self._current_doc_key
                if live and owner == (live, self._active_branch_id) and live == self._current_doc_key:
                    signal.emit(*args)
            return apply

        card.suggestRequested.connect(guarded(self.suggestTrackChangesRequested))
        card.insertRequested.connect(guarded(self.insertAtCursorRequested))
        card.applyCommentsRequested.connect(guarded(self.applyCommentActionsRequested))
        card.applySheetRequested.connect(guarded(self.applySheetPatchRequested))
        card.switchBranchRequested.connect(self._switch_branch)
        card.forkRequested.connect(self._fork_and_regenerate)
        card.deleteRequested.connect(self._delete_message)
        return card

    def _sync_feed_width(self) -> None:
        vp_w = self.scroll_area.viewport().width()
        if vp_w > 0:
            self.feed_widget.setMaximumWidth(max(120, vp_w - 4))

    def _clear_pending_scroll_bottom(self) -> None:
        self._pending_scroll_bottom = False
        self._scroll_settle_timer.stop()

    def _on_feed_range_changed(self, _min_val: int, max_val: int) -> None:
        if not self._pending_scroll_bottom:
            return
        bar = self.scroll_area.verticalScrollBar()
        if bar is not None:
            bar.setValue(max_val)
        self._scroll_settle_timer.start()

    def _scroll_to_bottom(self) -> None:
        self._sync_feed_width()
        for i in range(self.feed_layout.count()):
            item = self.feed_layout.itemAt(i)
            w = item.widget() if item is not None else None
            if isinstance(w, _MessageCard):
                w.body_label.sync_height()
        self.feed_layout.activate()
        self.feed_widget.adjustSize()
        bar = self.scroll_area.verticalScrollBar()
        if bar is not None:
            bar.setValue(bar.maximum())

    def _copy_text(self, text: str) -> None:
        cb = QApplication.clipboard()
        if cb is not None:
            cb.setText(text or "")
            self.status_label.setText("Copied to clipboard")

    def _refresh_branch_bar(self) -> None:
        if not self._current_doc_key:
            self.branch_bar.setVisible(False)
            return
        active_id, branches = self.history_manager.list_branches(self._current_doc_key)
        self._active_branch_id = active_id
        if len(branches) <= 1:
            self.branch_bar.setVisible(False)
            return

        self.branch_combo.blockSignals(True)
        self.branch_combo.clear()
        for b in branches:
            bid = b["id"]
            running_tag = " (generating…)" if (self._current_doc_key, bid) in self._active_jobs else ""
            self.branch_combo.addItem(
                f"{b['name']} ({b.get('message_count', 0)}){running_tag}",
                userData=bid,
            )
        idx = self.branch_combo.findData(active_id)
        if idx >= 0:
            self.branch_combo.setCurrentIndex(idx)
        self.branch_combo.blockSignals(False)
        self.delete_branch_btn.setEnabled(len(branches) > 1)
        self.branch_bar.setVisible(True)

    def _on_branch_combo_changed(self) -> None:
        target_id = self.branch_combo.currentData()
        if target_id and target_id != self._active_branch_id:
            self._switch_branch(str(target_id))

    def _switch_branch(self, branch_id: str) -> None:
        if not branch_id or branch_id == self._active_branch_id:
            return
        if self._current_doc_key:
            self._messages = list(self.history_manager.switch_branch(branch_id, self._current_doc_key))
            self._active_branch_id = self.history_manager.get_active_branch_id(self._current_doc_key)
            pending = self._pending_notices.pop((self._current_doc_key, self._active_branch_id), [])
            if pending:
                self._messages.extend(pending)
        else:
            self._active_branch_id = branch_id
        cur_job = self._current_job()
        if cur_job is not None and cur_job.stream_msg not in self._messages:
            self._messages.append(cur_job.stream_msg)
        self._render_messages()
        self._refresh_branch_bar()
        self._sync_generation_ui()
        self._schedule_context_refresh(10)

    def _on_new_chat(self) -> None:
        if self._current_doc_key and (self._messages or self._is_generating):
            persisted = self.history_manager.get_history(
                self._current_doc_key, branch_id=self._active_branch_id
            )
            new_id = self.history_manager.create_fork(
                0,
                source_branch_id=self._active_branch_id,
                source_messages=persisted,
                document_path=self._current_doc_key,
            )
            self._active_branch_id = new_id
            self._messages = []
        else:
            self._messages = []
        self._render_messages()
        self._refresh_branch_bar()
        self._sync_generation_ui(explicit_status="Started new chat branch" if not self._active_jobs else None)
        self._schedule_context_refresh(10)

    def _is_headless_window(self) -> bool:
        try:
            win = self.window()
            return bool(getattr(win, "_headless", False))
        except Exception:
            return False

    def clear_current_branch(self, confirm: bool = True) -> bool:
        """Clear all messages (and stop any running job) in the active chat branch."""
        if confirm and self._messages and not self._is_headless_window():
            ans = QMessageBox.question(
                self,
                "Clear Chat",
                "Clear all messages in the current chat branch?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No,
            )
            if ans != QMessageBox.StandardButton.Yes:
                return False

        job_key = (self._current_doc_key, self._active_branch_id)
        if job_key in self._active_jobs:
            self._stop_generation(job_key)
        self._pending_notices.pop(job_key, None)

        if self._current_doc_key:
            self.history_manager.clear_branch(
                branch_id=self._active_branch_id,
                document_path=self._current_doc_key,
            )
        self._messages = []
        self._render_messages()
        self._refresh_branch_bar()
        self._sync_generation_ui(explicit_status="Cleared current chat" if not self._active_jobs else None)
        self._schedule_context_refresh(10)
        return True

    def _on_clear_chat(self, _checked: bool = False) -> None:
        self.clear_current_branch(confirm=True)

    def rename_current_branch(self, new_name: Optional[str] = None) -> bool:
        """Rename the currently active branch."""
        if not self._current_doc_key:
            return False
        _, branches = self.history_manager.list_branches(self._current_doc_key)
        cur_name = next((b["name"] for b in branches if b["id"] == self._active_branch_id), "")
        if new_name is None:
            entered, ok = QInputDialog.getText(
                self,
                "Rename Branch",
                "Enter new name for this branch:",
                text=cur_name,
            )
            if not ok:
                return False
            new_name = entered
        ok = self.history_manager.rename_branch(
            self._active_branch_id, new_name, document_path=self._current_doc_key
        )
        if ok:
            self._refresh_branch_bar()
            self.status_label.setText(f"Renamed branch to '{new_name.strip()}'")
        return ok

    def _on_rename_branch(self, _checked: bool = False) -> None:
        self.rename_current_branch(None)

    def delete_current_branch(self, confirm: bool = True) -> bool:
        """Delete the active branch (unless it is the only branch) and switch cleanly."""
        if not self._current_doc_key:
            return False
        _, branches = self.history_manager.list_branches(self._current_doc_key)
        if len(branches) <= 1:
            return False

        target_bid = self._active_branch_id
        cur_name = next((b["name"] for b in branches if b["id"] == target_bid), target_bid)
        if confirm and not self._is_headless_window():
            ans = QMessageBox.question(
                self,
                "Delete Branch",
                f"Delete branch '{cur_name}' and its messages?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No,
            )
            if ans != QMessageBox.StandardButton.Yes:
                return False

        job_key = (self._current_doc_key, target_bid)
        if job_key in self._active_jobs:
            self._stop_generation(job_key)
        self._pending_notices.pop(job_key, None)

        new_active = self.history_manager.delete_branch(target_bid, document_path=self._current_doc_key)
        if not new_active:
            return False
        self._active_branch_id = new_active
        self._messages = list(
            self.history_manager.get_history(self._current_doc_key, branch_id=new_active)
        )
        cur_job = self._current_job()
        if cur_job is not None and cur_job.stream_msg not in self._messages:
            self._messages.append(cur_job.stream_msg)
        self._render_messages()
        self._refresh_branch_bar()
        self._sync_generation_ui(explicit_status=f"Deleted branch '{cur_name}'" if not self._active_jobs else None)
        self._schedule_context_refresh(10)
        return True

    def _on_delete_branch(self, _checked: bool = False) -> None:
        self.delete_current_branch(confirm=True)

    def _delete_message(self, idx: int) -> None:
        if self._is_generating or idx < 0 or idx >= len(self._messages):
            return
        self._messages.pop(idx)
        if self._current_doc_key:
            clean_msgs = [m for m in self._messages if m.role != "system"]
            self.history_manager.save_history(
                clean_msgs, self._current_doc_key, branch_id=self._active_branch_id
            )
        self._render_messages()
        self._refresh_branch_bar()
        self._schedule_context_refresh(10)

    def _fork_and_regenerate(self, idx: int) -> None:
        if self._is_generating or idx < 0 or idx >= len(self._messages):
            return
        user_idx = idx if self._messages[idx].role == "user" else None
        if user_idx is None:
            for k in range(idx - 1, -1, -1):
                if self._messages[k].role == "user":
                    user_idx = k
                    break
        if user_idx is None:
            user_idx = idx

        orig_msg = self._messages[user_idx]
        dlg = _ForkPromptDialog(orig_msg.content or "", parent=self)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return
        new_prompt, branch_name = dlg.result_values()
        if not new_prompt and not orig_msg.images:
            return

        if self._current_doc_key:
            clean_msgs, clean_user_idx = self._clean_messages_and_index(self._messages, user_idx)
            new_branch_id = self.history_manager.create_fork(
                clean_user_idx,
                branch_name=branch_name,
                source_branch_id=self._active_branch_id,
                source_messages=clean_msgs,
                document_path=self._current_doc_key,
            )
        else:
            new_branch_id = f"b_{uuid.uuid4().hex[:8]}"

        self._active_branch_id = new_branch_id
        self._messages = [m for m in self._messages[:user_idx] if m.role != "system"]
        self._refresh_branch_bar()
        self._render_messages()
        self._dispatch_message(new_prompt, images=list(orig_msg.images or []))

    # --------------------------------------------------------- Sending / Streaming

    def _provider_ready(self) -> bool:
        self._init_llm_client()
        if self.llm_client is not None and self.settings.is_configured():
            return True
        QMessageBox.warning(
            self,
            "AI Provider Not Configured",
            "Please configure your AI provider / API key in Settings before sending.",
        )
        self._open_settings()
        return False

    def _on_send_or_cancel(self) -> None:
        if self._is_generating:
            self._stop_generation()
            return
        text = self.input_edit.toPlainText().strip()
        if not text and not self._attachments:
            return
        if not self._provider_ready():
            return
        if self._is_generating or self.llm_client is None:
            return

        attachments = list(self._attachments)
        self.input_edit.clear()
        self._attachments.clear()
        self._rebuild_attachment_pills()
        self._dispatch_message(text, attachments=attachments)

    def _dispatch_message(
        self,
        message: str,
        images: Optional[List[str]] = None,
        attachments: Optional[List[Dict[str, Any]]] = None,
    ) -> None:
        if self._is_generating or self.llm_client is None:
            if message:
                self.input_edit.setPlainText(message)
            if attachments is not None:
                self._attachments = list(attachments or [])
                self._rebuild_attachment_pills()
            return

        api_history = self._history_for_api() if self.include_history_cb.isChecked() else []
        msg_images: List[str] = list(images) if images else []
        prompt_parts: List[str] = []

        owner = (self._current_doc_key, self._active_branch_id)
        refs = self.get_included_other_tab_keys()
        sources = ([owner[0]] if self.include_doc_cb.isChecked() and owner[0] else []) + refs
        limit = 0
        ref_names, coverage = [], []
        try:
            for key in sources:
                active = key == owner[0]
                provider = self._context_provider if active else self._tab_context_provider
                args = () if active else (key,)
                options = dict(query=message, revisions=self.revisions_cb.isChecked(), limit=limit)
                if not any(p.kind == inspect.Parameter.VAR_KEYWORD for p in inspect.signature(provider).parameters.values()):
                    options = {}
                source, title, content, sheet = provider(*args, self.include_comments_cb.isChecked(), **options)
                if source != key:
                    raise RuntimeError("The selected tab changed. Please retry.")
                role = "Only edit target" if active else "Read-only reference"
                name = title or "Untitled"
                kind = "Workbook" if sheet else "Document"
                prompt_parts.append(f"[{role} {kind}: {name}]\n{content}\n[End {kind}]\n\n")
                coverage.append(f"{name} ~{(len(content)+3)//4:,} tokens\n{content.partition(chr(10))[0]}")
                if not active:
                    ref_names.append(name)
            if owner != (self._current_doc_key, self._active_branch_id):
                raise RuntimeError("The active chat changed. Please retry.")
        except Exception as exc:
            QMessageBox.warning(self, "Context unavailable", f"Message was not sent.\n{exc}")
            self.input_edit.setPlainText(message)
            self._attachments = list(attachments or [])
            self._rebuild_attachment_pills()
            return

        display_msg = message
        if attachments:
            names = ", ".join(a["name"] for a in attachments)
            display_msg = f"{message}\n[Attached: {names}]" if message else f"[Attached: {names}]"
            for att in attachments:
                if att["type"] == "image":
                    msg_images.append(att["content"])
                else:
                    prompt_parts.append(f"\n[Attached File: {att['name']}]\n{att['content']}\n[End File]\n")

        if ref_names:
            ref_line = f"[Referenced Tabs: {', '.join(ref_names)}]"
            display_msg = f"{display_msg}\n{ref_line}" if display_msg else ref_line

        prompt_parts.append(message)
        api_history.append({"role": "user", "content": "".join(prompt_parts)})
        chars = len(self.settings.system_prompt or "") + sum(len(m["content"]) for m in api_history)
        self.last_request.setText(f"Last input ~{(chars+3)//4:,} tokens")
        self.last_request.setToolTip("Estimated text only, including history and system prompt.\n" + "\n".join(coverage))

        doc_key = self._current_doc_key
        branch_id = self._active_branch_id
        job_key = (doc_key, branch_id)

        user_msg = ChatMessage(role="user", content=display_msg, images=list(msg_images))
        self._messages.append(user_msg)
        if doc_key:
            self.history_manager.add_message(user_msg, doc_key, branch_id=branch_id)

        prov = self.settings.provider
        active_model = self.settings.agy_model if prov in ("agy", "antigravity") else self.settings.model
        stream_kwargs: Dict[str, Any] = {
            "system_prompt": self.settings.system_prompt,
            "max_tokens": self.settings.max_tokens,
            "temperature": self.settings.temperature,
            "top_p": self.settings.top_p,
            "top_k": self.settings.top_k,
            "images": msg_images or None,
            "model": active_model,
        }

        cancel_event = threading.Event()
        stream_msg = ChatMessage(role="assistant", content="")
        worker = AIStreamWorker(
            client=self.llm_client,
            messages=api_history,
            stream_kwargs=stream_kwargs,
            cancel_event=cancel_event,
            parent=self,
        )
        job = _BranchJob(
            key=job_key,
            doc_key=doc_key,
            branch_id=branch_id,
            worker=worker,
            cancel_event=cancel_event,
            stream_msg=stream_msg,
            client=self.llm_client,
        )
        self._active_jobs[job_key] = job
        self._messages.append(stream_msg)
        self._render_messages()
        self._refresh_branch_bar()
        self._sync_generation_ui()

        worker.chunkReceived.connect(lambda c, j=job, w=worker: self._on_job_chunk(j.key, w, c))
        worker.reasoningReceived.connect(lambda r, j=job, w=worker: self._on_job_reasoning(j.key, w, r))
        worker.finishedMeta.connect(lambda txt, meta, j=job, w=worker: self._on_job_finished(j.key, w, txt, meta))
        worker.errorOccurred.connect(lambda err, j=job, w=worker: self._on_job_error(j.key, w, err))
        worker.finished.connect(lambda w=worker: self._cleanup_worker_instance(w))
        worker.start()

    def _on_job_reasoning(self, job_key: Tuple[Optional[str], str], worker: AIStreamWorker, chunk: str) -> None:
        job = self._active_jobs.get(job_key)
        if job is None or job.worker is not worker or job.cancel_event.is_set():
            return
        job.reasoning_text += chunk
        if not job.first_chunk_reported:
            job.first_chunk_reported = True
            if job_key == (self._current_doc_key, self._active_branch_id):
                self._sync_generation_ui("Thinking…")
            else:
                self._sync_generation_ui()
        if (
            self._stream_card is not None
            and job_key == (self._current_doc_key, self._active_branch_id)
        ):
            self._stream_card.set_content(job.stream_text, streaming=True, reasoning_text=job.reasoning_text)
            self._scroll_to_bottom()

    def _on_job_chunk(self, job_key: Tuple[Optional[str], str], worker: AIStreamWorker, chunk: str) -> None:
        job = self._active_jobs.get(job_key)
        if job is None or job.worker is not worker or job.cancel_event.is_set():
            return
        if not job.first_chunk_reported:
            job.first_chunk_reported = True
            self._sync_generation_ui()
        job.stream_text += chunk
        job.stream_msg.content = job.stream_text
        if (
            self._stream_card is not None
            and job_key == (self._current_doc_key, self._active_branch_id)
        ):
            self._stream_card.set_content(job.stream_text, streaming=True, reasoning_text=job.reasoning_text)
            self._scroll_to_bottom()

    def _finalize_job(
        self,
        job_key: Tuple[Optional[str], str],
        worker: Optional[AIStreamWorker],
        status_text: str,
        meta: Optional[Dict[str, Any]] = None,
        error_msg: Optional[str] = None,
    ) -> None:
        job = self._active_jobs.get(job_key)
        if job is None or (worker is not None and job.worker is not worker):
            return
        self._active_jobs.pop(job_key, None)

        is_current_view = (job_key == (self._current_doc_key, self._active_branch_id))
        if is_current_view:
            self._stream_card = None

        final_text = job.stream_text
        notice_msg: Optional[ChatMessage] = None

        if error_msg:
            if is_current_view and job.stream_msg in self._messages and not final_text.strip():
                self._messages.remove(job.stream_msg)
            notice_msg = ChatMessage(role="system", content=f"Error: {error_msg}")
        elif final_text.strip():
            job.stream_msg.content = final_text
            if job.doc_key:
                self.history_manager.add_message(
                    job.stream_msg, job.doc_key, branch_id=job.branch_id
                )
            if status_text != "Stopped":
                self.assistantReplyCompleted.emit(final_text)
        else:
            if is_current_view and job.stream_msg in self._messages:
                self._messages.remove(job.stream_msg)
            if status_text != "Stopped":
                m = meta or {}
                reason_chars = int(m.get("reasoning_chars") or len(job.reasoning_text or ""))
                finish_reason = str(m.get("finish_reason") or "").strip()
                if finish_reason == "length" and reason_chars > 0:
                    notice = (
                        "Model exhausted its max_tokens budget during reasoning before producing a final answer "
                        "(finish_reason=length). Increase Max Tokens in AI Settings or retry."
                    )
                elif reason_chars > 0:
                    notice = (
                        f"Model completed reasoning ({reason_chars} chars) without returning final answer text "
                        f"(finish_reason={finish_reason or 'unknown'}). Please retry."
                    )
                else:
                    notice = "Model returned an empty response. Please retry or check provider/model settings."
                notice_msg = ChatMessage(role="system", content=notice)

        if notice_msg is not None:
            if is_current_view:
                self._messages.append(notice_msg)
            elif job.doc_key:
                self._pending_notices.setdefault(job_key, []).append(notice_msg)

        if is_current_view:
            self._render_messages()
        self._refresh_branch_bar()

        if is_current_view:
            explicit = status_text if not self._active_jobs else None
        elif not self._active_jobs and final_text.strip():
            explicit = f"Background reply ready ({status_text})"
        elif not self._active_jobs:
            explicit = status_text
        else:
            explicit = None
        self._sync_generation_ui(explicit_status=explicit)
        self._schedule_context_refresh(10)

    def _on_job_finished(
        self,
        job_key: Tuple[Optional[str], str],
        worker: AIStreamWorker,
        full_text: str,
        meta: Dict[str, Any],
    ) -> None:
        job = self._active_jobs.get(job_key)
        if job is not None and job.worker is worker and full_text and not job.stream_text:
            job.stream_text = full_text
            job.stream_msg.content = full_text
        self._finalize_job(job_key, worker, "Ready", meta=meta)

    def _on_job_error(self, job_key: Tuple[Optional[str], str], worker: AIStreamWorker, err_msg: str) -> None:
        self._finalize_job(job_key, worker, "Error", error_msg=err_msg)

    def _stop_generation(self, job_key: Optional[Tuple[Optional[str], str]] = None) -> None:
        target_key = job_key or (self._current_doc_key, self._active_branch_id)
        job = self._active_jobs.get(target_key)
        if job is None:
            return
        job.cancel_event.set()
        job.worker.cancel()
        if isinstance(job.client, CliClient):
            client = job.client
            threading.Thread(target=client.close_session, daemon=True).start()
        self._completed_workers.append(job.worker)
        self._finalize_job(target_key, job.worker, "Stopped")

    def _cleanup_worker_instance(self, worker: AIStreamWorker) -> None:
        if worker in self._completed_workers:
            try:
                self._completed_workers.remove(worker)
            except ValueError:
                pass
        worker.deleteLater()

    def closeEvent(self, event) -> None:
        super().closeEvent(event)
