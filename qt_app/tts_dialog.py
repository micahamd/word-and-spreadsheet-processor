"""PySide6 Dictation Properties & Voice Cloning (.npz) configuration dialog."""

from __future__ import annotations

from dataclasses import asdict
from datetime import datetime
from pathlib import Path
import shutil
import threading
from typing import Any, Callable, Dict, Optional

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QDoubleSpinBox,
    QFileDialog,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QRadioButton,
    QSlider,
    QSpinBox,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

try:
    from tts_manager import (
        DEFAULT_PRESET_VOICES,
        LANGUAGE_SAMPLES,
        REVERB_TTS_AVAILABLE,
        SOUNDDEVICE_AVAILABLE,
        SOUNDFILE_AVAILABLE,
        SUPPORTED_LANGUAGES,
        SUPPORTED_VARIANTS,
        VARIANT_LABELS,
        VOICES_DIR,
        WHISPER_AVAILABLE,
        ReverbTTSManager,
        TTSSettings,
        _sanitize_voice_id,
        format_preset_label,
        get_audio_duration,
        get_tts_manager,
        language_to_label,
        label_to_language,
        label_to_variant,
        variant_to_label,
    )

    TTS_MANAGER_AVAILABLE = True
except Exception as _tts_imp_err:  # pragma: no cover - guarded fallback
    TTS_MANAGER_AVAILABLE = False
    _TTS_IMPORT_ERROR = str(_tts_imp_err)
    REVERB_TTS_AVAILABLE = False
    SOUNDDEVICE_AVAILABLE = False
    SOUNDFILE_AVAILABLE = False
    WHISPER_AVAILABLE = False
    SUPPORTED_VARIANTS = ("int8", "int4", "fp16", "fp32")
    VARIANT_LABELS = {
        "int8": "int8 (307 MB — Recommended)",
        "int4": "int4 (191 MB — Compact)",
        "fp16": "fp16 (594 MB — Half Precision)",
        "fp32": "fp32 (1.19 GB — Full Precision)",
    }
    SUPPORTED_LANGUAGES = {"en": "English"}
    LANGUAGE_SAMPLES = {"en": "Hello! This is local dictation powered by Reverb text to speech."}
    DEFAULT_PRESET_VOICES = ("en_female_narrator",)
    VOICES_DIR = Path.home() / ".markitdown_tts" / "voices"
    TTSSettings = None  # type: ignore[assignment,misc]
    ReverbTTSManager = None  # type: ignore[assignment,misc]

    def get_tts_manager() -> Any:
        return None

    def get_audio_duration(_p: str) -> Optional[float]:
        return None

    def format_preset_label(voice_name: str) -> str:
        return voice_name

    def variant_to_label(variant: str) -> str:
        return VARIANT_LABELS.get(variant, variant)

    def label_to_variant(label: str) -> str:
        for code, lbl in VARIANT_LABELS.items():
            if label in (code, lbl):
                return code
        return "int8"

    def language_to_label(code: str) -> str:
        return f"{SUPPORTED_LANGUAGES.get(code, code)} ({code})"

    def label_to_language(label: str) -> str:
        return "en"

    def _sanitize_voice_id(name: str) -> str:
        return "".join(ch if ch.isalnum() or ch in "_-" else "_" for ch in (name or "custom").lower()).strip("_-") or "custom"


class DictationPropertiesQtDialog(QDialog):
    """Qt dialog for configuring Reverb-TTS variant, voice, .npz cloning, speed, and device."""

    settingsSaved = Signal(object)
    _statusSignal = Signal(str)
    _speakingSignal = Signal(bool)
    _trainFinishedSignal = Signal(object, str)
    _modelLoadedSignal = Signal(bool, str)
    _recordProgressSignal = Signal(float)
    _recordFinishedSignal = Signal(str, str)
    _transcribeFinishedSignal = Signal(str, str)

    def __init__(
        self,
        parent: Optional[QWidget] = None,
        manager: Optional[Any] = None,
        on_save: Optional[Callable[[Any], None]] = None,
    ):
        super().__init__(parent)
        self.setWindowTitle("Dictation Properties — Reverb-TTS")
        self.resize(680, 660)
        self.setMinimumSize(580, 560)

        self.manager = manager if manager is not None else (get_tts_manager() if TTS_MANAGER_AVAILABLE else None)
        self.on_save = on_save
        self.result: Optional[Any] = None
        self._saved_committed = False
        self._busy_training = False
        self._loading_model = False
        self._busy_transcribing = False
        self._recording = False
        self._record_cancel: Optional[threading.Event] = None
        self._record_abort: Optional[threading.Event] = None
        self._closing = False

        self._initial_snapshot: Dict[str, Any] = {}
        if self.manager is not None and hasattr(self.manager, "settings"):
            with self.manager._settings_lock:
                self.manager.settings.normalize()
                self._initial_snapshot = {
                    k: v for k, v in asdict(self.manager.settings).items() if k != "custom_voices"
                }

        self._statusSignal.connect(self._on_status_ui)
        self._speakingSignal.connect(self._on_speaking_ui)
        self._trainFinishedSignal.connect(self._on_train_finished_ui)
        self._modelLoadedSignal.connect(self._on_model_loaded_ui)
        self._recordProgressSignal.connect(self._on_record_progress_ui)
        self._recordFinishedSignal.connect(self._on_record_finished_ui)
        self._transcribeFinishedSignal.connect(self._on_transcribe_finished_ui)

        self._build_ui()
        self._load_settings_into_ui()

        if self.manager is not None:
            self.manager.add_status_listener(self._emit_status_threadsafe)
            self.manager.add_state_listener(self._emit_speaking_threadsafe)

    def _manager_is_speaking(self) -> bool:
        if self.manager is None:
            return False
        attr = getattr(self.manager, "is_speaking", False)
        try:
            return bool(attr() if callable(attr) else attr)
        except Exception:
            return False

    def _manager_is_loading(self) -> bool:
        if self.manager is None:
            return False
        attr = getattr(self.manager, "is_loading", False)
        try:
            return bool(attr() if callable(attr) else attr)
        except Exception:
            return False

    # ------------------------------------------------------------------ Thread-safe bridges

    def _emit_status_threadsafe(self, msg: str) -> None:
        if self._closing:
            return
        try:
            self._statusSignal.emit(str(msg))
        except RuntimeError:
            pass

    def _emit_speaking_threadsafe(self, speaking: bool) -> None:
        if self._closing:
            return
        try:
            self._speakingSignal.emit(bool(speaking))
        except RuntimeError:
            pass

    def _on_status_ui(self, msg: str) -> None:
        self._status_lbl.setText(msg)
        self._refresh_engine_badge()

    def _on_speaking_ui(self, speaking: bool) -> None:
        self._test_btn.setEnabled((not speaking) and self.manager is not None)
        self._stop_btn.setEnabled(speaking and self.manager is not None)
        self._refresh_engine_badge()

    def _refresh_engine_badge(self) -> None:
        if not hasattr(self, "_engine_badge"):
            return
        is_dark = self.palette().color(self.backgroundRole()).lightness() < 128
        if not REVERB_TTS_AVAILABLE:
            text = "reverb-tts missing"
            bg, fg, border = ("#451a1a", "#fca5a5", "#7f1d1d") if is_dark else ("#fef2f2", "#b91c1c", "#fecaca")
        elif self._loading_model or self._manager_is_loading():
            text = "Loading model..."
            bg, fg, border = ("#422006", "#fde68a", "#854d0e") if is_dark else ("#fffbeb", "#b45309", "#fde68a")
        elif self._manager_is_speaking():
            text = "Speaking..."
            bg, fg, border = ("#052e16", "#86efac", "#166534") if is_dark else ("#f0fdf4", "#15803d", "#bbf7d0")
        else:
            info = getattr(self.manager, "loaded_info", None) if self.manager is not None else None
            if info is not None:
                text = f"{info[0]} · {str(info[1]).upper()}"
                bg, fg, border = ("#052e16", "#86efac", "#166534") if is_dark else ("#f0fdf4", "#15803d", "#bbf7d0")
            else:
                variant = str(self._variant_cb.currentData() or "int8") if hasattr(self, "_variant_cb") else "int8"
                text = f"{variant} · Standby"
                bg, fg, border = ("#1e293b", "#cbd5e1", "#334155") if is_dark else ("#f1f5f9", "#475569", "#cbd5e1")

        self._engine_badge.setText(text)
        self._engine_badge.setStyleSheet(
            f"QLabel {{ background-color: {bg}; color: {fg}; border: 1px solid {border}; "
            "border-radius: 10px; padding: 3px 10px; font-size: 11px; font-weight: 600; }}"
        )

    # ------------------------------------------------------------------ UI Construction

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(14, 12, 14, 12)
        root.setSpacing(10)

        # Header banner
        header_row = QHBoxLayout()
        header_row.setSpacing(10)
        banner = QLabel(
            "<b>Local Neural Dictation (Reverb-TTS)</b> — Select model precision, speaker voice, "
            "cloned .npz profile, speed, and compute device.",
            self,
        )
        banner.setWordWrap(True)
        header_row.addWidget(banner, 1)

        self._engine_badge = QLabel("Standby", self)
        self._engine_badge.setAlignment(Qt.AlignmentFlag.AlignCenter)
        header_row.addWidget(self._engine_badge, 0, Qt.AlignmentFlag.AlignTop)
        root.addLayout(header_row)

        is_dark = self.palette().color(self.backgroundRole()).lightness() < 128
        if not TTS_MANAGER_AVAILABLE:
            warn = QLabel(f"TTS engine unavailable: {_TTS_IMPORT_ERROR}", self)
            err_col = "#f87171" if is_dark else "#dc2626"
            warn.setStyleSheet(f"color: {err_col}; font-weight: 600;")
            warn.setWordWrap(True)
            root.addWidget(warn)
        elif not REVERB_TTS_AVAILABLE:
            warn = QLabel(
                "Note: 'reverb-tts' package is not installed yet. Settings can still be edited and saved.",
                self,
            )
            warn_col = "#fbbf24" if is_dark else "#d97706"
            warn.setStyleSheet(f"color: {warn_col};")
            warn.setWordWrap(True)
            root.addWidget(warn)

        self._tabs = QTabWidget(self)
        self._tabs.addTab(self._build_general_tab(), "Dictation && Voice")
        self._tabs.addTab(self._build_cloning_tab(), "Voice Cloning (.npz)")
        root.addWidget(self._tabs, 1)

        # Status + Action Buttons
        self._status_lbl = QLabel("Ready", self)
        self._status_lbl.setWordWrap(True)
        root.addWidget(self._status_lbl)

        btn_row = QHBoxLayout()
        self._reset_btn = QPushButton("Reset Defaults", self)
        self._reset_btn.clicked.connect(self._reset_defaults)
        btn_row.addWidget(self._reset_btn)

        btn_row.addStretch(1)

        self._cancel_btn = QPushButton("Cancel", self)
        self._cancel_btn.clicked.connect(self.reject)
        btn_row.addWidget(self._cancel_btn)

        self._save_btn = QPushButton("Save && Apply", self)
        self._save_btn.setObjectName("PrimaryButton")
        self._save_btn.setDefault(True)
        self._save_btn.clicked.connect(self._save_and_close)
        btn_row.addWidget(self._save_btn)

        root.addLayout(btn_row)

    def _build_general_tab(self) -> QWidget:
        tab = QWidget(self)
        lay = QVBoxLayout(tab)
        lay.setContentsMargins(10, 10, 10, 10)
        lay.setSpacing(10)

        # Model & Device Group
        grp_engine = QGroupBox("Model & Hardware", tab)
        eng_form = QFormLayout(grp_engine)
        eng_form.setSpacing(8)

        self._variant_cb = QComboBox(grp_engine)
        for code in SUPPORTED_VARIANTS:
            self._variant_cb.addItem(variant_to_label(code), code)
        self._variant_cb.currentIndexChanged.connect(lambda _idx: self._refresh_engine_badge())
        eng_form.addRow("Model Variant:", self._variant_cb)

        dev_row = QHBoxLayout()
        self._device_cb = QComboBox(grp_engine)
        for dev, label in (("auto", "Auto (CUDA if available, else CPU)"), ("cuda", "CUDA (GPU)"), ("cpu", "CPU")):
            self._device_cb.addItem(label, dev)
        dev_row.addWidget(self._device_cb, 1)

        self._load_model_btn = QPushButton("Load / Refresh Model", grp_engine)
        self._load_model_btn.setToolTip("Download or reload the selected Reverb-TTS model variant now")
        self._load_model_btn.setEnabled(bool(TTS_MANAGER_AVAILABLE and REVERB_TTS_AVAILABLE and self.manager is not None))
        self._load_model_btn.clicked.connect(self._load_or_refresh_model)
        dev_row.addWidget(self._load_model_btn)
        eng_form.addRow("Compute Device:", dev_row)

        self._lang_cb = QComboBox(grp_engine)
        for code in SUPPORTED_LANGUAGES:
            self._lang_cb.addItem(language_to_label(code), code)
        self._lang_cb.currentIndexChanged.connect(self._on_language_changed)
        eng_form.addRow("Language:", self._lang_cb)

        lay.addWidget(grp_engine)

        # Voice Selection Group
        grp_voice = QGroupBox("Voice Selection", tab)
        v_form = QFormLayout(grp_voice)
        v_form.setSpacing(8)

        mode_row = QHBoxLayout()
        self._preset_radio = QRadioButton("Preset Speaker", grp_voice)
        self._custom_radio = QRadioButton("Custom Cloned Voice (.npz)", grp_voice)
        self._custom_radio.toggled.connect(self._on_voice_mode_toggled)
        mode_row.addWidget(self._preset_radio)
        mode_row.addWidget(self._custom_radio)
        mode_row.addStretch(1)
        v_form.addRow("Voice Mode:", mode_row)

        self._preset_cb = QComboBox(grp_voice)
        self._add_windows_voices()
        presets = self.manager.list_preset_voices() if self.manager is not None else list(DEFAULT_PRESET_VOICES)
        for p in presets:
            self._preset_cb.addItem(format_preset_label(p), p)
        v_form.addRow("Preset Voice:", self._preset_cb)
        self._preset_cb.currentIndexChanged.connect(self._on_voice_mode_toggled)
        self._engine_group = grp_engine

        custom_row = QHBoxLayout()
        self._custom_cb = QComboBox(grp_voice)
        custom_row.addWidget(self._custom_cb, 1)

        self._import_npz_btn = QPushButton("Browse .npz...", grp_voice)
        self._import_npz_btn.setToolTip("Select an existing Reverb-TTS .npz cloned voice file")
        self._import_npz_btn.clicked.connect(self._import_npz_file)
        custom_row.addWidget(self._import_npz_btn)
        v_form.addRow("Cloned Voice (.npz):", custom_row)

        lay.addWidget(grp_voice)

        # Speech Parameters Group
        grp_params = QGroupBox("Speech Parameters", tab)
        p_form = QFormLayout(grp_params)
        p_form.setSpacing(8)

        speed_row = QHBoxLayout()
        self._speed_slider = QSlider(Qt.Orientation.Horizontal, grp_params)
        self._speed_slider.setRange(60, 180)
        self._speed_slider.setSingleStep(5)
        self._speed_spin = QDoubleSpinBox(grp_params)
        self._speed_spin.setRange(0.60, 1.80)
        self._speed_spin.setSingleStep(0.05)
        self._speed_spin.setDecimals(2)
        self._speed_spin.setSuffix("x")
        def _sync_slider_to_spin(v: int) -> None:
            self._speed_spin.blockSignals(True)
            try:
                self._speed_spin.setValue(v / 100.0)
            finally:
                self._speed_spin.blockSignals(False)

        def _sync_spin_to_slider(v: float) -> None:
            self._speed_slider.blockSignals(True)
            try:
                self._speed_slider.setValue(round(v * 100))
            finally:
                self._speed_slider.blockSignals(False)

        self._speed_slider.valueChanged.connect(_sync_slider_to_spin)
        self._speed_spin.valueChanged.connect(_sync_spin_to_slider)
        speed_row.addWidget(self._speed_slider, 1)
        speed_row.addWidget(self._speed_spin)
        p_form.addRow("Speech Speed:", speed_row)

        adv_row = QHBoxLayout()
        self._pace_cb = QComboBox(grp_params)
        self._pace_cb.addItem("Speech (Conversational)", "speech")
        self._pace_cb.addItem("Recording (Measured)", "recording")
        adv_row.addWidget(self._pace_cb)

        adv_row.addWidget(QLabel("Steps:", grp_params))
        self._steps_spin = QSpinBox(grp_params)
        self._steps_spin.setRange(4, 16)
        adv_row.addWidget(self._steps_spin)

        adv_row.addWidget(QLabel("Seed:", grp_params))
        self._seed_edit = QLineEdit(grp_params)
        self._seed_edit.setFixedWidth(72)
        self._seed_edit.setPlaceholderText("Auto")
        self._seed_edit.setToolTip("Optional integer seed for reproducible speech; leave blank for random variation.")
        adv_row.addWidget(self._seed_edit)
        adv_row.addStretch(1)
        p_form.addRow("Pace & Quality:", adv_row)

        chunk_row = QHBoxLayout()
        chunk_row.addWidget(QLabel("Chunk Length:", grp_params))
        self._chunk_spin = QSpinBox(grp_params)
        self._chunk_spin.setRange(100, 2000)
        self._chunk_spin.setSingleStep(40)
        self._chunk_spin.setSuffix(" chars")
        self._chunk_spin.setToolTip("Maximum characters synthesized per streaming audio chunk.")
        chunk_row.addWidget(self._chunk_spin)

        chunk_row.addWidget(QLabel("Max Input:", grp_params))
        self._max_input_spin = QSpinBox(grp_params)
        self._max_input_spin.setRange(0, 100000)
        self._max_input_spin.setSingleStep(500)
        self._max_input_spin.setSpecialValueText("Unlimited")
        self._max_input_spin.setToolTip("Maximum total characters to dictate per request (0 = Unlimited).")
        chunk_row.addWidget(self._max_input_spin)
        chunk_row.addStretch(1)
        p_form.addRow("Chunking:", chunk_row)

        self._skip_code_chk = QCheckBox("Skip fenced code blocks while reading documents", grp_params)
        self._auto_read_ai_chk = QCheckBox("Automatically read AI replies aloud", grp_params)
        p_form.addRow("", self._skip_code_chk)
        p_form.addRow("", self._auto_read_ai_chk)

        lay.addWidget(grp_params)

        # Audition Group
        grp_test = QGroupBox("Audition", tab)
        t_row = QHBoxLayout(grp_test)
        self._test_edit = QLineEdit(LANGUAGE_SAMPLES.get("en", ""), grp_test)
        self._test_btn = QPushButton("Test Voice", grp_test)
        self._test_btn.clicked.connect(self._test_voice)
        self._stop_btn = QPushButton("Stop", grp_test)
        self._stop_btn.setEnabled(self._manager_is_speaking())
        self._stop_btn.clicked.connect(self._stop_voice)
        t_row.addWidget(self._test_edit, 1)
        t_row.addWidget(self._test_btn)
        t_row.addWidget(self._stop_btn)
        lay.addWidget(grp_test)

        lay.addStretch(1)
        return tab

    def _build_cloning_tab(self) -> QWidget:
        tab = QWidget(self)
        lay = QVBoxLayout(tab)
        lay.setContentsMargins(10, 10, 10, 10)
        lay.setSpacing(10)

        # Existing custom voices
        grp_saved = QGroupBox("Saved Cloned Voices (.npz)", tab)
        s_lay = QVBoxLayout(grp_saved)
        self._voices_list = QListWidget(grp_saved)
        self._voices_list.setMinimumHeight(110)
        self._voices_list.itemDoubleClicked.connect(self._activate_selected_custom_voice)
        s_lay.addWidget(self._voices_list)

        s_btns = QHBoxLayout()
        self._use_selected_btn = QPushButton("Set Active", grp_saved)
        self._use_selected_btn.clicked.connect(self._activate_selected_custom_voice)
        self._test_custom_btn = QPushButton("Test Selected", grp_saved)
        self._test_custom_btn.clicked.connect(self._test_selected_custom_voice)
        self._del_custom_btn = QPushButton("Delete Selected", grp_saved)
        self._del_custom_btn.clicked.connect(self._delete_selected_custom_voice)
        s_btns.addWidget(self._use_selected_btn)
        s_btns.addWidget(self._test_custom_btn)
        s_btns.addWidget(self._del_custom_btn)
        s_btns.addStretch(1)
        s_lay.addLayout(s_btns)
        lay.addWidget(grp_saved)

        # Train new custom voice from audio
        grp_train = QGroupBox("Encode New Voice Clone (.npz) from Reference Audio", tab)
        t_form = QFormLayout(grp_train)
        t_form.setSpacing(8)

        self._clone_name_edit = QLineEdit(grp_train)
        self._clone_name_edit.setPlaceholderText("e.g., My Narrator Voice")
        t_form.addRow("Voice Name:", self._clone_name_edit)

        aud_row = QHBoxLayout()
        self._clone_audio_edit = QLineEdit(grp_train)
        self._clone_audio_edit.setPlaceholderText("Select 3–10 second clean speech WAV/MP3/FLAC/M4A...")
        self._clone_audio_edit.textChanged.connect(self._update_audio_duration_hint)
        btn_browse_aud = QPushButton("Browse Audio...", grp_train)
        btn_browse_aud.clicked.connect(self._browse_reference_audio)
        self._record_btn = QPushButton("Record 8s (Mic)", grp_train)
        if TTS_MANAGER_AVAILABLE and SOUNDDEVICE_AVAILABLE and SOUNDFILE_AVAILABLE and self.manager is not None:
            self._record_btn.setToolTip("Record 3–8 seconds of microphone speech directly for zero-shot voice cloning")
        else:
            self._record_btn.setEnabled(False)
            self._record_btn.setToolTip("Requires sounddevice and soundfile")
        self._record_btn.clicked.connect(self._toggle_record_mic)
        aud_row.addWidget(self._clone_audio_edit, 1)
        aud_row.addWidget(btn_browse_aud)
        aud_row.addWidget(self._record_btn)
        t_form.addRow("Reference Audio:", aud_row)

        self._audio_info_lbl = QLabel("Recommended: 3–10 seconds of clean single-speaker speech.", grp_train)
        self._audio_info_lbl.setWordWrap(True)
        t_form.addRow("", self._audio_info_lbl)

        self._clone_lang_cb = QComboBox(grp_train)
        for code in SUPPORTED_LANGUAGES:
            self._clone_lang_cb.addItem(language_to_label(code), code)
        t_form.addRow("Audio Language:", self._clone_lang_cb)

        self._clone_transcript = QPlainTextEdit(grp_train)
        self._clone_transcript.setPlaceholderText("Enter the verbatim spoken transcript matching the audio clip...")
        self._clone_transcript.setFixedHeight(74)
        t_form.addRow("Transcript:", self._clone_transcript)

        clone_btns = QHBoxLayout()
        self._auto_tx_btn = QPushButton("Auto-Transcribe (Whisper)", grp_train)
        self._auto_tx_btn.setEnabled(bool(TTS_MANAGER_AVAILABLE and WHISPER_AVAILABLE and self.manager is not None))
        if not (TTS_MANAGER_AVAILABLE and WHISPER_AVAILABLE):
            self._auto_tx_btn.setToolTip("Requires local Whisper (openai-whisper) package")
        else:
            self._auto_tx_btn.setToolTip("Transcribe the selected reference audio using local Whisper")
        self._auto_tx_btn.clicked.connect(self._auto_transcribe_audio)
        clone_btns.addWidget(self._auto_tx_btn)
        clone_btns.addStretch(1)

        self._train_btn = QPushButton("Encode && Save .npz Voice", grp_train)
        self._train_btn.clicked.connect(self._train_custom_voice)
        clone_btns.addWidget(self._train_btn)
        t_form.addRow("", clone_btns)

        lay.addWidget(grp_train)
        lay.addStretch(1)
        return tab

    # ------------------------------------------------------------------ Load / Collect Settings

    def _load_settings_into_ui(self) -> None:
        if self.manager is not None:
            s = self.manager.settings
        elif TTSSettings is not None:
            s = TTSSettings.load()
        else:
            return

        idx_v = self._variant_cb.findData(s.variant)
        if idx_v >= 0:
            self._variant_cb.setCurrentIndex(idx_v)

        idx_d = self._device_cb.findData(s.device)
        if idx_d >= 0:
            self._device_cb.setCurrentIndex(idx_d)

        idx_l = self._lang_cb.findData(s.language)
        if idx_l >= 0:
            self._lang_cb.setCurrentIndex(idx_l)

        idx_p = self._preset_cb.findData(s.voice_id)
        if idx_p >= 0:
            self._preset_cb.setCurrentIndex(idx_p)

        self._speed_spin.setValue(float(s.speed))
        idx_pace = self._pace_cb.findData(s.pace)
        if idx_pace >= 0:
            self._pace_cb.setCurrentIndex(idx_pace)
        self._steps_spin.setValue(int(s.steps))
        self._seed_edit.setText("" if getattr(s, "seed", None) is None else str(s.seed))
        self._chunk_spin.setValue(int(getattr(s, "max_chars_per_chunk", 320)))
        self._max_input_spin.setValue(int(getattr(s, "max_input_chars", 0)))
        self._skip_code_chk.setChecked(bool(s.skip_code_blocks))
        self._auto_read_ai_chk.setChecked(bool(s.auto_read_ai_replies))

        self._refresh_custom_voices_ui(selected_id=s.voice_id if s.voice_type == "custom" else None)

        if s.voice_type == "custom" and self._custom_cb.count() > 0:
            self._custom_radio.setChecked(True)
        else:
            self._preset_radio.setChecked(True)
        self._on_voice_mode_toggled()
        speaking = self._manager_is_speaking()
        self._test_btn.setEnabled((not speaking) and self.manager is not None)
        self._stop_btn.setEnabled(speaking and self.manager is not None)
        self._refresh_engine_badge()

    def _refresh_custom_voices_ui(self, selected_id: Optional[str] = None) -> None:
        self._custom_cb.clear()
        self._voices_list.clear()
        if self.manager is None:
            return

        customs = list(self.manager.settings.custom_voices)
        for rec in customs:
            vid = str(rec.get("id") or "")
            name = str(rec.get("name") or vid)
            npz = str(rec.get("npz_file") or "")
            lang = str(rec.get("language") or "en")
            label = f"{name} [{lang}] ({npz})"
            self._custom_cb.addItem(label, vid)

            item = QListWidgetItem(label)
            item.setData(Qt.ItemDataRole.UserRole, vid)
            self._voices_list.addItem(item)

        if selected_id:
            idx = self._custom_cb.findData(selected_id)
            if idx >= 0:
                self._custom_cb.setCurrentIndex(idx)

    def _collect_settings(self) -> Any:
        if TTSSettings is None:
            return None
        seed_raw = self._seed_edit.text().strip()
        seed_val: Optional[int] = None
        if seed_raw:
            try:
                seed_val = int(seed_raw)
            except ValueError as exc:
                raise ValueError("Seed must be an integer or left blank.") from exc

        current_customs = [dict(v) for v in self.manager.settings.custom_voices] if self.manager is not None else []
        is_custom = self._custom_radio.isChecked() and self._custom_cb.count() > 0
        voice_type = "custom" if is_custom else "preset"
        voice_id = (
            str(self._custom_cb.currentData() or "")
            if is_custom
            else str(self._preset_cb.currentData() or "en_female_narrator")
        )
        base_steps = int(self._steps_spin.value())
        settings_obj = TTSSettings(
            variant=str(self._variant_cb.currentData() or "int8"),
            device=str(self._device_cb.currentData() or "auto"),
            voice_type=voice_type,
            voice_id=voice_id or "en_female_narrator",
            language=str(self._lang_cb.currentData() or "en"),
            speed=float(self._speed_spin.value()),
            pace=str(self._pace_cb.currentData() or "speech"),
            steps=base_steps,
            seed=seed_val,
            max_chars_per_chunk=int(self._chunk_spin.value()),
            max_input_chars=int(self._max_input_spin.value()),
            skip_code_blocks=bool(self._skip_code_chk.isChecked()),
            auto_read_ai_replies=bool(self._auto_read_ai_chk.isChecked()),
            custom_voices=current_customs,
        )
        settings_obj.normalize()
        return settings_obj

    def _apply_to_manager(self) -> Any:
        try:
            new_settings = self._collect_settings()
        except ValueError as exc:
            QMessageBox.warning(self, "Invalid Parameter", str(exc))
            return None
        if new_settings is None:
            return None
        if self.manager is not None:
            with self.manager._settings_lock:
                new_settings.custom_voices = [dict(v) for v in self.manager.settings.custom_voices]
                new_settings.normalize()
                self.manager.settings = new_settings
                new_settings.save(self.manager.settings_file)
        else:
            new_settings.save()
        return new_settings

    # ------------------------------------------------------------------ Actions

    def _add_windows_voices(self):
        from PySide6.QtTextToSpeech import QTextToSpeech
        if "sapi" in QTextToSpeech.availableEngines():
            engine = QTextToSpeech("sapi")
            for voice in engine.availableVoices():
                self._preset_cb.addItem(f"Windows · {voice.name()} (instant)", "windows:" + voice.name())

    def _on_voice_mode_toggled(self) -> None:
        is_custom = self._custom_radio.isChecked()
        native = not is_custom and str(self._preset_cb.currentData()).startswith("windows:")
        self._engine_group.setEnabled(not native)
        for option in (self._steps_spin, self._seed_edit, self._pace_cb):
            option.setEnabled(not native)
        self._preset_cb.setEnabled(not is_custom)
        self._custom_cb.setEnabled(is_custom and self._custom_cb.count() > 0)

    def _on_language_changed(self) -> None:
        code = str(self._lang_cb.currentData() or "en")
        cur = self._test_edit.text().strip()
        if not cur or cur in LANGUAGE_SAMPLES.values():
            self._test_edit.setText(LANGUAGE_SAMPLES.get(code, LANGUAGE_SAMPLES.get("en", "")))

    def _import_npz_file(self) -> None:
        if self.manager is None:
            return
        fp, _ = QFileDialog.getOpenFileName(
            self,
            "Select Cloned Voice Codec (.npz)",
            str(self.manager.voices_dir if self.manager.voices_dir.exists() else Path.home()),
            "NumPy Voice Files (*.npz);;All Files (*.*)",
        )
        if not fp:
            return
        src = Path(fp)
        if not src.is_file():
            return

        voices_dir = Path(self.manager.voices_dir)
        voices_dir.mkdir(parents=True, exist_ok=True)
        vid = _sanitize_voice_id(src.stem)
        dest_name = f"{vid}.npz"
        dest_path = (voices_dir / dest_name).resolve()

        try:
            if src.resolve() != dest_path:
                shutil.copy2(src, dest_path)
        except Exception as exc:
            QMessageBox.critical(self, "Import Failed", f"Could not copy .npz file:\n{exc}")
            return

        lang = str(self._lang_cb.currentData() or "en")
        record = {
            "id": vid,
            "name": src.stem.replace("_", " ").title(),
            "language": lang if lang in SUPPORTED_LANGUAGES else "en",
            "transcript": "",
            "npz_file": dest_name,
            "source_audio": str(src),
            "duration_sec": 0.0,
            "created_at": datetime.utcnow().isoformat(timespec="seconds"),
        }
        with self.manager._settings_lock:
            self.manager.settings.add_or_update_custom_voice(record)
            self.manager.settings.voice_type = "custom"
            self.manager.settings.voice_id = vid
            self.manager.settings.save(self.manager.settings_file)

        self._refresh_custom_voices_ui(selected_id=vid)
        self._custom_radio.setChecked(True)
        self._on_voice_mode_toggled()
        self._status_lbl.setText(f"Loaded custom .npz voice '{record['name']}' ({dest_name}).")

    def _load_or_refresh_model(self) -> None:
        if self.manager is None or not TTS_MANAGER_AVAILABLE or not REVERB_TTS_AVAILABLE:
            return
        if self._loading_model or self._manager_is_loading():
            return
        if self._apply_to_manager() is None:
            return

        self._loading_model = True
        self._load_model_btn.setEnabled(False)
        self._status_lbl.setText("Loading Reverb-TTS model...")
        self._refresh_engine_badge()

        def _worker() -> None:
            ok = False
            msg = ""
            try:
                self.manager.ensure_model_loaded(force_reload=True)
                ok = True
                info = getattr(self.manager, "loaded_info", None)
                if info is not None:
                    msg = f"Loaded Reverb-TTS model ({info[0]} on {str(info[1]).upper()})."
                else:
                    msg = "Reverb-TTS model loaded."
            except Exception as exc:
                ok = False
                msg = str(exc)
            if not self._closing:
                try:
                    self._modelLoadedSignal.emit(ok, msg)
                except RuntimeError:
                    pass

        threading.Thread(target=_worker, daemon=True).start()

    def _on_model_loaded_ui(self, ok: bool, msg: str) -> None:
        self._loading_model = False
        if self._closing:
            return
        self._load_model_btn.setEnabled(bool(TTS_MANAGER_AVAILABLE and REVERB_TTS_AVAILABLE and self.manager is not None))
        if self.manager is not None:
            cur_vid = self._preset_cb.currentData()
            self._preset_cb.blockSignals(True)
            try:
                self._preset_cb.clear()
                self._add_windows_voices()
                for p in self.manager.list_preset_voices():
                    self._preset_cb.addItem(format_preset_label(p), p)
                if cur_vid:
                    idx = self._preset_cb.findData(cur_vid)
                    if idx >= 0:
                        self._preset_cb.setCurrentIndex(idx)
            finally:
                self._preset_cb.blockSignals(False)
        self._status_lbl.setText(msg if ok else f"Model load failed: {msg}")
        self._refresh_engine_badge()
        if not ok:
            QMessageBox.warning(self, "Model Load Error", msg)

    def _browse_reference_audio(self) -> None:
        fp, _ = QFileDialog.getOpenFileName(
            self,
            "Select Reference Speech Audio (3–10 seconds)",
            str(Path.home()),
            "Audio Files (*.wav *.mp3 *.flac *.ogg *.m4a);;All Files (*.*)",
        )
        if fp:
            self._clone_audio_edit.setText(fp)
            if not self._clone_name_edit.text().strip():
                self._clone_name_edit.setText(Path(fp).stem.replace("_", " ").title())

    def _update_audio_duration_hint(self) -> None:
        if not hasattr(self, "_audio_info_lbl"):
            return
        path = self._clone_audio_edit.text().strip()
        is_dark = self.palette().color(self.backgroundRole()).lightness() < 128
        muted_col = "#9ca3af" if is_dark else "#6b7280"
        if not path:
            self._audio_info_lbl.setText("Recommended: 3–10 seconds of clean single-speaker speech.")
            self._audio_info_lbl.setStyleSheet(f"color: {muted_col};")
            return
        dur = get_audio_duration(path)
        if dur is None:
            self._audio_info_lbl.setText("Ready (duration will be verified during encoding).")
            self._audio_info_lbl.setStyleSheet(f"color: {muted_col};")
        elif dur < 2.5:
            err_col = "#f87171" if is_dark else "#dc2626"
            self._audio_info_lbl.setText(f"Duration: {dur:.1f}s (Too short — 3 to 10s works best).")
            self._audio_info_lbl.setStyleSheet(f"color: {err_col};")
        elif dur > 15.0:
            warn_col = "#fbbf24" if is_dark else "#d97706"
            self._audio_info_lbl.setText(f"Duration: {dur:.1f}s (>15s can degrade voice similarity).")
            self._audio_info_lbl.setStyleSheet(f"color: {warn_col};")
        else:
            ok_col = "#4ade80" if is_dark else "#059669"
            self._audio_info_lbl.setText(f"Duration: {dur:.1f}s (Optimal 3–10s range).")
            self._audio_info_lbl.setStyleSheet(f"color: {ok_col};")

    def _toggle_record_mic(self) -> None:
        if self.manager is None:
            return
        if self._recording:
            if self._record_cancel is not None:
                self._record_cancel.set()
            return
        if not (TTS_MANAGER_AVAILABLE and SOUNDDEVICE_AVAILABLE and SOUNDFILE_AVAILABLE):
            QMessageBox.warning(
                self,
                "Microphone Unavailable",
                "Recording requires 'sounddevice' and 'soundfile'.",
            )
            return

        self._recording = True
        self._record_cancel = threading.Event()
        self._record_abort = threading.Event()
        rec_cancel = self._record_cancel
        rec_abort = self._record_abort
        self._record_btn.setText("Stop Recording")
        self._status_lbl.setText("Recording microphone reference (speak clearly for 3–8 seconds)...")

        def _prog(elapsed: float) -> None:
            if not self._closing and not rec_abort.is_set():
                try:
                    self._recordProgressSignal.emit(float(elapsed))
                except RuntimeError:
                    pass

        def _worker() -> None:
            saved_path = ""
            err = ""
            try:
                wav_path = self.manager.record_microphone_sample(
                    duration_sec=8.0,
                    cancel_event=rec_cancel,
                    abort_event=rec_abort,
                    progress_cb=_prog,
                )
                if wav_path is not None:
                    saved_path = str(wav_path)
            except Exception as exc:
                err = str(exc)
            if not self._closing:
                try:
                    self._recordFinishedSignal.emit("" if rec_abort.is_set() else saved_path, "" if rec_abort.is_set() else err)
                except RuntimeError:
                    pass

        threading.Thread(target=_worker, daemon=True).start()

    def _on_record_progress_ui(self, elapsed: float) -> None:
        if self._closing or not self._recording:
            return
        self._record_btn.setText(f"Stop Recording ({elapsed:.1f}s)")

    def _on_record_finished_ui(self, saved_path: str, err: str) -> None:
        self._recording = False
        self._record_cancel = None
        self._record_abort = None
        if self._closing:
            return
        self._record_btn.setText("Record 8s (Mic)")
        if err:
            self._status_lbl.setText(f"Recording failed: {err}")
            QMessageBox.critical(self, "Recording Error", err)
        elif saved_path:
            self._clone_audio_edit.setText(saved_path)
            if not self._clone_name_edit.text().strip():
                self._clone_name_edit.setText("My Voice")
            self._status_lbl.setText(f"Captured microphone clip: {Path(saved_path).name}")

    def _auto_transcribe_audio(self) -> None:
        if self.manager is None or self._busy_transcribing:
            return
        if not (TTS_MANAGER_AVAILABLE and WHISPER_AVAILABLE):
            QMessageBox.warning(
                self,
                "Whisper Unavailable",
                "Auto-transcription requires local Whisper ('openai-whisper').",
            )
            return
        audio_path = self._clone_audio_edit.text().strip()
        if not audio_path or not Path(audio_path).is_file():
            QMessageBox.warning(self, "No Audio", "Please choose or record a reference audio file first.")
            return

        lang = str(self._clone_lang_cb.currentData() or "en")
        self._busy_transcribing = True
        self._auto_tx_btn.setEnabled(False)
        self._status_lbl.setText("Transcribing reference audio with local Whisper...")

        def _worker() -> None:
            transcript = ""
            err = ""
            try:
                transcript = self.manager.transcribe_audio_whisper(audio_path, language=lang)
            except Exception as exc:
                err = str(exc)
            if not self._closing:
                try:
                    self._transcribeFinishedSignal.emit(transcript, err)
                except RuntimeError:
                    pass

        threading.Thread(target=_worker, daemon=True).start()

    def _on_transcribe_finished_ui(self, transcript: str, err: str) -> None:
        self._busy_transcribing = False
        if self._closing:
            return
        self._auto_tx_btn.setEnabled(bool(TTS_MANAGER_AVAILABLE and WHISPER_AVAILABLE and self.manager is not None))
        if err:
            self._status_lbl.setText("Transcription failed.")
            QMessageBox.critical(self, "Transcription Error", err)
        else:
            self._clone_transcript.setPlainText(transcript)
            self._status_lbl.setText("Transcript filled automatically.")

    def _train_custom_voice(self) -> None:
        if self.manager is None or self._busy_training:
            return
        name = self._clone_name_edit.text().strip()
        audio_path = self._clone_audio_edit.text().strip()
        transcript = self._clone_transcript.toPlainText().strip()
        lang = str(self._clone_lang_cb.currentData() or "en")

        if not name or not audio_path or not transcript:
            QMessageBox.warning(
                self,
                "Missing Information",
                "Please provide a voice name, reference audio file, and verbatim transcript.",
            )
            return

        if self._apply_to_manager() is None:
            return
        self._busy_training = True
        self._train_btn.setEnabled(False)
        self._status_lbl.setText(f"Encoding custom voice '{name}'...")

        def _worker() -> None:
            rec = None
            err = ""
            try:
                rec = self.manager.train_custom_voice(
                    name=name,
                    audio_path=audio_path,
                    transcript=transcript,
                    language=lang,
                    set_active=True,
                )
            except Exception as exc:
                err = str(exc)
                if self.manager is not None and hasattr(self.manager, "_emit_status"):
                    try:
                        self.manager._emit_status(f"TTS error: {err}")
                    except Exception:
                        pass
            if not self._closing:
                try:
                    self._trainFinishedSignal.emit(rec, err)
                except RuntimeError:
                    pass

        threading.Thread(target=_worker, daemon=True).start()

    def _on_train_finished_ui(self, record: Any, err: str) -> None:
        self._busy_training = False
        if self._closing:
            return
        self._train_btn.setEnabled(True)
        if err:
            self._status_lbl.setText("Voice cloning failed.")
            QMessageBox.critical(self, "Voice Cloning Error", err)
            return
        if isinstance(record, dict):
            vid = str(record.get("id") or "")
            self._refresh_custom_voices_ui(selected_id=vid)
            self._custom_radio.setChecked(True)
            self._on_voice_mode_toggled()
            self._status_lbl.setText(f"Encoded and saved custom voice '{record.get('name', vid)}'.")

    def _activate_selected_custom_voice(self, _item: Any = None) -> Optional[Dict[str, Any]]:
        if self.manager is None:
            return None
        item = self._voices_list.currentItem()
        if item is None:
            return None
        vid = str(item.data(Qt.ItemDataRole.UserRole) or "")
        if not vid:
            return None
        with self.manager._settings_lock:
            rec = self.manager.settings.get_custom_voice(vid)
            if not rec:
                return None
            self.manager.settings.voice_type = "custom"
            self.manager.settings.voice_id = vid
            self.manager.settings.save(self.manager.settings_file)
        self._refresh_custom_voices_ui(selected_id=vid)
        self._custom_radio.setChecked(True)
        self._on_voice_mode_toggled()
        self._status_lbl.setText(f"Active voice set to '{rec.get('name', vid)}'.")
        return dict(rec)

    def _test_selected_custom_voice(self) -> None:
        if self.manager is None:
            return
        rec = self._activate_selected_custom_voice()
        if not rec:
            return
        lang = str(rec.get("language") or "")
        if lang in SUPPORTED_LANGUAGES:
            idx_l = self._lang_cb.findData(lang)
            if idx_l >= 0:
                self._lang_cb.setCurrentIndex(idx_l)
        if self._apply_to_manager() is None:
            return
        sample = self._test_edit.text().strip() or LANGUAGE_SAMPLES.get(lang, LANGUAGE_SAMPLES.get("en", ""))
        self.manager.speak_preview(sample_text=sample)

    def _delete_selected_custom_voice(self) -> None:
        if self.manager is None:
            return
        item = self._voices_list.currentItem()
        if item is None:
            return
        vid = str(item.data(Qt.ItemDataRole.UserRole) or "")
        rec = self.manager.settings.get_custom_voice(vid)
        if not rec:
            return
        ans = QMessageBox.question(
            self,
            "Delete Custom Voice",
            f"Permanently delete custom voice '{rec.get('name', vid)}' from disk?",
        )
        if ans != QMessageBox.StandardButton.Yes:
            return
        if self.manager.delete_custom_voice(vid):
            self._refresh_custom_voices_ui(
                selected_id=self.manager.settings.voice_id if self.manager.settings.voice_type == "custom" else None
            )
            if self.manager.settings.voice_type != "custom":
                self._preset_radio.setChecked(True)
            self._on_voice_mode_toggled()
            self._status_lbl.setText(f"Deleted custom voice '{rec.get('name', vid)}'.")

    def _test_voice(self) -> None:
        if self.manager is None:
            return
        if self._apply_to_manager() is None and TTSSettings is not None:
            return
        sample = self._test_edit.text().strip()
        if not self.manager.speak_preview(sample_text=sample):
            QMessageBox.information(self, "Audition", "Enter sample text to test voice.")

    def _stop_voice(self) -> None:
        if self.manager is not None:
            self.manager.stop()

    def _reset_defaults(self) -> None:
        if TTSSettings is None:
            return
        if self.manager is not None:
            with self.manager._settings_lock:
                kept = [dict(v) for v in self.manager.settings.custom_voices]
                self.manager.settings = TTSSettings(custom_voices=kept)
                self.manager.settings.save(self.manager.settings_file)
        self._load_settings_into_ui()
        self._status_lbl.setText("Restored default Dictation Properties (custom voices kept).")

    def _save_and_close(self) -> None:
        saved = self._apply_to_manager()
        if saved is None and TTSSettings is not None:
            return
        self._saved_committed = True
        self.result = saved
        self.settingsSaved.emit(saved)
        if self.on_save is not None and saved is not None:
            try:
                self.on_save(saved)
            except Exception:
                pass
        self.accept()

    def _cleanup(self) -> None:
        self._closing = True
        if self._record_abort is not None:
            try:
                self._record_abort.set()
            except Exception:
                pass
        if self._record_cancel is not None:
            try:
                self._record_cancel.set()
            except Exception:
                pass
        if self.manager is not None:
            try:
                self.manager.remove_status_listener(self._emit_status_threadsafe)
                self.manager.remove_state_listener(self._emit_speaking_threadsafe)
            except Exception:
                pass
            if getattr(self.manager, "current_tag", None) == "preview":
                try:
                    self.manager.stop()
                except Exception:
                    pass
            if not self._saved_committed and self._initial_snapshot and not self._busy_training:
                try:
                    with self.manager._settings_lock:
                        for k, v in self._initial_snapshot.items():
                            setattr(self.manager.settings, k, v)
                        self.manager.settings.normalize()
                        self.manager.settings.save(self.manager.settings_file)
                except Exception:
                    pass

    def done(self, result: int) -> None:
        self._cleanup()
        super().done(result)
