"""PySide6 Speak-to-Text Properties dialog for offline Earlybird-29M."""

from __future__ import annotations

import threading
import time
from typing import Any, Optional

import numpy as np
from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QDoubleSpinBox,
    QFileDialog,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QSlider,
    QSpinBox,
    QVBoxLayout,
    QWidget,
)

from core.stt_engine import (
    DEFAULT_EARLYBIRD_REPO,
    STTSettings,
    SpeechToTextManager,
    ensure_earlybird_downloaded,
    get_dir_size_mb,
    get_stt_manager,
    get_vad_backend_label,
    list_input_devices,
    resolve_cached_earlybird_dir,
)


class SpeakToTextPropertiesDialog(QDialog):
    """Configure microphone, Earlybird-29M offline model, VAD, and insertion behavior."""

    _modelStatusSignal = Signal(bool, str)
    _micLevelSignal = Signal(int)

    def __init__(
        self,
        parent: Optional[QWidget] = None,
        manager: Optional[SpeechToTextManager] = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Speak-to-Text Properties")
        self.setMinimumWidth(520)
        self.manager = manager or get_stt_manager()
        self._test_stream: Any = None
        self._last_mic_emit = 0.0
        self._downloading = False
        self._closing = False

        self._modelStatusSignal.connect(self._on_model_status_done)
        self._micLevelSignal.connect(self._on_mic_level)

        root = QVBoxLayout(self)
        root.setSpacing(10)

        # ---- Microphone group ----
        mic_box = QGroupBox("Microphone", self)
        mic_form = QFormLayout(mic_box)

        dev_row = QHBoxLayout()
        self.device_combo = QComboBox(mic_box)
        self.device_combo.setMinimumWidth(260)
        dev_row.addWidget(self.device_combo, 1)
        self.refresh_btn = QPushButton("Refresh", mic_box)
        self.refresh_btn.clicked.connect(self._populate_devices)
        dev_row.addWidget(self.refresh_btn)
        mic_form.addRow("Input Device:", dev_row)

        test_row = QHBoxLayout()
        self.test_btn = QPushButton("Test Mic", mic_box)
        self.test_btn.setCheckable(True)
        self.test_btn.toggled.connect(self._on_test_mic_toggled)
        test_row.addWidget(self.test_btn)
        self.mic_meter = QProgressBar(mic_box)
        self.mic_meter.setRange(0, 100)
        self.mic_meter.setValue(0)
        self.mic_meter.setTextVisible(False)
        test_row.addWidget(self.mic_meter, 1)
        mic_form.addRow("Input Level:", test_row)
        root.addWidget(mic_box)

        # ---- Model group ----
        model_box = QGroupBox("Earlybird-29M Offline Model", self)
        model_form = QFormLayout(model_box)

        self.model_status_label = QLabel(model_box)
        self.model_status_label.setWordWrap(True)
        model_form.addRow("Cache Status:", self.model_status_label)

        self.vad_label = QLabel(get_vad_backend_label(), model_box)
        model_form.addRow("Speech Detection:", self.vad_label)

        dir_row = QHBoxLayout()
        self.local_dir_edit = QLineEdit(model_box)
        self.local_dir_edit.setPlaceholderText(f"Optional override folder (default: {DEFAULT_EARLYBIRD_REPO})")
        dir_row.addWidget(self.local_dir_edit, 1)
        browse_btn = QPushButton("Browse...", model_box)
        browse_btn.clicked.connect(self._browse_local_dir)
        dir_row.addWidget(browse_btn)
        model_form.addRow("Local Model Folder:", dir_row)

        self.download_btn = QPushButton("Download / Verify Model", model_box)
        self.download_btn.clicked.connect(self._on_download_verify)
        model_form.addRow("", self.download_btn)
        root.addWidget(model_box)

        # ---- Recognition behavior group ----
        beh_box = QGroupBox("Recognition & Insertion", self)
        beh_form = QFormLayout(beh_box)

        pause_row = QHBoxLayout()
        self.pause_slider = QSlider(Qt.Orientation.Horizontal, beh_box)
        self.pause_slider.setRange(500, 3000)
        self.pause_slider.setSingleStep(100)
        self.pause_spin = QSpinBox(beh_box)
        self.pause_spin.setRange(500, 3000)
        self.pause_spin.setSingleStep(100)
        self.pause_spin.setSuffix(" ms")
        self.pause_slider.valueChanged.connect(self.pause_spin.setValue)
        self.pause_spin.valueChanged.connect(self.pause_slider.setValue)
        pause_row.addWidget(self.pause_slider, 1)
        pause_row.addWidget(self.pause_spin)
        beh_form.addRow("Pause Auto-Commit:", pause_row)

        self.max_utt_spin = QSpinBox(beh_box)
        self.max_utt_spin.setRange(5, 45)
        self.max_utt_spin.setSuffix(" s")
        beh_form.addRow("Max Utterance Length:", self.max_utt_spin)

        self.vad_spin = QDoubleSpinBox(beh_box)
        self.vad_spin.setRange(0.15, 0.90)
        self.vad_spin.setSingleStep(0.05)
        self.vad_spin.setDecimals(2)
        beh_form.addRow("VAD Sensitivity:", self.vad_spin)

        self.threads_spin = QSpinBox(beh_box)
        self.threads_spin.setRange(1, 8)
        beh_form.addRow("CPU Threads:", self.threads_spin)

        self.auto_space_cb = QCheckBox("Automatically add a space between consecutive utterances", beh_box)
        beh_form.addRow("", self.auto_space_cb)

        self.preload_cb = QCheckBox(
            "Preload speech model in background at startup (when cached locally)",
            beh_box,
        )
        beh_form.addRow("", self.preload_cb)

        verbatim_note = QLabel(
            "Transcription is strictly verbatim. Live words appear in the preview bar and are "
            "inserted into the Word document or AI Chat prompt when you pause or stop.",
            beh_box,
        )
        verbatim_note.setWordWrap(True)
        verbatim_note.setStyleSheet("font-size: 11px; color: #64748b;")
        beh_form.addRow("", verbatim_note)
        root.addWidget(beh_box)

        # ---- Buttons ----
        btns = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Save | QDialogButtonBox.StandardButton.Cancel,
            self,
        )
        btns.accepted.connect(self._on_save)
        btns.rejected.connect(self.reject)
        root.addWidget(btns)

        self._load_values()
        self._refresh_model_status()

    def _load_values(self) -> None:
        s = self.manager.settings.normalized()
        self._populate_devices(selected_index=s.device_index)
        self.local_dir_edit.setText(s.local_model_dir)
        self.pause_spin.setValue(s.pause_finalize_ms)
        self.max_utt_spin.setValue(max(5, min(45, int(round(s.max_utterance_ms / 1000.0)))))
        self.vad_spin.setValue(s.vad_threshold)
        self.threads_spin.setValue(s.threads)
        self.auto_space_cb.setChecked(s.auto_space)
        self.preload_cb.setChecked(s.preload_on_startup)

    def _populate_devices(self, _checked: bool = False, selected_index: Optional[int] = None) -> None:
        if selected_index is None:
            selected_index = self.device_combo.currentData()
        self.device_combo.clear()
        self.device_combo.addItem("System Default", userData=None)
        for dev in list_input_devices():
            suffix = " (Default)" if dev.get("is_default") else ""
            label = f"{dev['name']}{suffix}"
            self.device_combo.addItem(label, userData=dev["index"])
        match_idx = self.device_combo.findData(selected_index)
        self.device_combo.setCurrentIndex(match_idx if match_idx >= 0 else 0)

    def _browse_local_dir(self) -> None:
        chosen = QFileDialog.getExistingDirectory(self, "Select Earlybird Model Folder")
        if chosen:
            self.local_dir_edit.setText(chosen)
            self._refresh_model_status()

    def _effective_source_preview(self) -> str:
        override = self.local_dir_edit.text().strip()
        if override:
            return override
        return self.manager.settings.model_repo or DEFAULT_EARLYBIRD_REPO

    def _refresh_model_status(self) -> None:
        src = self._effective_source_preview()
        cached = resolve_cached_earlybird_dir(src)
        if cached is not None:
            size_mb = get_dir_size_mb(cached)
            self.model_status_label.setText(f"Earlybird-29M — Cached locally ({size_mb:.1f} MB)")
        else:
            self.model_status_label.setText("Not downloaded yet (~17 MB)")

    def _on_download_verify(self) -> None:
        if self._downloading:
            return
        src = self._effective_source_preview()
        self._downloading = True
        self.download_btn.setEnabled(False)
        self.model_status_label.setText("Checking / downloading Earlybird-29M...")

        def _worker() -> None:
            try:
                folder = ensure_earlybird_downloaded(src)
                size_mb = get_dir_size_mb(folder)
                if not self._closing:
                    self._modelStatusSignal.emit(True, f"Earlybird-29M — Cached locally ({size_mb:.1f} MB)")
            except RuntimeError:
                pass
            except Exception as exc:
                if not self._closing:
                    try:
                        self._modelStatusSignal.emit(False, f"Model check failed: {exc}")
                    except RuntimeError:
                        pass

        threading.Thread(target=_worker, daemon=True, name="stt-model-verify").start()

    def _on_model_status_done(self, ok: bool, message: str) -> None:
        if self._closing:
            return
        self._downloading = False
        self.download_btn.setEnabled(True)
        self.model_status_label.setText(message)
        if not ok:
            QMessageBox.warning(self, "Earlybird Model", message)

    def _on_mic_level(self, val: int) -> None:
        if self._closing:
            return
        self.mic_meter.setValue(max(0, min(100, int(val))))

    def _stop_test_mic(self) -> None:
        stream = self._test_stream
        self._test_stream = None
        if stream is not None:
            try:
                stream.stop()
            except Exception:
                pass
            try:
                stream.close()
            except Exception:
                pass
        self.mic_meter.setValue(0)

    def _on_test_mic_toggled(self, checked: bool) -> None:
        if not checked:
            self._stop_test_mic()
            self.test_btn.setText("Test Mic")
            return
        if self.manager.is_active:
            self.test_btn.setChecked(False)
            QMessageBox.information(
                self,
                "Microphone Busy",
                "Stop active Speak-to-Text before testing the microphone.",
            )
            return
        try:
            import sounddevice as sd

            dev_idx = self.device_combo.currentData()

            def _cb(indata: np.ndarray, _frames: int, _t: Any, _status: Any) -> None:
                now = time.monotonic()
                if now - self._last_mic_emit < 0.06:
                    return
                self._last_mic_emit = now
                arr = np.asarray(indata, dtype=np.float32)
                rms = float(np.sqrt(np.mean(arr * arr))) if arr.size else 0.0
                if not self._closing:
                    try:
                        self._micLevelSignal.emit(min(100, int(round(rms * 400.0))))
                    except RuntimeError:
                        pass

            try:
                stream = sd.InputStream(samplerate=16000, channels=1, dtype="float32", device=dev_idx, callback=_cb)
            except Exception:
                info = sd.query_devices(dev_idx, kind="input") if dev_idx is not None else sd.query_devices(kind="input")
                sr = int(round(float(info["default_samplerate"])))
                stream = sd.InputStream(samplerate=sr, channels=1, dtype="float32", device=dev_idx, callback=_cb)
            stream.start()
            self._test_stream = stream
            self.test_btn.setText("Stop Test")
        except Exception as exc:
            self.test_btn.setChecked(False)
            QMessageBox.warning(self, "Test Mic Failed", f"Could not open microphone:\n{exc}")

    def _on_save(self) -> None:
        self._stop_test_mic()
        updated = STTSettings(
            model_repo=self.manager.settings.model_repo or DEFAULT_EARLYBIRD_REPO,
            local_model_dir=self.local_dir_edit.text().strip(),
            device_index=self.device_combo.currentData(),
            pause_finalize_ms=int(self.pause_spin.value()),
            max_utterance_ms=int(self.max_utt_spin.value()) * 1000,
            vad_threshold=float(self.vad_spin.value()),
            threads=int(self.threads_spin.value()),
            auto_space=bool(self.auto_space_cb.isChecked()),
            preload_on_startup=bool(self.preload_cb.isChecked()),
        )
        self.manager.update_settings(updated, persist=True)
        self.accept()

    def done(self, result: int) -> None:
        self._closing = True
        self._stop_test_mic()
        super().done(result)

    def closeEvent(self, event) -> None:
        self._closing = True
        self._stop_test_mic()
        super().closeEvent(event)

    def reject(self) -> None:
        self._closing = True
        self._stop_test_mic()
        super().reject()
