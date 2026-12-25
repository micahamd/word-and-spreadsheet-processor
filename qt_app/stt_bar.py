"""Compact live Speak-to-Text HUD preview bar shown above the status bar."""

from __future__ import annotations

import html
from typing import List, Optional

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QFrame,
    QHBoxLayout,
    QLabel,
    QProgressBar,
    QPushButton,
    QSizePolicy,
    QWidget,
)


class SpeakToTextBar(QFrame):
    """Non-intrusive live transcript preview bar that keeps editors untouched until commit."""

    pauseToggled = Signal()
    discardRequested = Signal()
    stopRequested = Signal()
    settingsRequested = Signal()

    def __init__(self, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self.setObjectName("SpeakToTextBar")
        self.setFrameShape(QFrame.Shape.NoFrame)
        self._is_dark = False
        self._accent = "#5b21b6"
        self._state = "idle"
        self._target_label = "Document"
        self._partial_text = ""
        self._guess_words: List[str] = []

        lay = QHBoxLayout(self)
        lay.setContentsMargins(10, 5, 10, 5)
        lay.setSpacing(8)

        self.dot_label = QLabel("●", self)
        self.dot_label.setFixedWidth(12)
        lay.addWidget(self.dot_label)

        self.state_label = QLabel("Listening", self)
        self.state_label.setStyleSheet("font-weight: 600;")
        lay.addWidget(self.state_label)

        self.level_bar = QProgressBar(self)
        self.level_bar.setRange(0, 100)
        self.level_bar.setValue(0)
        self.level_bar.setTextVisible(False)
        self.level_bar.setFixedSize(68, 10)
        self.level_bar.setToolTip("Live microphone input level")
        lay.addWidget(self.level_bar)

        self.target_pill = QLabel("Target: Document", self)
        self.target_pill.setToolTip("Finalized utterances will be inserted into this target")
        lay.addWidget(self.target_pill)

        self.preview_label = QLabel(self)
        self.preview_label.setTextFormat(Qt.TextFormat.RichText)
        self.preview_label.setWordWrap(False)
        self.preview_label.setMinimumWidth(80)
        self.preview_label.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Preferred)
        self.preview_label.setToolTip("Live preview — finalized text inserts cleanly when you pause")
        lay.addWidget(self.preview_label, 1)

        self.pause_btn = QPushButton("Pause", self)
        self.pause_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.pause_btn.setToolTip("Pause or resume microphone capture")
        self.pause_btn.clicked.connect(self.pauseToggled.emit)
        lay.addWidget(self.pause_btn)

        self.discard_btn = QPushButton("Discard", self)
        self.discard_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.discard_btn.setToolTip("Discard the current unfinished utterance without inserting it")
        self.discard_btn.clicked.connect(self.discardRequested.emit)
        lay.addWidget(self.discard_btn)

        self.stop_btn = QPushButton("Stop", self)
        self.stop_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.stop_btn.setToolTip("Finalize any pending words and stop Speak-to-Text (Ctrl+Alt+S)")
        self.stop_btn.clicked.connect(self.stopRequested.emit)
        lay.addWidget(self.stop_btn)

        self.settings_btn = QPushButton("Properties", self)
        self.settings_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.settings_btn.setToolTip("Open Speak-to-Text Properties")
        self.settings_btn.clicked.connect(self.settingsRequested.emit)
        lay.addWidget(self.settings_btn)

        self.apply_theme(False, self._accent)
        self._refresh_preview()
        self.hide()

    def set_target(self, label: str) -> None:
        clean = str(label or "Document").strip() or "Document"
        self._target_label = clean
        self.target_pill.setText(f"Target: {clean}")

    def set_state(self, state: str, status_text: str = "") -> None:
        st = str(state or "idle").strip().lower()
        self._state = st
        if st == "loading":
            self.state_label.setText(status_text or "Loading Earlybird...")
            self.pause_btn.setEnabled(False)
            self.discard_btn.setEnabled(False)
            self.show()
        elif st == "listening":
            self.state_label.setText("Listening")
            self.pause_btn.setText("Pause")
            self.pause_btn.setEnabled(True)
            self.discard_btn.setEnabled(True)
            self.show()
        elif st == "paused":
            self.state_label.setText("Paused")
            self.pause_btn.setText("Resume")
            self.pause_btn.setEnabled(True)
            self.discard_btn.setEnabled(False)
            self.level_bar.setValue(0)
            self.show()
        elif st == "finalizing":
            self.state_label.setText("Finalizing...")
            self.pause_btn.setEnabled(False)
            self.discard_btn.setEnabled(False)
            self.show()
        else:
            self.level_bar.setValue(0)
            self._partial_text = ""
            self._guess_words = []
            self.hide()
        self._refresh_preview()
        self._apply_dot_color()

    def set_level(self, rms: float, _peak: float = 0.0) -> None:
        val = max(0, min(100, int(round(float(rms or 0.0) * 400.0))))
        self.level_bar.setValue(val)

    def set_partial(self, text: str, guess_words: Optional[List[str]] = None) -> None:
        self._partial_text = str(text or "").strip()
        self._guess_words = [str(w).strip() for w in (guess_words or []) if str(w).strip()]
        self._refresh_preview()

    def _refresh_preview(self) -> None:
        muted = "#94a3b8" if self._is_dark else "#64748b"
        fg = "#f1f5f9" if self._is_dark else "#0f172a"
        if not self._partial_text and not self._guess_words:
            if self._state == "loading":
                placeholder = "Loading speech model — please wait..."
            elif self._state == "finalizing":
                placeholder = "Finalizing spoken text..."
            elif self._state == "paused":
                placeholder = "Paused — click Resume to continue"
            else:
                placeholder = "Speak now — text inserts cleanly when you pause"
            self.preview_label.setText(f"<span style='color:{muted};'>{html.escape(placeholder)}</span>")
            return

        # Keep the trailing tail visible so the latest spoken words stay in view.
        display_text = self._partial_text
        if len(display_text) > 140:
            display_text = "…" + display_text[-139:]
        html_parts = []
        if display_text:
            html_parts.append(f"<span style='color:{fg};'>{html.escape(display_text)}</span>")
        if self._guess_words:
            guess_str = " ".join(self._guess_words)
            html_parts.append(
                f"<span style='color:{muted}; font-style:italic;'> {html.escape(guess_str)}</span>"
            )
        self.preview_label.setText("".join(html_parts))

    def _apply_dot_color(self) -> None:
        if self._state == "listening":
            dot = "#ef4444"
        elif self._state == "paused":
            dot = "#f59e0b"
        elif self._state in ("loading", "finalizing"):
            dot = "#3b82f6"
        else:
            dot = "#64748b"
        self.dot_label.setStyleSheet(f"color: {dot}; font-size: 13px; border: none; background: transparent;")

    def apply_theme(self, dark: bool, accent: Optional[str] = None) -> None:
        self._is_dark = bool(dark)
        if accent:
            self._accent = str(accent).strip() or "#5b21b6"
        if self._is_dark:
            bg = "#1e293b"
            border = "#334155"
            fg = "#f1f5f9"
            pill_bg = "#0f172a"
            pill_fg = "#cbd5e1"
            btn_bg = "#0f172a"
            btn_border = "#475569"
            btn_hover = "#334155"
            btn_dis_bg = "#1e293b"
            btn_dis_fg = "#64748b"
            btn_dis_border = "#334155"
            stop_fg = "#fca5a5"
            stop_border = "#ef4444"
        else:
            bg = "#f8fafc"
            border = "#cbd5e1"
            fg = "#0f172a"
            pill_bg = "#ede9fe"
            pill_fg = self._accent
            btn_bg = "#ffffff"
            btn_border = "#cbd5e1"
            btn_hover = "#e2e8f0"
            btn_dis_bg = "#f1f5f9"
            btn_dis_fg = "#94a3b8"
            btn_dis_border = "#cbd5e1"
            stop_fg = "#b91c1c"
            stop_border = "#dc2626"

        self.setStyleSheet(
            f"#SpeakToTextBar {{ background: {bg}; border-top: 1px solid {border}; "
            f"border-bottom: 1px solid {border}; }}"
            f"#SpeakToTextBar QLabel {{ color: {fg}; background: transparent; border: none; }}"
            f"#SpeakToTextBar QProgressBar {{ background: {border}; border: none; border-radius: 4px; }}"
            f"#SpeakToTextBar QProgressBar::chunk {{ background: {self._accent}; border-radius: 4px; }}"
            f"#SpeakToTextBar QPushButton {{ background: {btn_bg}; color: {fg}; "
            f"border: 1px solid {btn_border}; border-radius: 4px; padding: 2px 8px; font-size: 11px; }}"
            f"#SpeakToTextBar QPushButton:hover {{ background: {btn_hover}; }}"
            f"#SpeakToTextBar QPushButton:disabled {{ background: {btn_dis_bg}; color: {btn_dis_fg}; "
            f"border-color: {btn_dis_border}; }}"
        )
        self.target_pill.setStyleSheet(
            f"background: {pill_bg}; color: {pill_fg}; border: 1px solid {border}; "
            f"border-radius: 9px; padding: 1px 8px; font-size: 11px; font-weight: 600;"
        )
        self.stop_btn.setStyleSheet(
            f"QPushButton {{ background: {btn_bg}; color: {stop_fg}; "
            f"border: 1px solid {stop_border}; border-radius: 4px; padding: 2px 8px; "
            f"font-size: 11px; font-weight: 600; }}"
            f"QPushButton:hover {{ background: {btn_hover}; }}"
        )
        self._apply_dot_color()
        self._refresh_preview()
