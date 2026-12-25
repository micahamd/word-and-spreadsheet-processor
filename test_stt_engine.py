"""Unit and offline integration tests for Earlybird-29M Speak-to-Text."""

from __future__ import annotations

import os
from pathlib import Path
import tempfile
import threading
import time
import unittest

import numpy as np

from unittest.mock import patch

from core.stt_engine import (
    DEFAULT_EARLYBIRD_REPO,
    STTSettings,
    SpeechToTextManager,
    _MODEL_CACHE,
    _RESOLVED_DIR_CACHE,
    _StreamingVAD,
    _get_earlybird_model,
    _resample_to_16k_mono_f32,
    get_vad_backend_label,
    resolve_cached_earlybird_dir,
)

_FIXTURE_WAV = Path(r"D:\Python Projects\OpenPlaud\backend\tests\fixtures\meandering_sample.wav")


class _MockInputStream:
    """Minimal PortAudio InputStream double capturing the PCM callback."""

    def __init__(self, samplerate, channels, dtype, device, callback):
        self.samplerate = samplerate
        self.channels = channels
        self.dtype = dtype
        self.device = device
        self.callback = callback
        self.started = False
        self.stopped = False
        self.closed = False

    def start(self):
        self.started = True

    def stop(self):
        self.stopped = True

    def close(self):
        self.closed = True

    def push(self, pcm_f32: np.ndarray, chunk_size: int = 512) -> None:
        arr = np.asarray(pcm_f32, dtype=np.float32).reshape(-1)
        for i in range(0, arr.size, chunk_size):
            piece = arr[i : i + chunk_size].reshape(-1, 1)
            self.callback(piece, piece.shape[0], None, None)


class TestSTTEngineUnits(unittest.TestCase):
    def test_settings_roundtrip_and_clamping(self):
        with tempfile.TemporaryDirectory() as td:
            cfg = Path(td) / "stt_settings.json"
            s = STTSettings(
                device_index=2,
                pause_finalize_ms=99999,
                max_utterance_ms=100,
                vad_threshold=1.8,
                threads=32,
                auto_space=False,
                preload_on_startup=False,
            )
            s.save(cfg)
            loaded = STTSettings.load(cfg)
            self.assertEqual(loaded.device_index, 2)
            self.assertEqual(loaded.pause_finalize_ms, 3000)
            self.assertEqual(loaded.max_utterance_ms, 5000)
            self.assertEqual(loaded.vad_threshold, 0.90)
            self.assertEqual(loaded.threads, 8)
            self.assertFalse(loaded.auto_space)
            self.assertFalse(loaded.preload_on_startup)

    def test_vad_label_checks_onnxruntime(self):
        real_find_spec = __import__("importlib.util", fromlist=["find_spec"]).find_spec

        def _fake_find_spec(name, package=None):
            if name == "onnxruntime":
                return None
            return real_find_spec(name, package)

        with patch("core.stt_engine.importlib.util.find_spec", side_effect=_fake_find_spec):
            self.assertEqual(get_vad_backend_label(), "Energy RMS Fallback")

    def test_model_cache_single_entry_across_threads(self):
        with tempfile.TemporaryDirectory() as td:
            model_dir = Path(td)
            calls = []

            class _FakeEB:
                @staticmethod
                def from_pretrained(path, threads=1):
                    calls.append((path, threads))
                    return object()

            saved_cache = dict(_MODEL_CACHE)
            try:
                _MODEL_CACHE.clear()
                with (
                    patch("core.stt_engine._load_vendor_earlybird_class", return_value=_FakeEB),
                    patch("torch.set_num_threads") as mock_set_threads,
                ):
                    m1 = _get_earlybird_model(model_dir, threads=1)
                    m2 = _get_earlybird_model(model_dir, threads=4)
                    self.assertIs(m1, m2)
                    self.assertEqual(len(calls), 1)
                    self.assertEqual(len(_MODEL_CACHE), 1)
                    mock_set_threads.assert_called_with(4)
            finally:
                _MODEL_CACHE.clear()
                _MODEL_CACHE.update(saved_cache)

    def test_resolved_dir_cache_avoids_repeated_snapshot_download(self):
        with tempfile.TemporaryDirectory() as td:
            fake_dir = Path(td)
            (fake_dir / "earlybird.safetensors").write_bytes(b"ok")
            repo = "test-org/fake-earlybird-cache-check"
            saved = dict(_RESOLVED_DIR_CACHE)
            try:
                _RESOLVED_DIR_CACHE.pop(repo, None)
                with patch("huggingface_hub.snapshot_download", return_value=str(fake_dir)) as mock_dl:
                    p1 = resolve_cached_earlybird_dir(repo)
                    p2 = resolve_cached_earlybird_dir(repo)
                    self.assertEqual(p1, fake_dir)
                    self.assertEqual(p2, fake_dir)
                    self.assertEqual(mock_dl.call_count, 1)
                    self.assertEqual(mock_dl.call_args.kwargs.get("token"), False)
            finally:
                _RESOLVED_DIR_CACHE.clear()
                _RESOLVED_DIR_CACHE.update(saved)

    def test_pause_ignored_during_loading_and_drains_queue(self):
        mgr = SpeechToTextManager(settings=STTSettings())
        mgr._emit_state("loading")
        mgr.pause()
        self.assertEqual(mgr.state, "loading")
        self.assertFalse(mgr._pause_event.is_set())

        mgr._enqueue_pcm(np.zeros(512, dtype=np.float32))
        self.assertFalse(mgr._queue.empty())
        mgr._drain_queue()
        self.assertTrue(mgr._queue.empty())

    def test_properties_dialog_closing_guards_background_signal(self):
        from PySide6.QtWidgets import QApplication
        from qt_app.stt_dialog import SpeakToTextPropertiesDialog

        app = QApplication.instance() or QApplication([])
        with tempfile.TemporaryDirectory() as td:
            mgr = SpeechToTextManager(settings=STTSettings(local_model_dir=td))
            dlg = SpeakToTextPropertiesDialog(manager=mgr)
            dlg.done(0)
            self.assertTrue(dlg._closing)
            # Calling slot after closing must be a safe no-op (no QMessageBox).
            with patch("qt_app.stt_dialog.QMessageBox.warning") as mock_warn:
                dlg._on_model_status_done(False, "late failure")
                mock_warn.assert_not_called()
            dlg.deleteLater()
            app.processEvents()

    def test_resampling_without_scipy(self):
        # 16 kHz passthrough
        src16 = np.sin(2.0 * np.pi * 440.0 * np.arange(1600) / 16000.0).astype(np.float32)
        out16 = _resample_to_16k_mono_f32(src16, 16000)
        self.assertEqual(out16.shape, (1600,))
        self.assertEqual(out16.dtype, np.float32)

        # 48 kHz stereo -> 16 kHz mono (exact 3x decimation)
        t48 = np.arange(4800) / 48000.0
        mono48 = np.sin(2.0 * np.pi * 440.0 * t48).astype(np.float32)
        stereo48 = np.stack([mono48, mono48], axis=1)
        out48 = _resample_to_16k_mono_f32(stereo48, 48000)
        self.assertEqual(out48.shape, (1600,))
        self.assertTrue(np.isfinite(out48).all())

        # 44.1 kHz mono -> 16 kHz mono
        t44 = np.arange(4410) / 44100.0
        mono44 = np.sin(2.0 * np.pi * 440.0 * t44).astype(np.float32)
        out44 = _resample_to_16k_mono_f32(mono44, 44100)
        self.assertEqual(out44.shape, (1600,))
        self.assertTrue(np.isfinite(out44).all())

        # NaN/Inf/int16 safety
        raw_int = np.array([0, 16384, -16384, 32767], dtype=np.int16)
        out_int = _resample_to_16k_mono_f32(raw_int, 16000)
        self.assertTrue(np.all(np.abs(out_int) <= 1.0))

    def test_rms_vad_fallback(self):
        vad = _StreamingVAD(force_rms=True)
        self.assertEqual(vad.backend_name, "energy-rms")
        silence = np.zeros(512, dtype=np.float32)
        tone = (0.3 * np.sin(2.0 * np.pi * 300.0 * np.arange(512) / 16000.0)).astype(np.float32)
        self.assertLess(vad.score(silence, 0.5), 0.5)
        self.assertGreaterEqual(vad.score(tone, 0.5), 0.5)
        vad.reset()

    def test_silero_onnx_vad_available(self):
        vad = _StreamingVAD(force_rms=False)
        self.assertEqual(vad.backend_name, "silero-onnx")
        silence = np.zeros(512, dtype=np.float32)
        prob = vad.score(silence, 0.5)
        self.assertGreaterEqual(prob, 0.0)
        self.assertLess(prob, 0.5)


class TestSTTOfflineEarlybird(unittest.TestCase):
    def test_offline_streaming_lifecycle_discard_and_pause(self):
        cached = resolve_cached_earlybird_dir(DEFAULT_EARLYBIRD_REPO)
        if cached is None or not _FIXTURE_WAV.is_file():
            self.skipTest("Earlybird-29M cache or OpenPlaud fixture WAV not present")

        import soundfile as sf

        audio, sr = sf.read(str(_FIXTURE_WAV), dtype="float32", always_2d=False)
        if audio.ndim > 1:
            audio = audio.mean(axis=1)
        # First segment sits around 1.0s..6.7s; slice 0.5s..7.8s for a fast, realistic check.
        seg1 = audio[int(0.5 * sr) : int(7.8 * sr)]
        silence_pad = np.zeros(int(1.4 * sr), dtype=np.float32)

        settings = STTSettings(pause_finalize_ms=900, vad_threshold=0.5, threads=1)
        mgr = SpeechToTextManager(settings=settings)
        states: list[str] = []
        partials: list[str] = []
        commits: list[str] = []
        ready_ev = threading.Event()
        commit_ev = threading.Event()

        mgr.add_state_listener(lambda st: (states.append(st), ready_ev.set() if st == "listening" else None))
        mgr.add_partial_listener(lambda txt, _g: partials.append(txt) if txt else None)
        mgr.add_commit_listener(lambda txt: (commits.append(txt), commit_ev.set()))

        holder: dict[str, _MockInputStream] = {}

        def factory(**kwargs):
            s = _MockInputStream(**kwargs)
            holder["stream"] = s
            return s

        self.assertTrue(mgr.start(stream_factory=factory))
        self.assertTrue(ready_ev.wait(timeout=60.0), f"STT did not enter listening state: {states}")
        self.assertEqual(os.environ.get("HF_HUB_DISABLE_IMPLICIT_TOKEN"), "1")
        stream = holder["stream"]
        self.assertTrue(stream.started)

        # 1. Feed speech + trailing silence -> expect partial updates & 1 verbatim commit
        stream.push(seg1, chunk_size=1024)
        stream.push(silence_pad, chunk_size=1024)
        self.assertTrue(commit_ev.wait(timeout=20.0), f"No utterance committed; partials={partials[-3:]}")
        self.assertTrue(len(partials) >= 1, "Expected live partial updates")
        joined = " ".join(commits).lower()
        self.assertIn("neural speech recognition", joined)

        # 2. Discard active utterance -> must NOT commit
        prev_count = len(commits)
        stream.push(seg1[: int(3.0 * sr)], chunk_size=1024)
        time.sleep(0.3)
        mgr.discard_current_utterance()
        time.sleep(0.25)
        stream.push(silence_pad, chunk_size=1024)
        time.sleep(0.3)
        self.assertEqual(len(commits), prev_count, f"Discarded utterance committed: {commits}")

        # 3. Pause / Resume ignores audio while paused
        mgr.pause()
        self.assertEqual(mgr.state, "paused")
        stream.push(seg1[: int(2.5 * sr)], chunk_size=1024)
        time.sleep(0.25)
        self.assertEqual(len(commits), prev_count)
        mgr.resume()
        self.assertEqual(mgr.state, "listening")

        mgr.stop(timeout_s=5.0)
        self.assertTrue(stream.stopped)
        self.assertTrue(stream.closed)
        self.assertEqual(mgr.state, "idle")


if __name__ == "__main__":
    unittest.main()
