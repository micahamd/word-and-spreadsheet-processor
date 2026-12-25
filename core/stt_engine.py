"""Offline streaming Speak-to-Text engine backed by vendored Earlybird-29M."""

from __future__ import annotations

from collections import deque
from dataclasses import asdict, dataclass
import importlib.util
import json
import math
import os
from pathlib import Path
import queue
import threading
import time
from typing import Any, Callable, Dict, List, Optional, Tuple

import numpy as np

DEFAULT_EARLYBIRD_REPO = "sahilmahendrakar/Earlybird-29M"
EARLYBIRD_FILES = (
    "config.json",
    "generation_config.json",
    "tokenizer.json",
    "tokenizer_config.json",
    "earlybird.safetensors",
)
STT_SETTINGS_PATH = Path.home() / ".markitdown_stt_settings.json"
TARGET_SAMPLE_RATE = 16000
_VAD_FRAME_SAMPLES = 512  # 32 ms at 16 kHz
_EARLYBIRD_STEP_SAMPLES = 1280  # 80 ms at 16 kHz
_PRE_ROLL_FRAMES = 8  # ~256 ms pre-roll ring buffer
_QUEUE_MAXSIZE = 256
_LEVEL_INTERVAL_S = 1.0 / 15.0
_DRAIN_MAX_SECONDS = 0.5
_MIN_EMIT_INTERVAL_S = 0.16
_VENDOR_EARLYBIRD_PATH = Path(__file__).resolve().parent / "vendor" / "earlybird.py"

_MODEL_LOCK = threading.Lock()
_MODEL_CACHE: Dict[str, Any] = {}
_RESOLVED_DIR_CACHE: Dict[str, Path] = {}
_EARLYBIRD_CLS: Any = None
_SILERO_VAD_LOCK = threading.Lock()
_SILERO_VAD_MODEL: Any = None
_SILERO_TORCH: Any = None
_RESAMPLE_POLY_INIT = False
_RESAMPLE_POLY: Any = None


def _clamp_int(value: Any, default: int, lo: int, hi: int) -> int:
    try:
        v = int(value)
    except (TypeError, ValueError):
        return default
    return max(lo, min(hi, v))


def _clamp_float(value: Any, default: float, lo: float, hi: float) -> float:
    try:
        v = float(value)
    except (TypeError, ValueError):
        return default
    if not math.isfinite(v):
        return default
    return max(lo, min(hi, v))


@dataclass
class STTSettings:
    """User preferences for offline Speak-to-Text, stored outside the repo."""

    model_repo: str = DEFAULT_EARLYBIRD_REPO
    local_model_dir: str = ""
    device_index: Optional[int] = None
    pause_finalize_ms: int = 1100
    max_utterance_ms: int = 25000
    vad_threshold: float = 0.5
    threads: int = 1
    auto_space: bool = True
    preload_on_startup: bool = True

    def normalized(self) -> "STTSettings":
        repo = str(self.model_repo or DEFAULT_EARLYBIRD_REPO).strip() or DEFAULT_EARLYBIRD_REPO
        local_dir = str(self.local_model_dir or "").strip()
        dev_idx: Optional[int]
        if self.device_index is None or self.device_index == "":
            dev_idx = None
        else:
            try:
                parsed = int(self.device_index)
                dev_idx = parsed if parsed >= 0 else None
            except (TypeError, ValueError):
                dev_idx = None
        return STTSettings(
            model_repo=repo,
            local_model_dir=local_dir,
            device_index=dev_idx,
            pause_finalize_ms=_clamp_int(self.pause_finalize_ms, 1100, 500, 3000),
            max_utterance_ms=_clamp_int(self.max_utterance_ms, 25000, 5000, 45000),
            vad_threshold=_clamp_float(self.vad_threshold, 0.5, 0.15, 0.90),
            threads=_clamp_int(self.threads, 1, 1, 8),
            auto_space=bool(self.auto_space),
            preload_on_startup=bool(self.preload_on_startup),
        )

    def effective_source(self) -> str:
        if self.local_model_dir:
            p = Path(self.local_model_dir)
            if p.is_dir():
                return str(p)
        return self.model_repo or DEFAULT_EARLYBIRD_REPO

    @classmethod
    def load(cls, path: Optional[Path] = None) -> "STTSettings":
        target = Path(path) if path is not None else STT_SETTINGS_PATH
        try:
            if not target.is_file():
                return cls()
            data = json.loads(target.read_text(encoding="utf-8"))
            if not isinstance(data, dict):
                return cls()
            return cls(
                model_repo=data.get("model_repo", DEFAULT_EARLYBIRD_REPO),
                local_model_dir=data.get("local_model_dir", ""),
                device_index=data.get("device_index", None),
                pause_finalize_ms=data.get("pause_finalize_ms", 1100),
                max_utterance_ms=data.get("max_utterance_ms", 25000),
                vad_threshold=data.get("vad_threshold", 0.5),
                threads=data.get("threads", 1),
                auto_space=data.get("auto_space", True),
                preload_on_startup=data.get("preload_on_startup", True),
            ).normalized()
        except Exception:
            return cls()

    def save(self, path: Optional[Path] = None) -> None:
        target = Path(path) if path is not None else STT_SETTINGS_PATH
        target.parent.mkdir(parents=True, exist_ok=True)
        payload = asdict(self.normalized())
        tmp = target.with_suffix(target.suffix + ".tmp")
        tmp.write_text(json.dumps(payload, indent=2), encoding="utf-8")
        os.replace(tmp, target)


def _dir_has_earlybird_weights(folder: Path) -> bool:
    return folder.is_dir() and (folder / "earlybird.safetensors").is_file()


def get_dir_size_mb(folder: Path) -> float:
    """Return total size in MB of files inside a model directory."""
    if not folder.is_dir():
        return 0.0
    total = 0
    for p in folder.rglob("*"):
        if p.is_file():
            try:
                total += p.stat().st_size
            except OSError:
                pass
    return total / (1024.0 * 1024.0)


def resolve_cached_earlybird_dir(repo_or_dir: str = DEFAULT_EARLYBIRD_REPO) -> Optional[Path]:
    """Return local cached Earlybird model directory without network access."""
    source = str(repo_or_dir or DEFAULT_EARLYBIRD_REPO).strip() or DEFAULT_EARLYBIRD_REPO
    local_candidate = Path(source)
    if local_candidate.is_dir():
        return local_candidate if _dir_has_earlybird_weights(local_candidate) else None

    with _MODEL_LOCK:
        cached_path = _RESOLVED_DIR_CACHE.get(source)
    if cached_path is not None:
        if _dir_has_earlybird_weights(cached_path):
            return cached_path
        with _MODEL_LOCK:
            _RESOLVED_DIR_CACHE.pop(source, None)

    os.environ["HF_HUB_DISABLE_IMPLICIT_TOKEN"] = "1"
    try:
        from huggingface_hub import snapshot_download

        cached = snapshot_download(
            source,
            allow_patterns=list(EARLYBIRD_FILES),
            local_files_only=True,
            token=False,
        )
        p = Path(cached)
        if _dir_has_earlybird_weights(p):
            with _MODEL_LOCK:
                _RESOLVED_DIR_CACHE[source] = p
            return p
        return None
    except Exception:
        return None


def ensure_earlybird_downloaded(repo_or_dir: str = DEFAULT_EARLYBIRD_REPO) -> Path:
    """Resolve Earlybird locally first; download only if absent from cache."""
    source = str(repo_or_dir or DEFAULT_EARLYBIRD_REPO).strip() or DEFAULT_EARLYBIRD_REPO
    cached = resolve_cached_earlybird_dir(source)
    if cached is not None:
        return cached
    if Path(source).is_dir():
        raise FileNotFoundError(f"earlybird.safetensors not found in {source}")

    os.environ["HF_HUB_DISABLE_IMPLICIT_TOKEN"] = "1"
    from huggingface_hub import snapshot_download

    downloaded = snapshot_download(source, allow_patterns=list(EARLYBIRD_FILES), token=False)
    p = Path(downloaded)
    if not _dir_has_earlybird_weights(p):
        raise FileNotFoundError(f"Downloaded model folder is missing earlybird.safetensors: {p}")
    with _MODEL_LOCK:
        _RESOLVED_DIR_CACHE[source] = p
    return p


def _load_vendor_earlybird_class() -> Any:
    """Load vendored Earlybird runtime without mutating it."""
    global _EARLYBIRD_CLS
    if _EARLYBIRD_CLS is not None:
        return _EARLYBIRD_CLS

    os.environ["HF_HUB_DISABLE_IMPLICIT_TOKEN"] = "1"
    spec = importlib.util.spec_from_file_location(
        "note_processor_vendor_earlybird",
        str(_VENDOR_EARLYBIRD_PATH),
    )
    if spec is None or spec.loader is None:
        raise ImportError(f"Could not load Earlybird runtime from {_VENDOR_EARLYBIRD_PATH}")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    _EARLYBIRD_CLS = module.Earlybird
    return _EARLYBIRD_CLS


def _get_earlybird_model(local_dir: Path, threads: int = 1) -> Any:
    """Thread-safe lazy singleton loader keyed by resolved directory path."""
    key = str(local_dir.resolve())
    num_threads = max(1, int(threads))
    with _MODEL_LOCK:
        cached = _MODEL_CACHE.get(key)
        if cached is not None:
            try:
                import torch

                torch.set_num_threads(num_threads)
            except Exception:
                pass
            return cached
        os.environ["HF_HUB_DISABLE_IMPLICIT_TOKEN"] = "1"
        earlybird_cls = _load_vendor_earlybird_class()
        model = earlybird_cls.from_pretrained(str(local_dir), threads=num_threads)
        _MODEL_CACHE[key] = model
        return model


def _windowed_sinc_lowpass(cutoff_ratio: float, num_taps: int = 15) -> np.ndarray:
    """Build a normalized Hann-windowed sinc low-pass FIR kernel."""
    mid = (num_taps - 1) / 2.0
    n = np.arange(num_taps, dtype=np.float64) - mid
    fc = max(0.01, min(0.49, float(cutoff_ratio)))
    kernel = np.sinc(2.0 * fc * n) * np.hanning(num_taps)
    total = float(kernel.sum())
    if total > 0.0:
        kernel /= total
    return kernel.astype(np.float32)


def _resample_to_16k_mono_f32(samples: np.ndarray, sr: int) -> np.ndarray:
    """Normalize arbitrary audio to contiguous 1-D float32 mono at 16 kHz."""
    arr = np.asarray(samples)
    if arr.ndim == 0:
        arr = arr.reshape(1)
    elif arr.ndim > 1:
        arr = arr[:, 0] if arr.shape[1] == 1 else np.mean(arr.astype(np.float32), axis=1)

    if np.issubdtype(arr.dtype, np.integer):
        if arr.dtype == np.int16:
            mono = arr.astype(np.float32) / 32768.0
        elif arr.dtype == np.int32:
            mono = arr.astype(np.float32) / 2147483648.0
        else:
            info = np.iinfo(arr.dtype)
            scale = float(max(abs(info.min), info.max)) or 1.0
            mono = arr.astype(np.float32) / scale
    else:
        mono = arr.astype(np.float32, copy=False)

    mono = np.nan_to_num(mono, nan=0.0, posinf=1.0, neginf=-1.0)
    mono = np.clip(mono, -1.0, 1.0)

    sample_rate = int(sr)
    if sample_rate <= 0 or mono.size == 0 or sample_rate == TARGET_SAMPLE_RATE:
        return np.ascontiguousarray(mono, dtype=np.float32)

    global _RESAMPLE_POLY_INIT, _RESAMPLE_POLY
    if not _RESAMPLE_POLY_INIT:
        try:
            from scipy.signal import resample_poly as _rp  # type: ignore

            _RESAMPLE_POLY = _rp
        except ImportError:
            _RESAMPLE_POLY = None
        _RESAMPLE_POLY_INIT = True
    if _RESAMPLE_POLY is not None:
        g = math.gcd(TARGET_SAMPLE_RATE, sample_rate)
        out = _RESAMPLE_POLY(mono, TARGET_SAMPLE_RATE // g, sample_rate // g)
        return np.ascontiguousarray(np.clip(out, -1.0, 1.0), dtype=np.float32)

    # Pure-NumPy fallback with Hann-windowed sinc anti-aliasing filter.
    if sample_rate > TARGET_SAMPLE_RATE:
        cutoff = 0.45 * (TARGET_SAMPLE_RATE / float(sample_rate))
        kernel = _windowed_sinc_lowpass(cutoff, num_taps=15)
        filtered = np.convolve(mono, kernel, mode="same").astype(np.float32, copy=False)
        if sample_rate % TARGET_SAMPLE_RATE == 0:
            factor = sample_rate // TARGET_SAMPLE_RATE
            return np.ascontiguousarray(np.clip(filtered[::factor], -1.0, 1.0), dtype=np.float32)
    else:
        filtered = mono

    n_out = max(1, int(round(filtered.size * (TARGET_SAMPLE_RATE / float(sample_rate)))))
    x_old = np.linspace(0.0, 1.0, filtered.size, endpoint=False)
    x_new = np.linspace(0.0, 1.0, n_out, endpoint=False)
    out = np.interp(x_new, x_old, filtered).astype(np.float32, copy=False)
    return np.ascontiguousarray(np.clip(out, -1.0, 1.0), dtype=np.float32)


def _get_default_input_index(sd_mod: Any) -> Optional[int]:
    try:
        default_dev = sd_mod.default.device
        idx = default_dev[0] if isinstance(default_dev, (tuple, list)) else default_dev
        if idx is None or int(idx) < 0:
            return None
        return int(idx)
    except Exception:
        return None


def list_input_devices() -> List[Dict[str, Any]]:
    """Return available PortAudio input devices, or [] if unavailable."""
    try:
        import sounddevice as sd
    except Exception:
        return []

    try:
        default_idx = _get_default_input_index(sd)
        devices = sd.query_devices()
    except Exception:
        return []

    results: List[Dict[str, Any]] = []
    for idx, dev in enumerate(devices):
        max_in = int(dev.get("max_input_channels", 0) or 0)
        if max_in > 0:
            results.append(
                {
                    "index": int(idx),
                    "name": str(dev.get("name", "")),
                    "max_input_channels": max_in,
                    "default_samplerate": float(dev.get("default_samplerate", 0.0) or 0.0),
                    "is_default": default_idx is not None and int(idx) == default_idx,
                }
            )
    return results


def get_vad_backend_label() -> str:
    """Return a user-friendly label for the active VAD backend."""
    if (
        importlib.util.find_spec("silero_vad") is not None
        and importlib.util.find_spec("onnxruntime") is not None
    ):
        return "Silero ONNX VAD"
    return "Energy RMS Fallback"


def _get_cached_silero_vad() -> Tuple[Any, Any]:
    """Thread-safe process-wide cache for the Silero ONNX VAD session."""
    global _SILERO_VAD_MODEL, _SILERO_TORCH
    with _SILERO_VAD_LOCK:
        if _SILERO_VAD_MODEL is not None and _SILERO_TORCH is not None:
            return _SILERO_VAD_MODEL, _SILERO_TORCH
        import torch
        from silero_vad import load_silero_vad

        model = load_silero_vad(onnx=True)
        model.reset_states()
        _SILERO_TORCH = torch
        _SILERO_VAD_MODEL = model
        return _SILERO_VAD_MODEL, _SILERO_TORCH


class _StreamingVAD:
    """Voice activity detector using Silero ONNX with adaptive RMS fallback."""

    def __init__(self, force_rms: bool = False) -> None:
        self._silero_model: Any = None
        self._torch: Any = None
        self._noise_floor: float = 0.004
        self.backend_name: str = "energy-rms"

        if not force_rms:
            try:
                model, torch = _get_cached_silero_vad()
                with _SILERO_VAD_LOCK:
                    model.reset_states()
                self._torch = torch
                self._silero_model = model
                self.backend_name = "silero-onnx"
            except Exception:
                self._silero_model = None
                self._torch = None
                self.backend_name = "energy-rms"

    def reset(self) -> None:
        if self._silero_model is not None:
            try:
                with _SILERO_VAD_LOCK:
                    self._silero_model.reset_states()
            except Exception:
                pass
        else:
            self._noise_floor = 0.004

    def score(self, frame_512: np.ndarray, threshold: float = 0.5) -> float:
        if self._silero_model is not None and self._torch is not None:
            with _SILERO_VAD_LOCK:
                return float(self._silero_model(self._torch.from_numpy(frame_512), TARGET_SAMPLE_RATE).item())

        # Adaptive RMS energy fallback returning a probability-like score in [0, 1].
        rms = float(np.sqrt(np.mean(frame_512 * frame_512))) if frame_512.size else 0.0
        gate = max(0.012, self._noise_floor * (2.5 + 3.0 * float(threshold)))
        if rms < gate:
            self._noise_floor = 0.96 * self._noise_floor + 0.04 * rms
        ratio = rms / gate if gate > 0 else 0.0
        if ratio >= 1.0:
            return min(1.0, 0.5 + 0.5 * min(1.0, (ratio - 1.0) / 1.5))
        return max(0.0, 0.45 * ratio)


def _join_verbatim(text: str) -> str:
    return " ".join(str(text or "").split()).strip()


class SpeechToTextManager:
    """Thread-safe offline Earlybird-29M live Speak-to-Text controller."""

    def __init__(self, settings: Optional[STTSettings] = None) -> None:
        self.settings: STTSettings = (settings or STTSettings.load()).normalized()
        self._lock = threading.Lock()
        self._state: str = "idle"
        self._stop_event = threading.Event()
        self._pause_event = threading.Event()
        self._discard_event = threading.Event()
        self._queue: "queue.Queue[np.ndarray]" = queue.Queue(maxsize=_QUEUE_MAXSIZE)
        self._worker: Optional[threading.Thread] = None
        self._stream: Any = None
        self._capture_sr: int = TARGET_SAMPLE_RATE
        self._last_level_time: float = 0.0
        self._prewarm_started: bool = False
        self._vad_backend: str = get_vad_backend_label()

        self._state_listeners: List[Callable[[str], None]] = []
        self._status_listeners: List[Callable[[str], None]] = []
        self._level_listeners: List[Callable[[float, float], None]] = []
        self._partial_listeners: List[Callable[[str, List[str]], None]] = []
        self._commit_listeners: List[Callable[[str], None]] = []

    # ------------------------------------------------------------- Properties

    @property
    def state(self) -> str:
        with self._lock:
            return self._state

    @property
    def is_active(self) -> bool:
        return self.state in ("loading", "listening", "paused", "finalizing")

    @property
    def is_paused(self) -> bool:
        return self._pause_event.is_set() and self.is_active

    @property
    def vad_backend(self) -> str:
        with self._lock:
            return self._vad_backend

    # -------------------------------------------------------------- Listeners

    def add_state_listener(self, cb: Callable[[str], None]) -> None:
        with self._lock:
            if cb not in self._state_listeners:
                self._state_listeners.append(cb)

    def remove_state_listener(self, cb: Callable[[str], None]) -> None:
        with self._lock:
            self._state_listeners = [f for f in self._state_listeners if f is not cb]

    def add_status_listener(self, cb: Callable[[str], None]) -> None:
        with self._lock:
            if cb not in self._status_listeners:
                self._status_listeners.append(cb)

    def remove_status_listener(self, cb: Callable[[str], None]) -> None:
        with self._lock:
            self._status_listeners = [f for f in self._status_listeners if f is not cb]

    def add_level_listener(self, cb: Callable[[float, float], None]) -> None:
        with self._lock:
            if cb not in self._level_listeners:
                self._level_listeners.append(cb)

    def remove_level_listener(self, cb: Callable[[float, float], None]) -> None:
        with self._lock:
            self._level_listeners = [f for f in self._level_listeners if f is not cb]

    def add_partial_listener(self, cb: Callable[[str, List[str]], None]) -> None:
        with self._lock:
            if cb not in self._partial_listeners:
                self._partial_listeners.append(cb)

    def remove_partial_listener(self, cb: Callable[[str, List[str]], None]) -> None:
        with self._lock:
            self._partial_listeners = [f for f in self._partial_listeners if f is not cb]

    def add_commit_listener(self, cb: Callable[[str], None]) -> None:
        with self._lock:
            if cb not in self._commit_listeners:
                self._commit_listeners.append(cb)

    def remove_commit_listener(self, cb: Callable[[str], None]) -> None:
        with self._lock:
            self._commit_listeners = [f for f in self._commit_listeners if f is not cb]

    def _emit_state(self, state: str) -> None:
        with self._lock:
            self._state = state
            cbs = list(self._state_listeners)
        for cb in cbs:
            try:
                cb(state)
            except Exception:
                pass

    def _emit_status(self, msg: str) -> None:
        with self._lock:
            cbs = list(self._status_listeners)
        for cb in cbs:
            try:
                cb(msg)
            except Exception:
                pass

    def _emit_level(self, rms: float, peak: float) -> None:
        with self._lock:
            cbs = list(self._level_listeners)
        for cb in cbs:
            try:
                cb(float(rms), float(peak))
            except Exception:
                pass

    def _emit_partial(self, text: str, guess: List[str]) -> None:
        with self._lock:
            cbs = list(self._partial_listeners)
        for cb in cbs:
            try:
                cb(text, list(guess))
            except Exception:
                pass

    def _emit_commit(self, text: str) -> None:
        with self._lock:
            cbs = list(self._commit_listeners)
        for cb in cbs:
            try:
                cb(text)
            except Exception:
                pass

    # --------------------------------------------------------------- Settings

    def update_settings(self, new_settings: STTSettings, persist: bool = True) -> None:
        self.settings = new_settings.normalized()
        if persist:
            self.settings.save()

    # ---------------------------------------------------------------- Control

    def _enqueue_pcm(self, chunk_f32: np.ndarray) -> None:
        if chunk_f32.size == 0:
            return
        try:
            self._queue.put_nowait(chunk_f32)
        except queue.Full:
            try:
                self._queue.get_nowait()
            except queue.Empty:
                pass
            try:
                self._queue.put_nowait(chunk_f32)
            except queue.Full:
                pass

    def _audio_callback(self, indata: np.ndarray, frames: int, time_info: Any, status: Any) -> None:
        del frames, time_info, status
        if self._stop_event.is_set() or self._pause_event.is_set():
            now = time.monotonic()
            if now - self._last_level_time >= _LEVEL_INTERVAL_S:
                self._last_level_time = now
                self._emit_level(0.0, 0.0)
            return

        mono = _resample_to_16k_mono_f32(indata, self._capture_sr)
        if mono.size == 0:
            return
        now = time.monotonic()
        if now - self._last_level_time >= _LEVEL_INTERVAL_S:
            self._last_level_time = now
            rms = float(np.sqrt(np.mean(mono * mono)))
            peak = float(np.max(np.abs(mono)))
            self._emit_level(rms, peak)
        self._enqueue_pcm(mono.copy())

    def _open_input_stream(self, stream_factory: Optional[Callable[..., Any]] = None) -> Any:
        device_idx = self.settings.device_index
        if stream_factory is not None:
            self._capture_sr = TARGET_SAMPLE_RATE
            stream = stream_factory(
                samplerate=TARGET_SAMPLE_RATE,
                channels=1,
                dtype="float32",
                device=device_idx,
                callback=self._audio_callback,
            )
            stream.start()
            return stream

        import sounddevice as sd

        try:
            self._capture_sr = TARGET_SAMPLE_RATE
            stream = sd.InputStream(
                samplerate=TARGET_SAMPLE_RATE,
                channels=1,
                dtype="float32",
                device=device_idx,
                callback=self._audio_callback,
            )
        except Exception:
            if device_idx is not None:
                info = sd.query_devices(device_idx, kind="input")
            else:
                default_idx = _get_default_input_index(sd)
                if default_idx is not None:
                    info = sd.query_devices(default_idx, kind="input")
                else:
                    info = sd.query_devices(kind="input")
            fallback_sr = int(round(float(info["default_samplerate"])))
            if fallback_sr <= 0:
                raise
            self._capture_sr = fallback_sr
            stream = sd.InputStream(
                samplerate=fallback_sr,
                channels=1,
                dtype="float32",
                device=device_idx,
                callback=self._audio_callback,
            )
        stream.start()
        return stream

    def _close_stream(self) -> None:
        with self._lock:
            stream = self._stream
            self._stream = None
        if stream is not None:
            try:
                stream.stop()
            except Exception:
                pass
            try:
                stream.close()
            except Exception:
                pass

    def start(self, stream_factory: Optional[Callable[..., Any]] = None) -> bool:
        """Start background loading and live microphone transcription."""
        with self._lock:
            if self._worker is not None and self._worker.is_alive():
                return False
            self._stop_event.clear()
            self._pause_event.clear()
            self._discard_event.clear()
            # Clear stale queued audio from previous sessions.
            while True:
                try:
                    self._queue.get_nowait()
                except queue.Empty:
                    break
            worker = threading.Thread(
                target=self._run_worker,
                args=(stream_factory,),
                name="note-processor-stt-earlybird",
                daemon=True,
            )
            self._worker = worker
        self._emit_state("loading")
        self._emit_status("Loading Earlybird speech model...")
        worker.start()
        return True

    def prewarm_async(self) -> bool:
        """Silently warm cached Earlybird and Silero ONNX weights in the background.

        Never hits the network or emits UI state/error signals.
        """
        settings = self.settings.normalized()
        if not settings.preload_on_startup:
            return False
        with self._lock:
            if self._prewarm_started:
                return False
            self._prewarm_started = True

        def _prewarm_worker() -> None:
            try:
                cached = resolve_cached_earlybird_dir(settings.effective_source())
                if cached is None:
                    return
                _get_earlybird_model(cached, threads=settings.threads)
                vad = _StreamingVAD()
                with self._lock:
                    self._vad_backend = (
                        "Silero ONNX VAD"
                        if vad.backend_name == "silero-onnx"
                        else "Energy RMS Fallback"
                    )
            except Exception:
                pass

        threading.Thread(
            target=_prewarm_worker,
            name="note-processor-stt-prewarm",
            daemon=True,
        ).start()
        return True

    def pause(self) -> None:
        if self.state != "listening" or self._pause_event.is_set():
            return
        self._pause_event.set()
        self._emit_level(0.0, 0.0)
        self._emit_state("paused")
        self._emit_status("Speak-to-Text paused")

    def resume(self) -> None:
        if not self.is_active or not self._pause_event.is_set():
            return
        self._pause_event.clear()
        self._emit_state("listening")
        self._emit_status("Listening (Earlybird)...")

    def toggle_pause(self) -> None:
        if self.is_paused:
            self.resume()
        elif self.state == "listening":
            self.pause()

    def _drain_queue(self) -> None:
        while True:
            try:
                self._queue.get_nowait()
            except queue.Empty:
                break

    def discard_current_utterance(self) -> None:
        """Drop the active unfinished utterance and queued PCM without committing text."""
        self._drain_queue()
        self._discard_event.set()

    def stop(self, timeout_s: float = 5.0, wait: bool = True) -> None:
        """Stop microphone capture, finalize active utterance, and optionally join worker."""
        self._stop_event.set()
        self._pause_event.clear()
        self._close_stream()
        if not wait:
            return
        with self._lock:
            worker = self._worker
        if worker is not None and worker is not threading.current_thread():
            worker.join(timeout=timeout_s)
        with self._lock:
            if self._worker is worker and (worker is None or not worker.is_alive()):
                self._worker = None

    # ------------------------------------------------------------ Worker Loop

    def _run_worker(self, stream_factory: Optional[Callable[..., Any]]) -> None:
        settings = self.settings.normalized()
        source = settings.effective_source()
        try:
            cached = resolve_cached_earlybird_dir(source)
            if cached is None:
                self._emit_status("Downloading Earlybird-29M (17 MB)...")
                model_dir = ensure_earlybird_downloaded(source)
            else:
                model_dir = cached
            if self._stop_event.is_set():
                self._emit_partial("", [])
                self._emit_level(0.0, 0.0)
                self._emit_state("idle")
                self._emit_status("Speak-to-Text stopped")
                return

            self._emit_status("Loading Earlybird speech model...")
            eb = _get_earlybird_model(model_dir, threads=settings.threads)
            vad = _StreamingVAD()
            with self._lock:
                self._vad_backend = (
                    "Silero ONNX VAD" if vad.backend_name == "silero-onnx" else "Energy RMS Fallback"
                )
            if self._stop_event.is_set():
                self._emit_partial("", [])
                self._emit_level(0.0, 0.0)
                self._emit_state("idle")
                self._emit_status("Speak-to-Text stopped")
                return

            stream = self._open_input_stream(stream_factory=stream_factory)
            stopped_before_attach = False
            with self._lock:
                if self._stop_event.is_set():
                    stopped_before_attach = True
                else:
                    self._stream = stream
            if stopped_before_attach:
                try:
                    stream.stop()
                except Exception:
                    pass
                try:
                    stream.close()
                except Exception:
                    pass
                with self._lock:
                    if self._worker is threading.current_thread():
                        self._worker = None
                self._emit_partial("", [])
                self._emit_level(0.0, 0.0)
                self._emit_state("idle")
                self._emit_status("Speak-to-Text stopped")
                return
        except Exception as exc:
            self._close_stream()
            with self._lock:
                if self._worker is threading.current_thread():
                    self._worker = None
            self._emit_partial("", [])
            self._emit_level(0.0, 0.0)
            self._emit_state("error")
            self._emit_status(f"Speak-to-Text error: {exc}")
            return

        self._emit_state("listening")
        self._emit_status("Listening (Earlybird)...")

        pause_finalize_samples = max(
            _VAD_FRAME_SAMPLES,
            int(round(settings.pause_finalize_ms * TARGET_SAMPLE_RATE / 1000.0)),
        )
        max_utterance_samples = max(
            _VAD_FRAME_SAMPLES,
            int(round(settings.max_utterance_ms * TARGET_SAMPLE_RATE / 1000.0)),
        )
        vad_threshold = float(settings.vad_threshold)

        vad_buf = np.empty(0, dtype=np.float32)
        eb_buf = np.empty(0, dtype=np.float32)
        pre_roll: "deque[np.ndarray]" = deque(maxlen=_PRE_ROLL_FRAMES)
        speaking = False
        eb_stream: Any = None
        silence_samples = 0
        utterance_samples = 0
        current_text = ""
        current_guess: List[str] = []
        last_emit_time = 0.0

        def _feed_eb(samples: np.ndarray, flush_tail: bool = False) -> None:
            nonlocal eb_buf, current_text, current_guess
            if eb_stream is None:
                return
            if samples.size > 0:
                eb_buf = np.concatenate((eb_buf, samples)) if eb_buf.size > 0 else samples
            while eb_buf.size >= _EARLYBIRD_STEP_SAMPLES:
                piece = eb_buf[:_EARLYBIRD_STEP_SAMPLES]
                eb_buf = eb_buf[_EARLYBIRD_STEP_SAMPLES:]
                for upd in eb_stream.feed(piece):
                    current_text = _join_verbatim(upd.text)
                    current_guess = [str(w) for w, _ in upd.guess]
            if flush_tail and eb_buf.size > 0:
                for upd in eb_stream.feed(eb_buf):
                    current_text = _join_verbatim(upd.text)
                    current_guess = [str(w) for w, _ in upd.guess]
                eb_buf = np.empty(0, dtype=np.float32)

        def _reset_utterance() -> None:
            nonlocal speaking, eb_stream, eb_buf, silence_samples, utterance_samples
            nonlocal current_text, current_guess, last_emit_time
            eb_stream = None
            speaking = False
            eb_buf = np.empty(0, dtype=np.float32)
            pre_roll.clear()
            silence_samples = 0
            utterance_samples = 0
            current_text = ""
            current_guess = []
            last_emit_time = time.monotonic()
            vad.reset()
            self._emit_partial("", [])

        def _finalize_utterance() -> None:
            if eb_stream is None:
                _reset_utterance()
                return
            final_text = ""
            try:
                _feed_eb(np.empty(0, dtype=np.float32), flush_tail=True)
                final = eb_stream.finish()
                final_text = _join_verbatim(final.text)
            except Exception:
                final_text = ""
            finally:
                _reset_utterance()
            if final_text:
                self._emit_commit(final_text)

        def _process_frame(frame: np.ndarray) -> None:
            nonlocal speaking, eb_stream, silence_samples, utterance_samples
            nonlocal eb_buf, current_text, current_guess, last_emit_time

            if self._discard_event.is_set():
                self._discard_event.clear()
                self._drain_queue()
                _reset_utterance()
                self._emit_status("Discarded current utterance")
                return

            prob = vad.score(frame, threshold=vad_threshold)
            now = time.monotonic()

            if not speaking:
                if prob >= vad_threshold:
                    speaking = True
                    eb_stream = eb.stream(guess=2)
                    eb_buf = np.empty(0, dtype=np.float32)
                    if pre_roll:
                        seed = np.concatenate((*pre_roll, frame))
                        pre_roll.clear()
                    else:
                        seed = frame
                    silence_samples = 0
                    utterance_samples = int(seed.size)
                    current_text = ""
                    current_guess = []
                    _feed_eb(seed, flush_tail=False)
                    last_emit_time = now
                    self._emit_partial(current_text, current_guess)
                else:
                    pre_roll.append(frame)
                return

            prev_text = current_text
            prev_guess = current_guess
            _feed_eb(frame, flush_tail=False)
            utterance_samples += _VAD_FRAME_SAMPLES
            if prob >= vad_threshold:
                silence_samples = 0
            else:
                silence_samples += _VAD_FRAME_SAMPLES

            if (
                silence_samples >= pause_finalize_samples
                or utterance_samples >= max_utterance_samples
            ):
                _finalize_utterance()
            else:
                first_text = (not prev_text) and bool(current_text)
                changed = (current_text != prev_text) or (current_guess != prev_guess)
                if first_text or (changed and (now - last_emit_time) >= _MIN_EMIT_INTERVAL_S):
                    last_emit_time = now
                    self._emit_partial(current_text, current_guess)

        def _consume_chunk(chunk: np.ndarray) -> None:
            nonlocal vad_buf
            if chunk.size == 0:
                return
            arr = np.ascontiguousarray(chunk, dtype=np.float32)
            vad_buf = np.concatenate((vad_buf, arr)) if vad_buf.size > 0 else arr
            pos = 0
            n = int(vad_buf.size)
            while n - pos >= _VAD_FRAME_SAMPLES:
                if self._discard_event.is_set():
                    self._discard_event.clear()
                    self._drain_queue()
                    vad_buf = np.empty(0, dtype=np.float32)
                    _reset_utterance()
                    self._emit_status("Discarded current utterance")
                    return
                frame = np.ascontiguousarray(
                    vad_buf[pos : pos + _VAD_FRAME_SAMPLES],
                    dtype=np.float32,
                )
                pos += _VAD_FRAME_SAMPLES
                _process_frame(frame)
            if pos > 0:
                vad_buf = vad_buf[pos:]

        try:
            while not self._stop_event.is_set():
                if self._discard_event.is_set():
                    self._discard_event.clear()
                    self._drain_queue()
                    vad_buf = np.empty(0, dtype=np.float32)
                    _reset_utterance()
                    self._emit_status("Discarded current utterance")
                if self._pause_event.is_set():
                    if speaking and eb_stream is not None:
                        _finalize_utterance()
                    self._drain_queue()
                    vad_buf = np.empty(0, dtype=np.float32)
                    time.sleep(0.04)
                    continue
                try:
                    chunk = self._queue.get(timeout=0.05)
                except queue.Empty:
                    continue
                _consume_chunk(chunk)

            if speaking and eb_stream is not None:
                self._emit_state("finalizing")
                self._emit_status("Finalizing utterance...")
            drain_deadline = time.monotonic() + _DRAIN_MAX_SECONDS
            while time.monotonic() < drain_deadline:
                try:
                    chunk = self._queue.get_nowait()
                except queue.Empty:
                    break
                _consume_chunk(chunk)

            if self._discard_event.is_set():
                self._discard_event.clear()
                _reset_utterance()
            elif speaking and eb_stream is not None:
                if vad_buf.size > 0:
                    _feed_eb(np.ascontiguousarray(vad_buf, dtype=np.float32), flush_tail=True)
                    vad_buf = np.empty(0, dtype=np.float32)
                _finalize_utterance()
        finally:
            self._close_stream()
            with self._lock:
                if self._worker is threading.current_thread():
                    self._worker = None
            self._emit_partial("", [])
            self._emit_level(0.0, 0.0)
            self._emit_state("idle")
            self._emit_status("Speak-to-Text stopped")

    def transcribe_pcm_stream(
        self,
        samples_f32: np.ndarray,
        sr: int = TARGET_SAMPLE_RATE,
        force_rms_vad: bool = False,
    ) -> List[str]:
        """Run the exact offline VAD + Earlybird streaming pipeline on an array."""
        settings = self.settings.normalized()
        model_dir = ensure_earlybird_downloaded(settings.effective_source())
        eb = _get_earlybird_model(model_dir, threads=settings.threads)
        vad = _StreamingVAD(force_rms=force_rms_vad)
        audio = _resample_to_16k_mono_f32(samples_f32, sr)
        if audio.size == 0:
            return []

        pause_finalize_samples = max(
            _VAD_FRAME_SAMPLES,
            int(round(settings.pause_finalize_ms * TARGET_SAMPLE_RATE / 1000.0)),
        )
        max_utterance_samples = max(
            _VAD_FRAME_SAMPLES,
            int(round(settings.max_utterance_ms * TARGET_SAMPLE_RATE / 1000.0)),
        )
        threshold = float(settings.vad_threshold)

        committed: List[str] = []
        eb_buf = np.empty(0, dtype=np.float32)
        pre_roll: "deque[np.ndarray]" = deque(maxlen=_PRE_ROLL_FRAMES)
        speaking = False
        eb_stream: Any = None
        silence_samples = 0
        utterance_samples = 0

        def _feed(samples: np.ndarray, flush: bool = False) -> None:
            nonlocal eb_buf
            if samples.size > 0:
                eb_buf = np.concatenate((eb_buf, samples)) if eb_buf.size > 0 else samples
            while eb_buf.size >= _EARLYBIRD_STEP_SAMPLES:
                piece = eb_buf[:_EARLYBIRD_STEP_SAMPLES]
                eb_buf = eb_buf[_EARLYBIRD_STEP_SAMPLES:]
                eb_stream.feed(piece)
            if flush and eb_buf.size > 0:
                eb_stream.feed(eb_buf)
                eb_buf = np.empty(0, dtype=np.float32)

        def _finish() -> None:
            nonlocal speaking, eb_stream, eb_buf, silence_samples, utterance_samples
            if eb_stream is None:
                return
            try:
                _feed(np.empty(0, dtype=np.float32), flush=True)
                text = _join_verbatim(eb_stream.finish().text)
                if text:
                    committed.append(text)
            finally:
                eb_stream = None
                speaking = False
                eb_buf = np.empty(0, dtype=np.float32)
                pre_roll.clear()
                silence_samples = 0
                utterance_samples = 0
                vad.reset()

        pos = 0
        while pos + _VAD_FRAME_SAMPLES <= audio.size:
            frame = np.ascontiguousarray(audio[pos : pos + _VAD_FRAME_SAMPLES], dtype=np.float32)
            pos += _VAD_FRAME_SAMPLES
            prob = vad.score(frame, threshold=threshold)
            if not speaking:
                if prob >= threshold:
                    speaking = True
                    eb_stream = eb.stream(guess=2)
                    seed = np.concatenate((*pre_roll, frame)) if pre_roll else frame
                    pre_roll.clear()
                    silence_samples = 0
                    utterance_samples = int(seed.size)
                    _feed(seed)
                else:
                    pre_roll.append(frame)
            else:
                _feed(frame)
                utterance_samples += _VAD_FRAME_SAMPLES
                if prob >= threshold:
                    silence_samples = 0
                else:
                    silence_samples += _VAD_FRAME_SAMPLES
                if (
                    silence_samples >= pause_finalize_samples
                    or utterance_samples >= max_utterance_samples
                ):
                    _finish()

        if speaking and eb_stream is not None:
            if pos < audio.size:
                _feed(np.ascontiguousarray(audio[pos:], dtype=np.float32), flush=True)
            _finish()
        return committed


_STT_SINGLETON: Optional[SpeechToTextManager] = None
_STT_SINGLETON_LOCK = threading.Lock()


def get_stt_manager() -> SpeechToTextManager:
    """Return the process-wide lazy SpeechToTextManager singleton."""
    global _STT_SINGLETON
    if _STT_SINGLETON is None:
        with _STT_SINGLETON_LOCK:
            if _STT_SINGLETON is None:
                _STT_SINGLETON = SpeechToTextManager()
    return _STT_SINGLETON
